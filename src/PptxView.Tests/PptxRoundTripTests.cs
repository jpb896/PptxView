using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using PptxView.IO;
using PptxView.Model;
using Xunit;

namespace PptxView.Tests;

public class PptxReaderTests
{
    static Presentation Load() => PptxReader.Load(new MemoryStream(TestDeck.Build()));
    static Shape Shape(Presentation p, int id) => p.Slides[0].Shapes.Single(s => s.Id == id);

    [Fact]
    public void ReadsSlideSizeAndSlideCount()
    {
        var p = Load();
        Assert.Equal(9144000, p.SlideWidth);
        Assert.Equal(6858000, p.SlideHeight);
        Assert.Single(p.Slides);
        Assert.Equal("ppt/slides/slide1.xml", p.Slides[0].SourcePath);
    }

    [Fact]
    public void ReadsAllShapesIncludingGroupChildren()
    {
        var p = Load();
        Assert.Equal(new[] { 2, 3, 5, 6 }, p.Slides[0].Shapes.Select(s => s.Id).OrderBy(i => i).ToArray());
    }

    [Fact]
    public void PlaceholderInheritsGeometryFromMasterThroughLayout()
    {
        var title = Shape(Load(), 2);
        Assert.Equal(457200, title.X);
        Assert.Equal(274638, title.Y);
        Assert.Equal(8229600, title.Width);
        Assert.Equal(1143000, title.Height);
    }

    [Fact]
    public void PlaceholderTextUsesMasterTitleSizeAndThemeMajorFont()
    {
        var run = Shape(Load(), 2).Text!.Paragraphs[0].Runs[0];
        Assert.Equal("Hello", run.Text);
        Assert.Equal(44.0, run.FontSizePt);
        Assert.Equal("Cambria", run.FontFamily);
    }

    [Fact]
    public void ReadsTextFormatting()
    {
        var para = Shape(Load(), 3).Text!.Paragraphs[0];
        Assert.Equal("Box", para.Text);
        Assert.Equal(TextAlign.Center, para.Align);
        Assert.True(para.Runs[0].Bold);
        Assert.Equal(20.0, para.Runs[0].FontSizePt);
    }

    [Fact]
    public void ReadsSolidAndThemeFills()
    {
        var p = Load();
        Assert.Equal(new Rgba(255, 0, 0), Shape(p, 3).Fill);
        Assert.Equal(new Rgba(0x4F, 0x81, 0xBD), Shape(p, 6).Fill);
    }

    [Fact]
    public void GroupChildCoordinatesAreFlattenedToSlideSpace()
    {
        var child = Shape(Load(), 5);
        Assert.True(child.InGroup);
        Assert.Equal(2000000, child.X);   // 1,000,000 + 500,000 * 2
        Assert.Equal(2000000, child.Y);
        Assert.Equal(200000, child.Width); // 100,000 * 2
        Assert.Equal(200000, child.Height);
    }

    [Fact]
    public void RejectsPackageWithoutPresentationPart()
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
            zip.CreateEntry("hello.txt");
        ms.Position = 0;
        Assert.ThrowsAny<Exception>(() => PptxReader.Load(ms));
    }
}

public class PptxWriterTests
{
    static Presentation Load(byte[]? bytes = null) => PptxReader.Load(new MemoryStream(bytes ?? TestDeck.Build()));
    static Shape Shape(Presentation p, int id) => p.Slides[0].Shapes.Single(s => s.Id == id);

    static byte[] Save(Presentation p)
    {
        using var ms = new MemoryStream();
        PptxWriter.Save(p, ms);
        return ms.ToArray();
    }

    static byte[] Entry(byte[] zipBytes, string path)
    {
        using var zip = new ZipArchive(new MemoryStream(zipBytes), ZipArchiveMode.Read);
        var e = zip.GetEntry(path) ?? throw new InvalidDataException("Missing entry " + path);
        using var s = e.Open();
        using var ms = new MemoryStream();
        s.CopyTo(ms);
        return ms.ToArray();
    }

    static string[] EntryNames(byte[] zipBytes)
    {
        using var zip = new ZipArchive(new MemoryStream(zipBytes), ZipArchiveMode.Read);
        return zip.Entries.Select(e => e.FullName).ToArray();
    }

    static XDocument SlideXml(byte[] zipBytes) =>
        XDocument.Parse(Encoding.UTF8.GetString(Entry(zipBytes, "ppt/slides/slide1.xml")));

    [Fact]
    public void SaveWithoutEdits_ReproducesEveryEntryByteForByte()
    {
        var original = TestDeck.Build();
        var saved = Save(Load(original));

        Assert.Equal(EntryNames(original), EntryNames(saved));
        foreach (var name in EntryNames(original).Where(n => !n.EndsWith('/')))
            Assert.Equal(Entry(original, name), Entry(saved, name));
    }

    [Fact]
    public void Move_IsWrittenAndOtherShapesAreUntouched()
    {
        var p = Load();
        Shape(p, 3).X += 500000;

        var reloaded = Load(Save(p));
        Assert.Equal(1500000, Shape(reloaded, 3).X);
        Assert.Equal(2000000, Shape(reloaded, 3).Y);
        Assert.Equal(3000000, Shape(reloaded, 3).Width);
        Assert.Equal(457200, Shape(reloaded, 2).X);
        Assert.Equal(5000000, Shape(reloaded, 6).X);
    }

    [Fact]
    public void Resize_IsWritten()
    {
        var p = Load();
        var box = Shape(p, 3);
        box.Width = 4000000;
        box.Height = 1500000;

        var reloaded = Shape(Load(Save(p)), 3);
        Assert.Equal(4000000, reloaded.Width);
        Assert.Equal(1500000, reloaded.Height);
        Assert.Equal(1000000, reloaded.X);
    }

    [Fact]
    public void Rotation_IsWritten()
    {
        var p = Load();
        Shape(p, 3).Rotation = 90;
        Assert.Equal(90, Shape(Load(Save(p)), 3).Rotation, 3);
    }

    [Fact]
    public void UntouchedPlaceholder_KeepsInheritingItsGeometry()
    {
        var p = Load();
        Shape(p, 3).X += 1; // an edit elsewhere forces the slide to be rewritten

        var xml = SlideXml(Save(p));
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace pn = "http://schemas.openxmlformats.org/presentationml/2006/main";
        var title = xml.Descendants(pn + "sp").First(sp => (int)sp.Descendants(pn + "cNvPr").First().Attribute("id")! == 2);
        Assert.Null(title.Descendants(a + "xfrm").FirstOrDefault());
    }

    [Fact]
    public void MovingAPlaceholder_WritesAnExplicitPosition()
    {
        var p = Load();
        Shape(p, 2).X = 100000;

        var title = Shape(Load(Save(p)), 2);
        Assert.Equal(100000, title.X);
        Assert.Equal(8229600, title.Width);
        Assert.Equal(274638, title.Y);
    }

    [Fact]
    public void TextChange_KeepsRunFormattingAndAlignment()
    {
        var p = Load();
        Shape(p, 3).SetText("Changed");

        var para = Shape(Load(Save(p)), 3).Text!.Paragraphs[0];
        Assert.Equal("Changed", para.Text);
        Assert.Equal(TextAlign.Center, para.Align);
        Assert.True(para.Runs[0].Bold);
        Assert.Equal(20.0, para.Runs[0].FontSizePt);
    }

    [Fact]
    public void TextChange_DoesNotAffectOtherShapes()
    {
        var p = Load();
        Shape(p, 3).SetText("Changed");

        var title = Shape(Load(Save(p)), 2);
        Assert.Equal("Hello", title.Text!.PlainText);
    }

    [Fact]
    public void NewlinesBecomeParagraphs()
    {
        var p = Load();
        Shape(p, 3).SetText("first\nsecond");

        var paras = Shape(Load(Save(p)), 3).Text!.Paragraphs;
        Assert.Equal(2, paras.Count);
        Assert.Equal("first", paras[0].Text);
        Assert.Equal("second", paras[1].Text);
    }

    [Fact]
    public void SettingTextOnAShapeWithoutOne_CreatesATextBody()
    {
        var p = Load();
        Shape(p, 6).SetText("Now with text");

        var reloaded = Shape(Load(Save(p)), 6);
        Assert.Equal("Now with text", reloaded.Text!.PlainText);
    }

    [Fact]
    public void DeletedShape_IsRemoved_AndSiblingsRemain()
    {
        var p = Load();
        p.Slides[0].Shapes.Remove(Shape(p, 3));

        var ids = Load(Save(p)).Slides[0].Shapes.Select(s => s.Id).OrderBy(i => i).ToArray();
        Assert.Equal(new[] { 2, 5, 6 }, ids);
    }

    [Fact]
    public void UnknownParts_SurviveAnEdit()
    {
        var p = Load();
        Shape(p, 3).X += 1000;

        var saved = Save(p);
        Assert.Equal(Encoding.UTF8.GetBytes(TestDeck.ChartPartXml), Entry(saved, TestDeck.ChartPartPath));
    }

    [Fact]
    public void OnlyTheEditedSlidePartChanges()
    {
        var original = TestDeck.Build();
        var p = Load(original);
        Shape(p, 3).X += 1000;
        var saved = Save(p);

        foreach (var name in EntryNames(original).Where(n => !n.EndsWith('/') && n != "ppt/slides/slide1.xml"))
            Assert.Equal(Entry(original, name), Entry(saved, name));
        Assert.NotEqual(Entry(original, "ppt/slides/slide1.xml"), Entry(saved, "ppt/slides/slide1.xml"));
    }

    [Fact]
    public void GroupChildEdits_AreNotWrittenYet()
    {
        var p = Load();
        Shape(p, 5).X += 100000;

        // Documents the current limitation: the file is unchanged and the child keeps its position.
        Assert.Equal(2000000, Shape(Load(Save(p)), 5).X);
    }

    [Fact]
    public void SavingAPresentationNotLoadedFromAFile_Throws()
    {
        Assert.Throws<InvalidOperationException>(() => PptxWriter.Save(new Presentation(), new MemoryStream()));
    }

    [Fact]
    public void SavedFile_IsStillAValidPackageThatLoadsTwice()
    {
        var p = Load();
        Shape(p, 3).X += 1;
        var once = Save(p);
        var again = Save(Load(once)); // a second generation, loaded from our own output
        Assert.Equal(Shape(Load(once), 3).X, Shape(Load(again), 3).X);
    }
}
