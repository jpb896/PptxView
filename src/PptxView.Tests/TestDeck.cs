using System.IO.Compression;
using System.Text;

namespace PptxView.Tests;

/// <summary>
/// Builds a small but structurally complete PPTX in memory, so the tests need no binary fixtures.
///
/// Slide 1 contains:
///   id 2  title placeholder (no xfrm of its own; inherits from the master), text "Hello"
///   id 3  red rectangle with text "Box"
///   id 4  group (child scale 2x, offset 1000000,1000000) containing id 5, a small rectangle
///   id 6  rectangle filled with theme colour accent1
/// plus an unreferenced chart part, used to check that unknown parts survive a save.
/// </summary>
internal static class TestDeck
{
    public const string ChartPartPath = "ppt/charts/chart1.xml";
    public const string ChartPartXml = "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:note>keep me exactly</c:note></c:chartSpace>";

    const string NsA = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const string NsP = "http://schemas.openxmlformats.org/presentationml/2006/main";
    const string NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string RelBase = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    const string Decl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";

    public static byte[] Build()
    {
        var parts = new (string Path, string Xml)[]
        {
            ("[Content_Types].xml", Decl +
             "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
             "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
             "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
             "</Types>"),

            ("_rels/.rels", Rels(("rId1", "officeDocument", "ppt/presentation.xml"))),

            ("ppt/presentation.xml", Decl +
             $"<p:presentation xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\">" +
             "<p:sldIdLst><p:sldId id=\"256\" r:id=\"rId2\"/></p:sldIdLst>" +
             "<p:sldSz cx=\"9144000\" cy=\"6858000\"/>" +
             "</p:presentation>"),
            ("ppt/_rels/presentation.xml.rels", Rels(("rId2", "slide", "slides/slide1.xml"))),

            ("ppt/slides/slide1.xml", Decl + SlideXml),
            ("ppt/slides/_rels/slide1.xml.rels", Rels(("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"))),

            ("ppt/slideLayouts/slideLayout1.xml", Decl +
             $"<p:sldLayout xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:spTree>" +
             "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" +
             // Layout placeholder without geometry: lookup must fall through to the master.
             "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>" +
             "</p:spTree></p:cSld></p:sldLayout>"),
            ("ppt/slideLayouts/_rels/slideLayout1.xml.rels", Rels(("rId1", "slideMaster", "../slideMasters/slideMaster1.xml"))),

            ("ppt/slideMasters/slideMaster1.xml", Decl +
             $"<p:sldMaster xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:spTree>" +
             "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" +
             "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr>" +
             "<p:spPr><a:xfrm><a:off x=\"457200\" y=\"274638\"/><a:ext cx=\"8229600\" cy=\"1143000\"/></a:xfrm></p:spPr></p:sp>" +
             "</p:spTree></p:cSld>" +
             "<p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz=\"4400\"/></a:lvl1pPr></p:titleStyle></p:txStyles>" +
             "</p:sldMaster>"),
            ("ppt/slideMasters/_rels/slideMaster1.xml.rels", Rels(("rId1", "theme", "../theme/theme1.xml"))),

            ("ppt/theme/theme1.xml", Decl +
             $"<a:theme xmlns:a=\"{NsA}\" name=\"Test\"><a:themeElements>" +
             "<a:clrScheme name=\"Test\">" +
             "<a:dk1><a:sysClr val=\"windowText\" lastClr=\"000000\"/></a:dk1>" +
             "<a:lt1><a:sysClr val=\"window\" lastClr=\"FFFFFF\"/></a:lt1>" +
             "<a:dk2><a:srgbClr val=\"1F497D\"/></a:dk2>" +
             "<a:lt2><a:srgbClr val=\"EEECE1\"/></a:lt2>" +
             "<a:accent1><a:srgbClr val=\"4F81BD\"/></a:accent1>" +
             "</a:clrScheme>" +
             "<a:fontScheme name=\"Test\"><a:majorFont><a:latin typeface=\"Cambria\"/></a:majorFont><a:minorFont><a:latin typeface=\"Calibri\"/></a:minorFont></a:fontScheme>" +
             "</a:themeElements></a:theme>"),

            (ChartPartPath, ChartPartXml),
        };

        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            foreach (var (path, xml) in parts)
            {
                using var w = zip.CreateEntry(path).Open();
                var bytes = new UTF8Encoding(false).GetBytes(xml);
                w.Write(bytes, 0, bytes.Length);
            }
        }
        return ms.ToArray();
    }

    static string Rels(params (string Id, string Type, string Target)[] rels) =>
        Decl + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
        string.Concat(rels.Select(r => $"<Relationship Id=\"{r.Id}\" Type=\"{RelBase}{r.Type}\" Target=\"{r.Target}\"/>")) +
        "</Relationships>";

    static readonly string SlideXml =
        $"<p:sld xmlns:a=\"{NsA}\" xmlns:r=\"{NsR}\" xmlns:p=\"{NsP}\"><p:cSld><p:spTree>" +
        "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" +

        // id 2: title placeholder, geometry inherited
        "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Title 1\"/><p:cNvSpPr/><p:nvPr><p:ph type=\"title\"/></p:nvPr></p:nvSpPr><p:spPr/>" +
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\"/><a:t>Hello</a:t></a:r></a:p></p:txBody></p:sp>" +

        // id 3: red rectangle with text
        "<p:sp><p:nvSpPr><p:cNvPr id=\"3\" name=\"Box\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr><a:xfrm><a:off x=\"1000000\" y=\"2000000\"/><a:ext cx=\"3000000\" cy=\"1000000\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></p:spPr>" +
        "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/><a:r><a:rPr lang=\"en-US\" sz=\"2000\" b=\"1\"/><a:t>Box</a:t></a:r></a:p></p:txBody></p:sp>" +

        // id 4: group, child coordinates scaled 2x and offset
        "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"4\" name=\"Group\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>" +
        "<p:grpSpPr><a:xfrm><a:off x=\"1000000\" y=\"1000000\"/><a:ext cx=\"2000000\" cy=\"2000000\"/>" +
        "<a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"1000000\" cy=\"1000000\"/></a:xfrm></p:grpSpPr>" +
        "<p:sp><p:nvSpPr><p:cNvPr id=\"5\" name=\"Child\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr><a:xfrm><a:off x=\"500000\" y=\"500000\"/><a:ext cx=\"100000\" cy=\"100000\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></p:spPr></p:sp>" +
        "</p:grpSp>" +

        // id 6: theme colour fill
        "<p:sp><p:nvSpPr><p:cNvPr id=\"6\" name=\"Themed\"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>" +
        "<p:spPr><a:xfrm><a:off x=\"5000000\" y=\"5000000\"/><a:ext cx=\"500000\" cy=\"500000\"/></a:xfrm>" +
        "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val=\"accent1\"/></a:solidFill></p:spPr></p:sp>" +

        "</p:spTree></p:cSld></p:sld>";
}
