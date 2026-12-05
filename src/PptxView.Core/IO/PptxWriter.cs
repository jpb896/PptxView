using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using PptxView.Model;

namespace PptxView.IO;

/// <summary>
/// Saves a <see cref="Presentation"/> that was loaded by <see cref="PptxReader"/>.
///
/// Strategy: copy the original package entry by entry, and re-emit only the slide parts that changed.
/// Inside a changed slide, only the affected shape elements are edited, so everything the model does
/// not understand (themes, layouts, masters, charts, tables, SmartArt, notes, animations, media,
/// custom XML, unknown extensions) survives a round trip byte for byte.
///
/// Supported edits: shape move/resize/rotate, text changes, shape deletion.
/// Not yet: adding shapes, adding/removing/reordering slides, edits to shapes inside groups.
/// </summary>
public static class PptxWriter
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";

    const double GeometryTolerance = 0.5; // EMU

    public static void Save(Presentation presentation, Stream output)
    {
        if (presentation.SourcePackage == null)
            throw new InvalidOperationException("Saving is only supported for presentations loaded from a PPTX file.");

        using var source = new ZipArchive(new MemoryStream(presentation.SourcePackage), ZipArchiveMode.Read);

        var rewritten = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        foreach (var slide in presentation.Slides)
        {
            if (slide.SourcePath == null) continue;
            var entry = source.GetEntry(slide.SourcePath);
            if (entry == null) continue;

            XDocument doc;
            using (var s = entry.Open()) doc = XDocument.Load(s);
            if (ApplySlide(doc, slide)) rewritten[slide.SourcePath] = Serialize(doc);
        }

        using var dest = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
        foreach (var e in source.Entries)
        {
            var copy = dest.CreateEntry(e.FullName, CompressionLevel.Optimal);
            copy.LastWriteTime = e.LastWriteTime;
            using var ws = copy.Open();
            if (rewritten.TryGetValue(e.FullName, out var bytes))
            {
                ws.Write(bytes, 0, bytes.Length);
            }
            else
            {
                using var rs = e.Open();
                rs.CopyTo(ws);
            }
        }
    }

    static byte[] Serialize(XDocument doc)
    {
        using var ms = new MemoryStream();
        var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false) };
        using (var w = XmlWriter.Create(ms, settings)) doc.Save(w);
        return ms.ToArray();
    }

    // ---------------------------------------------------------------- slide

    static bool ApplySlide(XDocument doc, Slide slide)
    {
        var tree = doc.Root?.Element(P + "cSld")?.Element(P + "spTree");
        if (tree == null) return false;

        var live = new Dictionary<int, Shape>();
        foreach (var s in slide.Shapes)
            if (!s.InGroup) live.TryAdd(s.Id, s);

        bool changed = false;
        foreach (var el in tree.Elements().Where(IsShapeElement).ToList())
        {
            int? id = IdOf(el);
            if (id == null || !slide.SourceShapeIds.Contains(id.Value)) continue;

            if (!live.TryGetValue(id.Value, out var shape))
            {
                el.Remove();
                changed = true;
                continue;
            }

            if (GeometryChanged(shape))
            {
                WriteGeometry(el, shape);
                changed = true;
            }

            if (el.Name == P + "sp" && shape.Text != null && shape.Text.PlainText != shape.OrigText)
            {
                WriteText(el, shape.Text);
                changed = true;
            }
        }
        return changed;
    }

    static bool IsShapeElement(XElement e) => e.Name == P + "sp" || e.Name == P + "pic" || e.Name == P + "cxnSp";

    static int? IdOf(XElement shapeElement)
    {
        var nv = shapeElement.Elements().FirstOrDefault(e => e.Name.LocalName.StartsWith("nv"));
        return (int?)nv?.Element(P + "cNvPr")?.Attribute("id");
    }

    // ---------------------------------------------------------------- geometry

    static bool GeometryChanged(Shape s) =>
        Math.Abs(s.X - s.OrigX) > GeometryTolerance ||
        Math.Abs(s.Y - s.OrigY) > GeometryTolerance ||
        Math.Abs(s.Width - s.OrigW) > GeometryTolerance ||
        Math.Abs(s.Height - s.OrigH) > GeometryTolerance ||
        Math.Abs(s.Rotation - s.OrigRot) > 1e-6;

    static void WriteGeometry(XElement shapeElement, Shape s)
    {
        var spPr = shapeElement.Element(P + "spPr");
        if (spPr == null) return;

        // Placeholders may have no xfrm of their own (they inherit from the layout); writing one
        // makes the slide carry the absolute position, which is what a user move means.
        var xfrm = spPr.Element(A + "xfrm");
        if (xfrm == null)
        {
            xfrm = new XElement(A + "xfrm");
            spPr.AddFirst(xfrm);
        }

        var off = xfrm.Element(A + "off");
        if (off == null)
        {
            off = new XElement(A + "off");
            xfrm.AddFirst(off);
        }
        var ext = xfrm.Element(A + "ext");
        if (ext == null)
        {
            ext = new XElement(A + "ext");
            off.AddAfterSelf(ext);
        }

        off.SetAttributeValue("x", (long)Math.Round(s.X));
        off.SetAttributeValue("y", (long)Math.Round(s.Y));
        ext.SetAttributeValue("cx", (long)Math.Round(Math.Max(0, s.Width)));
        ext.SetAttributeValue("cy", (long)Math.Round(Math.Max(0, s.Height)));

        if (Math.Abs(s.Rotation) > 1e-6)
            xfrm.SetAttributeValue("rot", (long)Math.Round(s.Rotation * 60000));
        else
            xfrm.SetAttributeValue("rot", null);
    }

    // ---------------------------------------------------------------- text

    static void WriteText(XElement sp, TextBody body)
    {
        var txBody = sp.Element(P + "txBody");
        if (txBody == null)
        {
            txBody = new XElement(P + "txBody", new XElement(A + "bodyPr"), new XElement(A + "lstStyle"));
            sp.Add(txBody);
        }

        var old = txBody.Elements(A + "p").ToList();
        foreach (var p in old) p.Remove();
        var last = old.LastOrDefault();

        foreach (var para in body.Paragraphs)
        {
            bool hasSource = para.SourceIndex >= 0 && para.SourceIndex < old.Count;
            var source = hasSource ? old[para.SourceIndex] : last;

            // Untouched paragraphs go back exactly as they were (fields, hyperlinks, mixed formatting...).
            if (hasSource && para.Text == para.OrigText)
                txBody.Add(source);
            else
                txBody.Add(BuildParagraph(para, source));
        }
    }

    static XElement BuildParagraph(Paragraph para, XElement? source)
    {
        var p = new XElement(A + "p");

        var pPr = source?.Element(A + "pPr");
        if (pPr != null) p.Add(new XElement(pPr));

        // Formatting template: the first run of the source paragraph, else its end-of-paragraph properties.
        var template = source?.Elements().FirstOrDefault(e => e.Name == A + "r" || e.Name == A + "fld")?.Element(A + "rPr")
                       ?? source?.Element(A + "endParaRPr");

        var lines = para.Text.Split('\n');
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0) p.Add(new XElement(A + "br", RunProps(template)));
            if (lines[i].Length > 0)
                p.Add(new XElement(A + "r", RunProps(template), new XElement(A + "t", lines[i])));
        }

        var end = source?.Element(A + "endParaRPr");
        if (end != null) p.Add(new XElement(end));
        return p;
    }

    /// <summary>Copies a template into a fresh a:rPr (the template may be an a:endParaRPr).</summary>
    static XElement? RunProps(XElement? template) =>
        template == null ? null : new XElement(A + "rPr", template.Attributes(), template.Elements());
}
