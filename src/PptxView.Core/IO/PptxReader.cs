using System.IO.Compression;
using System.Xml.Linq;
using PptxView.Model;

namespace PptxView.IO;

/// <summary>
/// Minimal OOXML (.pptx) reader that builds the framework-independent <see cref="Presentation"/> model.
/// Handles slide size, slide order, theme colours/fonts, placeholder geometry inheritance
/// (slide -> layout -> master), groups, pictures, preset shapes and basic text runs.
/// </summary>
public static class PptxReader
{
    static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    static readonly XNamespace Rel = "http://schemas.openxmlformats.org/package/2006/relationships";

    // ---------------------------------------------------------------- package access

    sealed class Pkg
    {
        readonly ZipArchive _zip;
        readonly Dictionary<string, XDocument> _xml = new();
        public Pkg(ZipArchive zip) => _zip = zip;

        public XDocument? Xml(string path)
        {
            if (_xml.TryGetValue(path, out var cached)) return cached;
            var entry = _zip.GetEntry(path);
            if (entry == null) return null;
            using var s = entry.Open();
            var doc = XDocument.Load(s);
            _xml[path] = doc;
            return doc;
        }

        public byte[]? Bytes(string path)
        {
            var entry = _zip.GetEntry(path);
            if (entry == null) return null;
            using var s = entry.Open();
            using var ms = new MemoryStream();
            s.CopyTo(ms);
            return ms.ToArray();
        }

        public Dictionary<string, (string Type, string Target)> Rels(string partPath)
        {
            var result = new Dictionary<string, (string, string)>();
            int slash = partPath.LastIndexOf('/');
            string dir = slash >= 0 ? partPath[..slash] : "";
            string name = slash >= 0 ? partPath[(slash + 1)..] : partPath;
            var relsPath = (dir.Length > 0 ? dir + "/" : "") + "_rels/" + name + ".rels";
            var doc = Xml(relsPath);
            if (doc?.Root == null) return result;
            foreach (var r in doc.Root.Elements(Rel + "Relationship"))
            {
                if ((string?)r.Attribute("TargetMode") == "External") continue;
                var id = (string?)r.Attribute("Id");
                var type = (string?)r.Attribute("Type");
                var target = (string?)r.Attribute("Target");
                if (id == null || type == null || target == null) continue;
                result[id] = (type, Resolve(partPath, target));
            }
            return result;
        }
    }

    static string Resolve(string partPath, string target)
    {
        if (target.StartsWith('/')) return target.TrimStart('/');
        int slash = partPath.LastIndexOf('/');
        var parts = new List<string>((slash >= 0 ? partPath[..slash] : "").Split('/', StringSplitOptions.RemoveEmptyEntries));
        foreach (var seg in target.Split('/'))
        {
            if (seg == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
            else if (seg != "." && seg.Length > 0) parts.Add(seg);
        }
        return string.Join('/', parts);
    }

    sealed class Ctx
    {
        public Pkg Pkg = null!;
        public XDocument? Layout, Master;
        public Dictionary<string, Rgba> Theme = new();
        public string Major = "Calibri", Minor = "Calibri";
    }

    sealed record Part(string Path, Dictionary<string, (string Type, string Target)> Rels);

    /// <summary>Affine map (scale + translate) used to flatten nested group transforms.</summary>
    readonly record struct Map(double Sx, double Sy, double Tx, double Ty)
    {
        public static Map Identity => new(1, 1, 0, 0);
        public Map Then(Map p) => new(Sx * p.Sx, Sy * p.Sy, Tx * p.Sx + p.Tx, Ty * p.Sy + p.Ty);
    }

    // ---------------------------------------------------------------- entry point

    public static Presentation Load(Stream stream)
    {
        byte[] bytes;
        using (var copy = new MemoryStream())
        {
            stream.CopyTo(copy);
            bytes = copy.ToArray();
        }
        using var zip = new ZipArchive(new MemoryStream(bytes), ZipArchiveMode.Read);
        var pkg = new Pkg(zip);

        var presPath = pkg.Rels("").Values.FirstOrDefault(r => r.Type.EndsWith("/officeDocument")).Target
                       ?? "ppt/presentation.xml";
        var presDoc = pkg.Xml(presPath) ?? throw new InvalidDataException("Not a valid PPTX: presentation part missing.");

        var pres = new Presentation { SourcePackage = bytes };
        var sz = presDoc.Root!.Element(P + "sldSz");
        if (sz != null)
        {
            pres.SlideWidth = (double?)sz.Attribute("cx") ?? pres.SlideWidth;
            pres.SlideHeight = (double?)sz.Attribute("cy") ?? pres.SlideHeight;
        }

        var presRels = pkg.Rels(presPath);
        var ids = presDoc.Root.Element(P + "sldIdLst")?.Elements(P + "sldId") ?? Enumerable.Empty<XElement>();
        foreach (var id in ids)
        {
            var rid = (string?)id.Attribute(R + "id");
            if (rid == null || !presRels.TryGetValue(rid, out var rel)) continue;
            var slide = LoadSlide(pkg, rel.Target);
            if (slide != null) pres.Slides.Add(slide);
        }
        return pres;
    }

    static Slide? LoadSlide(Pkg pkg, string slidePath)
    {
        var doc = pkg.Xml(slidePath);
        if (doc?.Root == null) return null;

        var ctx = new Ctx { Pkg = pkg };
        var slideRels = pkg.Rels(slidePath);

        var layoutPath = slideRels.Values.FirstOrDefault(r => r.Type.EndsWith("/slideLayout")).Target;
        var layoutRels = new Dictionary<string, (string Type, string Target)>();
        if (layoutPath != null) { ctx.Layout = pkg.Xml(layoutPath); layoutRels = pkg.Rels(layoutPath); }

        var masterPath = layoutRels.Values.FirstOrDefault(r => r.Type.EndsWith("/slideMaster")).Target;
        var masterRels = new Dictionary<string, (string Type, string Target)>();
        if (masterPath != null) { ctx.Master = pkg.Xml(masterPath); masterRels = pkg.Rels(masterPath); }

        var themePath = masterRels.Values.FirstOrDefault(r => r.Type.EndsWith("/theme")).Target;
        if (themePath != null) LoadTheme(pkg.Xml(themePath), ctx);

        var slide = new Slide
        {
            Background = Bg(doc, ctx) ?? Bg(ctx.Layout, ctx) ?? Bg(ctx.Master, ctx),
            SourcePath = slidePath,
        };

        bool slideShowsMaster = (string?)doc.Root.Attribute("showMasterSp") != "0";
        bool layoutShowsMaster = (string?)ctx.Layout?.Root?.Attribute("showMasterSp") != "0";
        if (slideShowsMaster)
        {
            if (layoutShowsMaster && ctx.Master != null && masterPath != null)
                ParseTree(SpTree(ctx.Master), new Part(masterPath, masterRels), ctx, Map.Identity, true, slide.BackgroundShapes);
            if (ctx.Layout != null && layoutPath != null)
                ParseTree(SpTree(ctx.Layout), new Part(layoutPath, layoutRels), ctx, Map.Identity, true, slide.BackgroundShapes);
        }

        ParseTree(SpTree(doc), new Part(slidePath, slideRels), ctx, Map.Identity, false, slide.Shapes);
        foreach (var s in slide.Shapes.Where(s => !s.InGroup)) slide.SourceShapeIds.Add(s.Id);
        return slide;
    }

    static XElement? SpTree(XDocument d) => d.Root?.Element(P + "cSld")?.Element(P + "spTree");

    // ---------------------------------------------------------------- theme and colours

    static void LoadTheme(XDocument? doc, Ctx ctx)
    {
        var te = doc?.Root?.Element(A + "themeElements");
        if (te == null) return;
        var empty = new Dictionary<string, Rgba>();
        var scheme = te.Element(A + "clrScheme");
        if (scheme != null)
            foreach (var c in scheme.Elements())
            {
                var col = ParseSolid(c, empty);
                if (col != null) ctx.Theme[c.Name.LocalName] = col.Value;
            }
        var fonts = te.Element(A + "fontScheme");
        ctx.Major = (string?)fonts?.Element(A + "majorFont")?.Element(A + "latin")?.Attribute("typeface") ?? ctx.Major;
        ctx.Minor = (string?)fonts?.Element(A + "minorFont")?.Element(A + "latin")?.Attribute("typeface") ?? ctx.Minor;
    }

    static Rgba? Bg(XDocument? d, Ctx ctx)
    {
        var bg = d?.Descendants(P + "bg").FirstOrDefault();
        if (bg == null) return null;
        var bgPr = bg.Element(P + "bgPr");
        if (bgPr != null) return ParseFill(bgPr, ctx.Theme);
        return ParseSolid(bg.Element(P + "bgRef"), ctx.Theme);
    }

    /// <summary>Solid fill, or the first gradient stop as an approximation. Null for noFill / none.</summary>
    static Rgba? ParseFill(XElement? props, Dictionary<string, Rgba> theme)
    {
        var solid = props?.Element(A + "solidFill");
        if (solid != null) return ParseSolid(solid, theme);
        var stop = props?.Element(A + "gradFill")?.Element(A + "gsLst")?.Elements(A + "gs").FirstOrDefault();
        return ParseSolid(stop, theme);
    }

    /// <summary>Reads the colour child (srgbClr, schemeClr, sysClr, prstClr) of a holder element.</summary>
    static Rgba? ParseSolid(XElement? holder, Dictionary<string, Rgba> theme)
    {
        var c = holder?.Elements().FirstOrDefault(e =>
            e.Name.Namespace == A && e.Name.LocalName is "srgbClr" or "schemeClr" or "sysClr" or "prstClr");
        if (c == null) return null;

        Rgba? rgb = c.Name.LocalName switch
        {
            "srgbClr" => Hex((string?)c.Attribute("val")),
            "sysClr" => Hex((string?)c.Attribute("lastClr")),
            "schemeClr" => Scheme((string?)c.Attribute("val"), theme),
            _ => null,
        };
        if (rgb is not { } col) return null;

        var lumMod = (double?)c.Element(A + "lumMod")?.Attribute("val");
        var lumOff = (double?)c.Element(A + "lumOff")?.Attribute("val");
        if (lumMod != null || lumOff != null)
            col = ApplyLum(col, (lumMod ?? 100000) / 100000.0, (lumOff ?? 0) / 100000.0);

        var alpha = (double?)c.Element(A + "alpha")?.Attribute("val");
        if (alpha != null) col = col with { A = (byte)Math.Round(alpha.Value / 100000.0 * 255) };
        return col;
    }

    static Rgba? Hex(string? s) =>
        s is { Length: 6 }
            ? new Rgba(Convert.ToByte(s[..2], 16), Convert.ToByte(s[2..4], 16), Convert.ToByte(s[4..6], 16))
            : null;

    static Rgba? Scheme(string? name, Dictionary<string, Rgba> theme)
    {
        if (name == null) return null;
        name = name switch { "tx1" => "dk1", "bg1" => "lt1", "tx2" => "dk2", "bg2" => "lt2", _ => name };
        return theme.TryGetValue(name, out var c) ? c : null;
    }

    static Rgba ApplyLum(Rgba c, double mod, double off)
    {
        double r = c.R / 255.0, g = c.G / 255.0, b = c.B / 255.0;
        double max = Math.Max(r, Math.Max(g, b)), min = Math.Min(r, Math.Min(g, b));
        double l = (max + min) / 2, h = 0, s = 0, d = max - min;
        if (d > 1e-9)
        {
            s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
            if (max == r) h = (g - b) / d + (g < b ? 6 : 0);
            else if (max == g) h = (b - r) / d + 2;
            else h = (r - g) / d + 4;
            h /= 6;
        }
        l = Math.Clamp(l * mod + off, 0, 1);
        double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
        double F(double t)
        {
            if (t < 0) t += 1;
            if (t > 1) t -= 1;
            if (t < 1.0 / 6) return p + (q - p) * 6 * t;
            if (t < 0.5) return q;
            if (t < 2.0 / 3) return p + (q - p) * (2.0 / 3 - t) * 6;
            return p;
        }
        byte Byte(double v) => (byte)Math.Round(Math.Clamp(v, 0, 1) * 255);
        return s == 0
            ? new Rgba(Byte(l), Byte(l), Byte(l), c.A)
            : new Rgba(Byte(F(h + 1.0 / 3)), Byte(F(h)), Byte(F(h - 1.0 / 3)), c.A);
    }

    // ---------------------------------------------------------------- shape tree

    static double D(XElement? e, string attr) => (double?)e?.Attribute(attr) ?? 0;

    static void ParseTree(XElement? tree, Part part, Ctx ctx, Map map, bool skipPlaceholders, List<Shape> output, bool inGroup = false)
    {
        if (tree == null) return;
        foreach (var el in tree.Elements())
        {
            if (el.Name == P + "sp" || el.Name == P + "cxnSp")
            {
                var s = ParseSp(el, ctx, map, skipPlaceholders);
                if (s != null) { s.InGroup = inGroup; s.Snapshot(); output.Add(s); }
            }
            else if (el.Name == P + "pic")
            {
                var s = ParsePic(el, part, ctx, map);
                if (s != null) { s.InGroup = inGroup; s.Snapshot(); output.Add(s); }
            }
            else if (el.Name == P + "grpSp")
            {
                ParseTree(el, part, ctx, GroupMap(el).Then(map), skipPlaceholders, output, inGroup: true);
            }
        }
    }

    static Map GroupMap(XElement grp)
    {
        var x = grp.Element(P + "grpSpPr")?.Element(A + "xfrm");
        if (x == null) return Map.Identity;
        var off = x.Element(A + "off"); var ext = x.Element(A + "ext");
        var chOff = x.Element(A + "chOff"); var chExt = x.Element(A + "chExt");
        double cw = D(chExt, "cx"), ch = D(chExt, "cy");
        double sx = cw == 0 ? 1 : D(ext, "cx") / cw;
        double sy = ch == 0 ? 1 : D(ext, "cy") / ch;
        return new Map(sx, sy, D(off, "x") - D(chOff, "x") * sx, D(off, "y") - D(chOff, "y") * sy);
    }

    static XElement? FindPh(XDocument? doc, string? type, string? idx)
    {
        if (doc == null) return null;
        var phs = doc.Descendants(P + "sp")
            .Select(sp => (Sp: sp, Ph: sp.Element(P + "nvSpPr")?.Element(P + "nvPr")?.Element(P + "ph")))
            .Where(x => x.Ph != null)
            .ToList();
        if (idx != null)
        {
            var byIdx = phs.FirstOrDefault(x => (string?)x.Ph!.Attribute("idx") == idx);
            if (byIdx.Sp != null) return byIdx.Sp;
        }
        var t = NormType(type);
        return phs.FirstOrDefault(x => NormType((string?)x.Ph!.Attribute("type")) == t).Sp;
    }

    static string NormType(string? t) => t switch
    {
        null or "body" or "subTitle" or "obj" => "body",
        "ctrTitle" => "title",
        _ => t,
    };

    static Shape? ParseSp(XElement sp, Ctx ctx, Map map, bool skipPlaceholders)
    {
        bool isCxn = sp.Name == P + "cxnSp";
        var nv = sp.Element(isCxn ? P + "nvCxnSpPr" : P + "nvSpPr");
        var cNvPr = nv?.Element(P + "cNvPr");
        var ph = nv?.Element(P + "nvPr")?.Element(P + "ph");
        if (ph != null && skipPlaceholders) return null;

        var phType = (string?)ph?.Attribute("type");
        var phIdx = (string?)ph?.Attribute("idx");
        var spPr = sp.Element(P + "spPr");

        var xfrm = spPr?.Element(A + "xfrm");
        if (xfrm == null && ph != null)
        {
            xfrm = FindPh(ctx.Layout, phType, phIdx)?.Element(P + "spPr")?.Element(A + "xfrm")
                   ?? FindPh(ctx.Master, phType, phIdx)?.Element(P + "spPr")?.Element(A + "xfrm");
        }
        if (xfrm == null) return null;

        var off = xfrm.Element(A + "off"); var ext = xfrm.Element(A + "ext");
        var shape = new Shape
        {
            Id = (int?)cNvPr?.Attribute("id") ?? 0,
            Name = (string?)cNvPr?.Attribute("name") ?? "",
            X = D(off, "x") * map.Sx + map.Tx,
            Y = D(off, "y") * map.Sy + map.Ty,
            Width = D(ext, "cx") * map.Sx,
            Height = D(ext, "cy") * map.Sy,
            Rotation = D(xfrm, "rot") / 60000.0,
            PlaceholderType = phType,
            PlaceholderIndex = int.TryParse(phIdx, out var pi) ? pi : null,
        };

        var prst = (string?)spPr?.Element(A + "prstGeom")?.Attribute("prst");
        bool txBox = (string?)nv?.Element(P + "cNvSpPr")?.Attribute("txBox") == "1";
        shape.Kind = prst switch
        {
            "ellipse" => ShapeKind.Ellipse,
            "roundRect" => ShapeKind.RoundRectangle,
            "line" or "straightConnector1" => ShapeKind.Line,
            _ => (txBox || ph != null) ? ShapeKind.TextBox : ShapeKind.Rectangle,
        };
        if (isCxn) shape.Kind = ShapeKind.Line;

        shape.Fill = ParseFill(spPr, ctx.Theme);
        var ln = spPr?.Element(A + "ln");
        shape.Line = ParseSolid(ln?.Element(A + "solidFill"), ctx.Theme);
        var lw = D(ln, "w");
        if (lw > 0) shape.LineWidthEmu = lw;
        if (shape.Kind == ShapeKind.Line && shape.Line == null && ctx.Theme.TryGetValue("dk1", out var dk1))
            shape.Line = dk1;

        shape.Text = ParseText(sp.Element(P + "txBody"), ctx, ph, phType, phIdx);
        return shape;
    }

    static Shape? ParsePic(XElement pic, Part part, Ctx ctx, Map map)
    {
        var cNvPr = pic.Element(P + "nvPicPr")?.Element(P + "cNvPr");
        var xfrm = pic.Element(P + "spPr")?.Element(A + "xfrm");
        var rid = (string?)pic.Element(P + "blipFill")?.Element(A + "blip")?.Attribute(R + "embed");
        if (xfrm == null || rid == null || !part.Rels.TryGetValue(rid, out var rel)) return null;

        var off = xfrm.Element(A + "off"); var ext = xfrm.Element(A + "ext");
        return new Shape
        {
            Id = (int?)cNvPr?.Attribute("id") ?? 0,
            Name = (string?)cNvPr?.Attribute("name") ?? "",
            Kind = ShapeKind.Picture,
            X = D(off, "x") * map.Sx + map.Tx,
            Y = D(off, "y") * map.Sy + map.Ty,
            Width = D(ext, "cx") * map.Sx,
            Height = D(ext, "cy") * map.Sy,
            Rotation = D(xfrm, "rot") / 60000.0,
            ImageData = ctx.Pkg.Bytes(rel.Target),
        };
    }

    // ---------------------------------------------------------------- text

    static double DefaultSize(Ctx ctx, string? phType, bool hasPh)
    {
        string style = phType is "title" or "ctrTitle" ? "titleStyle" : hasPh ? "bodyStyle" : "otherStyle";
        var sz = (double?)ctx.Master?.Root?.Element(P + "txStyles")?.Element(P + style)
            ?.Element(A + "lvl1pPr")?.Element(A + "defRPr")?.Attribute("sz");
        return sz.HasValue ? sz.Value / 100.0 : 18;
    }

    static string ResolveFont(string? typeface, Ctx ctx, bool isTitle) => typeface switch
    {
        null => isTitle ? ctx.Major : ctx.Minor,
        "+mj-lt" => ctx.Major,
        "+mn-lt" => ctx.Minor,
        _ => typeface,
    };

    static TextBody? ParseText(XElement? txBody, Ctx ctx, XElement? ph, string? phType, string? phIdx)
    {
        if (txBody == null) return null;
        var tb = new TextBody();
        bool hasPh = ph != null;
        bool isTitle = phType is "title" or "ctrTitle";
        double defSize = DefaultSize(ctx, phType, hasPh);

        var bodyPr = txBody.Element(A + "bodyPr");
        double fontScale = ((double?)bodyPr?.Element(A + "normAutofit")?.Attribute("fontScale") ?? 100000) / 100000.0;

        string? anchor = (string?)bodyPr?.Attribute("anchor");
        if (anchor == null && hasPh)
        {
            anchor = (string?)FindPh(ctx.Layout, phType, phIdx)?.Element(P + "txBody")?.Element(A + "bodyPr")?.Attribute("anchor")
                     ?? (string?)FindPh(ctx.Master, phType, phIdx)?.Element(P + "txBody")?.Element(A + "bodyPr")?.Attribute("anchor");
        }
        tb.Anchor = anchor switch { "ctr" => VerticalAnchor.Middle, "b" => VerticalAnchor.Bottom, _ => VerticalAnchor.Top };

        Rgba? defaultColor = ctx.Theme.TryGetValue("dk1", out var dk1) ? dk1 : null;

        foreach (var p in txBody.Elements(A + "p"))
        {
            var para = new Paragraph
            {
                Align = (string?)p.Element(A + "pPr")?.Attribute("algn") switch
                {
                    "ctr" => TextAlign.Center,
                    "r" => TextAlign.Right,
                    "just" => TextAlign.Justify,
                    _ => TextAlign.Left,
                },
            };

            foreach (var e in p.Elements())
            {
                if (e.Name == A + "br")
                {
                    para.Runs.Add(new Run { Text = "\n", FontSizePt = defSize * fontScale });
                }
                else if (e.Name == A + "r" || e.Name == A + "fld")
                {
                    var rPr = e.Element(A + "rPr");
                    double? sz = (double?)rPr?.Attribute("sz");
                    para.Runs.Add(new Run
                    {
                        Text = (string?)e.Element(A + "t") ?? "",
                        FontSizePt = (sz.HasValue ? sz.Value / 100.0 : defSize) * fontScale,
                        Bold = (string?)rPr?.Attribute("b") == "1",
                        Italic = (string?)rPr?.Attribute("i") == "1",
                        Color = ParseSolid(rPr?.Element(A + "solidFill"), ctx.Theme) ?? defaultColor,
                        FontFamily = ResolveFont((string?)rPr?.Element(A + "latin")?.Attribute("typeface"), ctx, isTitle),
                    });
                }
            }
            tb.Paragraphs.Add(para);
        }
        return tb.Paragraphs.Any(x => x.Text.Length > 0) ? tb : null;
    }
}
