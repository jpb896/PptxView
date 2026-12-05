namespace PptxView.Model;

/// <summary>Straight (non-premultiplied) RGBA colour, independent of any UI framework.</summary>
public readonly record struct Rgba(byte R, byte G, byte B, byte A = 255);

public enum ShapeKind { Rectangle, RoundRectangle, Ellipse, Line, TextBox, Picture }

public enum TextAlign { Left, Center, Right, Justify }

public enum VerticalAnchor { Top, Middle, Bottom }

public sealed class Run
{
    public string Text { get; set; } = "";
    public double? FontSizePt { get; set; }
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public Rgba? Color { get; set; }
    public string? FontFamily { get; set; }
}

public sealed class Paragraph
{
    public List<Run> Runs { get; } = new();
    public TextAlign Align { get; set; }
    public string Text => string.Concat(Runs.Select(r => r.Text));

    // Bookkeeping for the writer: which source paragraph this came from and what it said when loaded.
    internal int SourceIndex = -1;
    internal string? OrigText;
}

public sealed class TextBody
{
    public List<Paragraph> Paragraphs { get; } = new();
    public VerticalAnchor Anchor { get; set; }
    public string PlainText => string.Join("\n", Paragraphs.Select(p => p.Text));

    /// <summary>
    /// Replaces the text. Each '\n' starts a new paragraph. Paragraph and run formatting is
    /// inherited from the existing paragraph at the same position (or the last one).
    /// </summary>
    public void SetPlainText(string text)
    {
        var lines = (text ?? "").Replace("\r\n", "\n").Split('\n');
        var template = Paragraphs.Count > 0 ? Paragraphs : null;

        var result = new List<Paragraph>(lines.Length);
        for (int i = 0; i < lines.Length; i++)
        {
            var existing = template == null ? null : (i < template.Count ? template[i] : template[^1]);
            var fmt = existing?.Runs.FirstOrDefault();
            var para = i < (template?.Count ?? 0) ? template![i] : new Paragraph { Align = existing?.Align ?? TextAlign.Left };
            para.Runs.Clear();
            para.Runs.Add(new Run
            {
                Text = lines[i],
                FontSizePt = fmt?.FontSizePt ?? 18,
                Bold = fmt?.Bold ?? false,
                Italic = fmt?.Italic ?? false,
                Color = fmt?.Color,
                FontFamily = fmt?.FontFamily,
            });
            result.Add(para);
        }

        Paragraphs.Clear();
        Paragraphs.AddRange(result);
    }
}

/// <summary>A positioned object on a slide. All geometry is in EMU (1 pt = 12700 EMU).</summary>
public sealed class Shape
{
    public int Id { get; set; }
    public string Name { get; set; } = "";
    public ShapeKind Kind { get; set; }

    public double X { get; set; }
    public double Y { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
    /// <summary>Clockwise rotation in degrees.</summary>
    public double Rotation { get; set; }

    public Rgba? Fill { get; set; }
    public Rgba? Line { get; set; }
    public double LineWidthEmu { get; set; } = 12700;

    public TextBody? Text { get; set; }
    public byte[]? ImageData { get; set; }

    public string? PlaceholderType { get; set; }
    public int? PlaceholderIndex { get; set; }

    /// <summary>Sets the shape's text, creating a text body if it had none.</summary>
    public void SetText(string text)
    {
        Text ??= new TextBody();
        Text.SetPlainText(text);
    }

    /// <summary>True for shapes inside a group. Geometry edits to those are not written back yet.</summary>
    public bool InGroup { get; internal set; }

    // Values as loaded, so the writer only touches what actually changed.
    internal double OrigX, OrigY, OrigW, OrigH, OrigRot;
    internal string? OrigText;

    internal void Snapshot()
    {
        OrigX = X; OrigY = Y; OrigW = Width; OrigH = Height; OrigRot = Rotation;
        OrigText = Text?.PlainText;
        if (Text != null)
            for (int i = 0; i < Text.Paragraphs.Count; i++)
            {
                Text.Paragraphs[i].SourceIndex = i;
                Text.Paragraphs[i].OrigText = Text.Paragraphs[i].Text;
            }
    }
}

public sealed class Slide
{
    /// <summary>Editable shapes owned by the slide itself, back to front.</summary>
    public List<Shape> Shapes { get; } = new();
    /// <summary>Non-placeholder shapes inherited from layout and master (read-only, drawn behind).</summary>
    public List<Shape> BackgroundShapes { get; } = new();
    public Rgba? Background { get; set; }

    /// <summary>Package path of the slide part this was read from, e.g. ppt/slides/slide1.xml.</summary>
    public string? SourcePath { get; internal set; }
    /// <summary>Ids of top-level shapes found at load time; used to detect deletions on save.</summary>
    internal HashSet<int> SourceShapeIds { get; } = new();
}

public sealed class Presentation
{
    /// <summary>The original file bytes. The writer copies everything it does not change from here.</summary>
    internal byte[]? SourcePackage { get; set; }

    public double SlideWidth { get; set; } = 9144000;
    public double SlideHeight { get; set; } = 6858000;
    public List<Slide> Slides { get; } = new();
}
