using System.Numerics;
using System.Runtime.InteropServices.WindowsRuntime;
using Microsoft.Graphics.Canvas;
using Microsoft.Graphics.Canvas.Text;
using Microsoft.UI.Text;
using PptxView.Model;
using Windows.Foundation;
using Windows.Storage.Streams;
using Windows.UI;

namespace PptxView.Rendering;

/// <summary>Draws a <see cref="Slide"/> with Win2D. Pure drawing: no input handling, no state besides bitmap cache.</summary>
public sealed class SlideRenderer
{
    const double EmuPerPoint = 12700;
    readonly Dictionary<Shape, CanvasBitmap> _bitmaps = new();

    /// <summary>Decodes the slide's pictures. Call before <see cref="Draw"/> when the slide changes.</summary>
    public async Task PrepareAsync(ICanvasResourceCreator creator, Slide slide)
    {
        foreach (var s in slide.BackgroundShapes.Concat(slide.Shapes))
        {
            if (s.Kind != ShapeKind.Picture || s.ImageData == null || _bitmaps.ContainsKey(s)) continue;
            try
            {
                using var ms = new InMemoryRandomAccessStream();
                await ms.WriteAsync(s.ImageData.AsBuffer());
                ms.Seek(0);
                _bitmaps[s] = await CanvasBitmap.LoadAsync(creator, ms);
            }
            catch
            {
                // Formats Windows cannot decode (e.g. EMF/WMF) are skipped for now.
            }
        }
    }

    public void Clear()
    {
        foreach (var b in _bitmaps.Values) b.Dispose();
        _bitmaps.Clear();
    }

    public static Rect GetShapeRect(Shape s, Rect dest, double scale) =>
        new(dest.X + s.X * scale, dest.Y + s.Y * scale, s.Width * scale, s.Height * scale);

    public void Draw(CanvasDrawingSession ds, Presentation pres, Slide slide, Rect dest)
    {
        double scale = dest.Width / pres.SlideWidth;
        ds.FillRectangle(dest, ToColor(slide.Background ?? new Rgba(255, 255, 255)));

        using (ds.CreateLayer(1f, dest)) // clip to the slide
        {
            foreach (var s in slide.BackgroundShapes) DrawShape(ds, s, dest, scale);
            foreach (var s in slide.Shapes) DrawShape(ds, s, dest, scale);
        }
    }

    void DrawShape(CanvasDrawingSession ds, Shape s, Rect dest, double scale)
    {
        var r = GetShapeRect(s, dest, scale);
        var saved = ds.Transform;
        if (s.Rotation != 0)
        {
            var center = new Vector2((float)(r.X + r.Width / 2), (float)(r.Y + r.Height / 2));
            ds.Transform = Matrix3x2.CreateRotation((float)(s.Rotation * Math.PI / 180), center) * saved;
        }

        try
        {
            float stroke = (float)Math.Max(1, s.LineWidthEmu * scale);
            switch (s.Kind)
            {
                case ShapeKind.Picture:
                    if (_bitmaps.TryGetValue(s, out var bmp)) ds.DrawImage(bmp, r);
                    break;

                case ShapeKind.Rectangle:
                case ShapeKind.TextBox:
                    if (s.Fill is { } f1) ds.FillRectangle(r, ToColor(f1));
                    if (s.Line is { } l1) ds.DrawRectangle(r, ToColor(l1), stroke);
                    break;

                case ShapeKind.RoundRectangle:
                    float rad = (float)(Math.Min(r.Width, r.Height) * 0.16667);
                    if (s.Fill is { } f2) ds.FillRoundedRectangle(r, rad, rad, ToColor(f2));
                    if (s.Line is { } l2) ds.DrawRoundedRectangle(r, rad, rad, ToColor(l2), stroke);
                    break;

                case ShapeKind.Ellipse:
                    float cx = (float)(r.X + r.Width / 2), cy = (float)(r.Y + r.Height / 2);
                    float rx = (float)(r.Width / 2), ry = (float)(r.Height / 2);
                    if (s.Fill is { } f3) ds.FillEllipse(cx, cy, rx, ry, ToColor(f3));
                    if (s.Line is { } l3) ds.DrawEllipse(cx, cy, rx, ry, ToColor(l3), stroke);
                    break;

                case ShapeKind.Line:
                    if (s.Line is { } l4)
                        ds.DrawLine((float)r.X, (float)r.Y, (float)(r.X + r.Width), (float)(r.Y + r.Height), ToColor(l4), stroke);
                    break;
            }

            if (s.Text != null) DrawText(ds, s.Text, r, scale);
        }
        finally
        {
            ds.Transform = saved;
        }
    }

    static void DrawText(CanvasDrawingSession ds, TextBody tb, Rect r, double scale)
    {
        float insetX = (float)(91440 * scale), insetY = (float)(45720 * scale);
        float width = (float)Math.Max(1, r.Width - 2 * insetX);
        float height = (float)Math.Max(1, r.Height - 2 * insetY);

        var layouts = new List<CanvasTextLayout>();
        float total = 0;
        foreach (var p in tb.Paragraphs)
        {
            var first = p.Runs.FirstOrDefault();
            var format = new CanvasTextFormat
            {
                FontFamily = first?.FontFamily ?? "Segoe UI",
                FontSize = PxSize(first?.FontSizePt ?? 18, scale),
                HorizontalAlignment = p.Align switch
                {
                    TextAlign.Center => CanvasHorizontalAlignment.Center,
                    TextAlign.Right => CanvasHorizontalAlignment.Right,
                    TextAlign.Justify => CanvasHorizontalAlignment.Justified,
                    _ => CanvasHorizontalAlignment.Left,
                },
                WordWrapping = CanvasWordWrapping.Wrap,
            };

            var text = p.Text;
            var layout = new CanvasTextLayout(ds, text.Length == 0 ? " " : text, format, width, height);

            int pos = 0;
            foreach (var run in p.Runs)
            {
                int len = run.Text.Length;
                if (len > 0)
                {
                    layout.SetFontSize(pos, len, PxSize(run.FontSizePt ?? 18, scale));
                    if (run.FontFamily != null) layout.SetFontFamily(pos, len, run.FontFamily);
                    if (run.Bold) layout.SetFontWeight(pos, len, FontWeights.Bold);
                    if (run.Italic) layout.SetFontStyle(pos, len, Windows.UI.Text.FontStyle.Italic);
                    if (run.Color is { } c) layout.SetColor(pos, len, ToColor(c));
                }
                pos += len;
            }

            layouts.Add(layout);
            total += (float)layout.LayoutBounds.Height;
            format.Dispose();
        }

        float y = (float)r.Y + insetY;
        float spare = height - total;
        if (tb.Anchor == VerticalAnchor.Middle) y += spare / 2;
        else if (tb.Anchor == VerticalAnchor.Bottom) y += spare;

        foreach (var layout in layouts)
        {
            ds.DrawTextLayout(layout, (float)r.X + insetX, y, Color.FromArgb(255, 0, 0, 0));
            y += (float)layout.LayoutBounds.Height;
            layout.Dispose();
        }
    }

    static float PxSize(double pt, double scale) => (float)Math.Max(1, pt * EmuPerPoint * scale);

    static Color ToColor(Rgba c) => Color.FromArgb(c.A, c.R, c.G, c.B);
}
