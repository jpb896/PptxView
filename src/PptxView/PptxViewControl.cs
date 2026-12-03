using Microsoft.Graphics.Canvas.UI.Xaml;
using Microsoft.UI.Input;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using PptxView.IO;
using PptxView.Model;
using PptxView.Rendering;
using Windows.Foundation;
using Windows.UI;

namespace PptxView;

/// <summary>
/// WinUI 3 control that displays a presentation one slide at a time and lets the user
/// select and drag shapes. Text editing, resize handles, undo/redo and saving come next.
/// </summary>
public sealed class PptxViewControl : UserControl
{
    readonly CanvasControl _canvas = new();
    readonly SlideRenderer _renderer = new();

    Presentation? _presentation;
    int _slideIndex = -1;
    Shape? _selected;
    Shape? _dragging;
    Point _lastPoint;
    Rect _dest;
    double _scale = 1;

    public event EventHandler? PresentationLoaded;
    public event EventHandler? CurrentSlideChanged;
    public event EventHandler? SelectionChanged;
    public event EventHandler? ContentChanged;

    public PptxViewControl()
    {
        Content = _canvas;
        _canvas.Draw += OnDraw;
        _canvas.PointerPressed += OnPointerPressed;
        _canvas.PointerMoved += OnPointerMoved;
        _canvas.PointerReleased += OnPointerReleased;
        _canvas.PointerCanceled += OnPointerReleased;
        // Win2D recommends releasing the canvas when the control leaves the visual tree.
        Unloaded += (_, _) => _canvas.RemoveFromVisualTree();
    }

    public bool IsReadOnly { get; set; }
    public Presentation? Presentation => _presentation;
    public int SlideCount => _presentation?.Slides.Count ?? 0;
    public int CurrentSlideIndex => _slideIndex;
    public Shape? SelectedShape => _selected;

    /// <summary>True when the presentation has changes that have not been saved.</summary>
    public bool IsModified { get; private set; }

    /// <summary>Writes the presentation as PPTX. Parts the model does not understand are preserved.</summary>
    public async Task SaveAsync(Stream output)
    {
        if (_presentation == null) throw new InvalidOperationException("No presentation is loaded.");
        var buffer = new MemoryStream();
        await Task.Run(() => PptxWriter.Save(_presentation, buffer));
        buffer.Position = 0;
        await buffer.CopyToAsync(output);
        IsModified = false;
    }

    /// <summary>Replaces the text of the selected shape ('\n' starts a new paragraph).</summary>
    public void SetSelectedText(string text)
    {
        if (_selected == null || IsReadOnly) return;
        _selected.SetText(text);
        MarkModified();
    }

    /// <summary>Deletes the selected shape from the current slide.</summary>
    public void DeleteSelected()
    {
        if (_selected == null || IsReadOnly || _presentation == null || _slideIndex < 0) return;
        _presentation.Slides[_slideIndex].Shapes.Remove(_selected);
        SetSelection(null);
        MarkModified();
    }

    void MarkModified()
    {
        IsModified = true;
        ContentChanged?.Invoke(this, EventArgs.Empty);
        _canvas.Invalidate();
    }

    public async Task LoadAsync(Stream stream)
    {
        var buffer = new MemoryStream();
        await stream.CopyToAsync(buffer);
        buffer.Position = 0;
        var presentation = await Task.Run(() => PptxReader.Load(buffer));

        _renderer.Clear();
        _presentation = presentation;
        _slideIndex = -1;
        IsModified = false;
        SetSelection(null);
        PresentationLoaded?.Invoke(this, EventArgs.Empty);
        await GoToSlideAsync(0);
    }

    public async Task GoToSlideAsync(int index)
    {
        if (_presentation == null || index < 0 || index >= _presentation.Slides.Count) return;
        _slideIndex = index;
        SetSelection(null);
        await _renderer.PrepareAsync(_canvas, _presentation.Slides[index]);
        CurrentSlideChanged?.Invoke(this, EventArgs.Empty);
        _canvas.Invalidate();
    }

    void SetSelection(Shape? shape)
    {
        if (ReferenceEquals(_selected, shape)) return;
        _selected = shape;
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    void OnDraw(CanvasControl sender, CanvasDrawEventArgs args)
    {
        var ds = args.DrawingSession;
        ds.Clear(Color.FromArgb(255, 58, 58, 58));
        if (_presentation == null || _slideIndex < 0) return;

        const double margin = 16;
        double availW = Math.Max(1, sender.ActualWidth - 2 * margin);
        double availH = Math.Max(1, sender.ActualHeight - 2 * margin);
        double aspect = _presentation.SlideWidth / _presentation.SlideHeight;
        double w = availW, h = w / aspect;
        if (h > availH) { h = availH; w = h * aspect; }

        _dest = new Rect((sender.ActualWidth - w) / 2, (sender.ActualHeight - h) / 2, w, h);
        _scale = w / _presentation.SlideWidth;

        var slide = _presentation.Slides[_slideIndex];
        _renderer.Draw(ds, _presentation, slide, _dest);

        if (_selected != null)
        {
            var r = SlideRenderer.GetShapeRect(_selected, _dest, _scale);
            ds.DrawRectangle(r, Color.FromArgb(255, 0, 120, 215), 2);
        }
    }

    Shape? HitTest(Point p)
    {
        if (_presentation == null || _slideIndex < 0) return null;
        var shapes = _presentation.Slides[_slideIndex].Shapes;
        for (int i = shapes.Count - 1; i >= 0; i--)
        {
            // Rotation is ignored for hit testing in this first version.
            if (SlideRenderer.GetShapeRect(shapes[i], _dest, _scale).Contains(p)) return shapes[i];
        }
        return null;
    }

    void OnPointerPressed(object sender, PointerRoutedEventArgs e)
    {
        var pt = e.GetCurrentPoint(_canvas).Position;
        var hit = HitTest(pt);
        SetSelection(hit);
        if (hit != null && !IsReadOnly)
        {
            _dragging = hit;
            _lastPoint = pt;
            _canvas.CapturePointer(e.Pointer);
        }
        _canvas.Invalidate();
    }

    void OnPointerMoved(object sender, PointerRoutedEventArgs e)
    {
        if (_dragging == null) return;
        var pt = e.GetCurrentPoint(_canvas).Position;
        _dragging.X += (pt.X - _lastPoint.X) / _scale;
        _dragging.Y += (pt.Y - _lastPoint.Y) / _scale;
        _lastPoint = pt;
        MarkModified();
    }

    void OnPointerReleased(object sender, PointerRoutedEventArgs e)
    {
        if (_dragging == null) return;
        _dragging = null;
        _canvas.ReleasePointerCaptures();
    }
}
