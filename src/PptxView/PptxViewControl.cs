using Microsoft.Graphics.Canvas.UI.Xaml;
using Microsoft.UI.Input;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Microsoft.UI.Xaml.Input;
using Microsoft.UI.Xaml.Media;
using PptxView.IO;
using PptxView.Model;
using PptxView.Rendering;
using Windows.Foundation;
using Windows.System;
using Windows.UI;
using Windows.UI.Core;

namespace PptxView;

/// <summary>
/// WinUI 3 control that displays a presentation one slide at a time.
/// Interaction: click to select, drag to move, drag the eight grips to resize, arrow keys to nudge
/// (Shift = 10x), Delete to remove, double-click / F2 / Enter to edit text in place
/// (Ctrl+Enter or clicking away commits, Esc cancels).
/// </summary>
public sealed class PptxViewControl : UserControl
{
    enum Grip { None, NW, N, NE, E, SE, S, SW, W, Move }

    const double GripSize = 8;           // drawn size in px
    const double GripHitRadius = 8;      // hit-test slop in px
    const double MinShapeEmu = 91440;    // 0.1 inch
    const double NudgeEmu = 12700;       // 1 pt

    readonly Grid _root = new();
    readonly CanvasControl _canvas = new();
    readonly TextBox _editor = new()
    {
        AcceptsReturn = true,
        TextWrapping = TextWrapping.Wrap,
        Visibility = Visibility.Collapsed,
        HorizontalAlignment = HorizontalAlignment.Left,
        VerticalAlignment = VerticalAlignment.Top,
        Padding = new Thickness(4),
        MinWidth = 0,
        MinHeight = 0,
    };
    readonly SlideRenderer _renderer = new();

    Presentation? _presentation;
    int _slideIndex = -1;
    Shape? _selected;

    // drag state
    Grip _grip = Grip.None;
    Shape? _active;
    Point _startPoint;
    (double X, double Y, double W, double H) _orig;
    InputSystemCursorShape _cursorShape = InputSystemCursorShape.Arrow;

    // text editing state
    Shape? _editing;
    string _editingOriginalText = "";

    // layout of the slide inside the canvas
    Rect _dest;
    double _scale = 1;

    public event EventHandler? PresentationLoaded;
    public event EventHandler? CurrentSlideChanged;
    public event EventHandler? SelectionChanged;
    public event EventHandler? ContentChanged;

    public PptxViewControl()
    {
        _root.Children.Add(_canvas);
        _root.Children.Add(_editor);
        Content = _root;

        IsTabStop = true;
        KeyDown += OnKeyDown;

        _canvas.Draw += OnDraw;
        _canvas.SizeChanged += (_, _) => CommitEdit();
        _canvas.PointerPressed += OnPointerPressed;
        _canvas.PointerMoved += OnPointerMoved;
        _canvas.PointerReleased += OnPointerReleased;
        _canvas.PointerCanceled += OnPointerReleased;
        _canvas.PointerExited += (_, _) => SetCursor(InputSystemCursorShape.Arrow);
        _canvas.DoubleTapped += OnDoubleTapped;

        _editor.LostFocus += (_, _) => CommitEdit();
        _editor.KeyDown += OnEditorKeyDown;

        // Win2D recommends releasing the canvas when the control leaves the visual tree.
        Unloaded += (_, _) => _canvas.RemoveFromVisualTree();
    }

    // ---------------------------------------------------------------- public API

    public bool IsReadOnly { get; set; }
    public Presentation? Presentation => _presentation;
    public int SlideCount => _presentation?.Slides.Count ?? 0;
    public int CurrentSlideIndex => _slideIndex;
    public Shape? SelectedShape => _selected;

    /// <summary>True when the presentation has changes that have not been saved.</summary>
    public bool IsModified { get; private set; }

    public async Task LoadAsync(Stream stream)
    {
        var buffer = new MemoryStream();
        await stream.CopyToAsync(buffer);
        buffer.Position = 0;
        var presentation = await Task.Run(() => PptxReader.Load(buffer));

        CancelEdit();
        _renderer.Clear();
        _presentation = presentation;
        _slideIndex = -1;
        IsModified = false;
        SetSelection(null);
        PresentationLoaded?.Invoke(this, EventArgs.Empty);
        await GoToSlideAsync(0);
    }

    /// <summary>Writes the presentation as PPTX. Parts the model does not understand are preserved.</summary>
    public async Task SaveAsync(Stream output)
    {
        if (_presentation == null) throw new InvalidOperationException("No presentation is loaded.");
        CommitEdit();
        var buffer = new MemoryStream();
        await Task.Run(() => PptxWriter.Save(_presentation, buffer));
        buffer.Position = 0;
        await buffer.CopyToAsync(output);
        IsModified = false;
    }

    public async Task GoToSlideAsync(int index)
    {
        if (_presentation == null || index < 0 || index >= _presentation.Slides.Count) return;
        CommitEdit();
        _slideIndex = index;
        SetSelection(null);
        await _renderer.PrepareAsync(_canvas, _presentation.Slides[index]);
        CurrentSlideChanged?.Invoke(this, EventArgs.Empty);
        _canvas.Invalidate();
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
        CancelEdit();
        _presentation.Slides[_slideIndex].Shapes.Remove(_selected);
        SetSelection(null);
        MarkModified();
    }

    /// <summary>Starts editing the selected shape's text in place.</summary>
    public void BeginEditSelected()
    {
        if (_selected != null) BeginEdit(_selected);
    }

    /// <summary>Ends in-place editing and applies the typed text.</summary>
    public void CommitEdit()
    {
        if (_editing == null) return;
        var shape = _editing;
        _editing = null; // first, so the LostFocus raised by hiding the editor is a no-op

        var text = _editor.Text.Replace("\r\n", "\n").Replace('\r', '\n');
        _editor.Visibility = Visibility.Collapsed;

        if (text != _editingOriginalText)
        {
            shape.SetText(text);
            MarkModified();
        }
        else
        {
            _canvas.Invalidate();
        }
    }

    /// <summary>Ends in-place editing and throws the typed text away.</summary>
    public void CancelEdit()
    {
        if (_editing == null) return;
        _editing = null;
        _editor.Visibility = Visibility.Collapsed;
        _canvas.Invalidate();
    }

    // ---------------------------------------------------------------- state helpers

    void SetSelection(Shape? shape)
    {
        if (ReferenceEquals(_selected, shape)) return;
        _selected = shape;
        SelectionChanged?.Invoke(this, EventArgs.Empty);
    }

    void MarkModified()
    {
        IsModified = true;
        ContentChanged?.Invoke(this, EventArgs.Empty);
        _canvas.Invalidate();
    }

    bool CanResize(Shape s) => !IsReadOnly && s.Rotation == 0; // rotated shapes can move but not resize yet

    // ---------------------------------------------------------------- drawing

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

        if (_selected == null) return;

        var blue = Color.FromArgb(255, 0, 120, 215);
        var r = SlideRenderer.GetShapeRect(_selected, _dest, _scale);
        ds.DrawRectangle(r, blue, 2);

        if (CanResize(_selected) && _editing == null)
        {
            foreach (var (_, p) in GripPoints(r))
            {
                var g = new Rect(p.X - GripSize / 2, p.Y - GripSize / 2, GripSize, GripSize);
                ds.FillRectangle(g, Color.FromArgb(255, 255, 255, 255));
                ds.DrawRectangle(g, blue, 1);
            }
        }
    }

    static IEnumerable<(Grip Grip, Point Point)> GripPoints(Rect r)
    {
        double l = r.X, c = r.X + r.Width / 2, rt = r.X + r.Width;
        double t = r.Y, m = r.Y + r.Height / 2, b = r.Y + r.Height;
        yield return (Grip.NW, new Point(l, t));
        yield return (Grip.N, new Point(c, t));
        yield return (Grip.NE, new Point(rt, t));
        yield return (Grip.E, new Point(rt, m));
        yield return (Grip.SE, new Point(rt, b));
        yield return (Grip.S, new Point(c, b));
        yield return (Grip.SW, new Point(l, b));
        yield return (Grip.W, new Point(l, m));
    }

    // ---------------------------------------------------------------- hit testing

    Shape? HitTest(Point p)
    {
        if (_presentation == null || _slideIndex < 0) return null;
        var shapes = _presentation.Slides[_slideIndex].Shapes;
        for (int i = shapes.Count - 1; i >= 0; i--)
        {
            // Rotation is ignored for hit testing in this version.
            if (SlideRenderer.GetShapeRect(shapes[i], _dest, _scale).Contains(p)) return shapes[i];
        }
        return null;
    }

    Grip HitGrip(Point p)
    {
        if (_selected == null || !CanResize(_selected)) return Grip.None;
        var r = SlideRenderer.GetShapeRect(_selected, _dest, _scale);
        foreach (var (grip, pt) in GripPoints(r))
            if (Math.Abs(p.X - pt.X) <= GripHitRadius && Math.Abs(p.Y - pt.Y) <= GripHitRadius)
                return grip;
        return Grip.None;
    }

    // ---------------------------------------------------------------- pointer

    void OnPointerPressed(object sender, PointerRoutedEventArgs e)
    {
        Focus(FocusState.Pointer); // also commits an open editor via its LostFocus
        var pt = e.GetCurrentPoint(_canvas).Position;

        var grip = HitGrip(pt);
        Shape? target;
        if (grip != Grip.None)
        {
            target = _selected;
        }
        else
        {
            target = HitTest(pt);
            SetSelection(target);
            grip = target != null && !IsReadOnly ? Grip.Move : Grip.None;
        }

        if (target != null && grip != Grip.None)
        {
            _grip = grip;
            _active = target;
            _startPoint = pt;
            _orig = (target.X, target.Y, target.Width, target.Height);
            _canvas.CapturePointer(e.Pointer);
        }
        _canvas.Invalidate();
    }

    void OnPointerMoved(object sender, PointerRoutedEventArgs e)
    {
        var pt = e.GetCurrentPoint(_canvas).Position;
        if (_grip == Grip.None || _active == null)
        {
            UpdateHoverCursor(pt);
            return;
        }

        // Always computed from the press position, so there is no accumulated drift.
        double dx = (pt.X - _startPoint.X) / _scale;
        double dy = (pt.Y - _startPoint.Y) / _scale;

        if (_grip == Grip.Move)
        {
            _active.X = _orig.X + dx;
            _active.Y = _orig.Y + dy;
        }
        else
        {
            Resize(_active, _grip, dx, dy);
        }
        MarkModified();
    }

    void OnPointerReleased(object sender, PointerRoutedEventArgs e)
    {
        if (_grip == Grip.None) return;
        _grip = Grip.None;
        _active = null;
        _canvas.ReleasePointerCaptures();
    }

    void Resize(Shape s, Grip grip, double dx, double dy)
    {
        double x = _orig.X, y = _orig.Y, w = _orig.W, h = _orig.H;

        bool left = grip is Grip.NW or Grip.W or Grip.SW;
        bool right = grip is Grip.NE or Grip.E or Grip.SE;
        bool top = grip is Grip.NW or Grip.N or Grip.NE;
        bool bottom = grip is Grip.SW or Grip.S or Grip.SE;

        if (left)
        {
            double nx = Math.Min(x + dx, x + w - MinShapeEmu);
            w = x + w - nx;
            x = nx;
        }
        else if (right)
        {
            w = Math.Max(MinShapeEmu, w + dx);
        }

        if (top)
        {
            double ny = Math.Min(y + dy, y + h - MinShapeEmu);
            h = y + h - ny;
            y = ny;
        }
        else if (bottom)
        {
            h = Math.Max(MinShapeEmu, h + dy);
        }

        s.X = x; s.Y = y; s.Width = w; s.Height = h;
    }

    void UpdateHoverCursor(Point pt)
    {
        var grip = HitGrip(pt);
        if (grip == Grip.None && !IsReadOnly && HitTest(pt) != null) grip = Grip.Move;

        SetCursor(grip switch
        {
            Grip.NW or Grip.SE => InputSystemCursorShape.SizeNorthwestSoutheast,
            Grip.NE or Grip.SW => InputSystemCursorShape.SizeNortheastSouthwest,
            Grip.N or Grip.S => InputSystemCursorShape.SizeNorthSouth,
            Grip.E or Grip.W => InputSystemCursorShape.SizeWestEast,
            Grip.Move => InputSystemCursorShape.SizeAll,
            _ => InputSystemCursorShape.Arrow,
        });
    }

    void SetCursor(InputSystemCursorShape shape)
    {
        if (shape == _cursorShape) return;
        _cursorShape = shape;
        ProtectedCursor = InputSystemCursor.Create(shape);
    }

    void OnDoubleTapped(object sender, DoubleTappedRoutedEventArgs e)
    {
        if (IsReadOnly) return;
        var hit = HitTest(e.GetPosition(_canvas));
        if (hit == null) return;
        SetSelection(hit);
        BeginEdit(hit);
    }

    // ---------------------------------------------------------------- keyboard

    void OnKeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (_editing != null || _selected == null) return; // the editor handles its own keys

        bool shift = InputKeyboardSource.GetKeyStateForCurrentThread(VirtualKey.Shift).HasFlag(CoreVirtualKeyStates.Down);
        double step = shift ? NudgeEmu * 10 : NudgeEmu;

        switch (e.Key)
        {
            case VirtualKey.Delete:
                DeleteSelected();
                break;
            case VirtualKey.Left: Nudge(-step, 0); break;
            case VirtualKey.Right: Nudge(step, 0); break;
            case VirtualKey.Up: Nudge(0, -step); break;
            case VirtualKey.Down: Nudge(0, step); break;
            case VirtualKey.F2:
            case VirtualKey.Enter:
                BeginEditSelected();
                break;
            default:
                return;
        }
        e.Handled = true;
    }

    void Nudge(double dx, double dy)
    {
        if (_selected == null || IsReadOnly) return;
        _selected.X += dx;
        _selected.Y += dy;
        MarkModified();
    }

    // ---------------------------------------------------------------- in-place text editing

    void BeginEdit(Shape shape)
    {
        if (IsReadOnly || shape.Kind is ShapeKind.Line or ShapeKind.Picture) return;
        CommitEdit();

        var r = SlideRenderer.GetShapeRect(shape, _dest, _scale);
        var firstRun = shape.Text?.Paragraphs.FirstOrDefault()?.Runs.FirstOrDefault();

        _editing = shape;
        _editingOriginalText = shape.Text?.PlainText ?? "";

        _editor.Text = _editingOriginalText;
        _editor.Margin = new Thickness(r.X, r.Y, 0, 0);
        _editor.Width = Math.Max(40, r.Width);
        _editor.Height = Math.Max(24, r.Height);
        _editor.FontSize = Math.Max(8, (firstRun?.FontSizePt ?? 18) * 12700 * _scale);
        if (firstRun?.FontFamily is { } family) _editor.FontFamily = new FontFamily(family);
        _editor.FontWeight = firstRun?.Bold == true ? Microsoft.UI.Text.FontWeights.Bold : Microsoft.UI.Text.FontWeights.Normal;
        _editor.Foreground = new SolidColorBrush(ToColor(firstRun?.Color ?? new Rgba(0, 0, 0)));
        // Opaque background so the slide's own rendering of the text does not show through.
        _editor.Background = new SolidColorBrush(ToColor(shape.Fill is { A: 255 } f ? f : new Rgba(255, 255, 255)));
        _editor.Visibility = Visibility.Visible;

        _canvas.Invalidate();
        _editor.Focus(FocusState.Programmatic);
        _editor.SelectAll();
    }

    void OnEditorKeyDown(object sender, KeyRoutedEventArgs e)
    {
        if (e.Key == VirtualKey.Escape)
        {
            CancelEdit();
            Focus(FocusState.Programmatic);
            e.Handled = true;
        }
        else if (e.Key == VirtualKey.Enter &&
                 InputKeyboardSource.GetKeyStateForCurrentThread(VirtualKey.Control).HasFlag(CoreVirtualKeyStates.Down))
        {
            CommitEdit();
            Focus(FocusState.Programmatic);
            e.Handled = true;
        }
    }

    static Color ToColor(Rgba c) => Color.FromArgb(c.A, c.R, c.G, c.B);
}
