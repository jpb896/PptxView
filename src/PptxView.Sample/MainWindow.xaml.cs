using Microsoft.UI.Xaml;
using Windows.Storage.Pickers;

namespace PptxView.Sample;

public sealed partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        Viewer.CurrentSlideChanged += (_, _) => UpdatePage();
        UpdatePage();
    }

    async void OnOpen(object sender, RoutedEventArgs e)
    {
        var picker = new FileOpenPicker();
        WinRT.Interop.InitializeWithWindow.Initialize(picker, WinRT.Interop.WindowNative.GetWindowHandle(this));
        picker.FileTypeFilter.Add(".pptx");

        var file = await picker.PickSingleFileAsync();
        if (file == null) return;

        using var stream = (await file.OpenReadAsync()).AsStreamForRead();
        await Viewer.LoadAsync(stream);
    }

    async void OnSave(object sender, RoutedEventArgs e)
    {
        if (Viewer.Presentation == null) return;

        var picker = new FileSavePicker { SuggestedFileName = "edited" };
        WinRT.Interop.InitializeWithWindow.Initialize(picker, WinRT.Interop.WindowNative.GetWindowHandle(this));
        picker.FileTypeChoices.Add("PowerPoint presentation", new List<string> { ".pptx" });

        var file = await picker.PickSaveFileAsync();
        if (file == null) return;

        using var stream = await file.OpenStreamForWriteAsync();
        stream.SetLength(0);
        await Viewer.SaveAsync(stream);
    }

    void OnDelete(object sender, RoutedEventArgs e) => Viewer.DeleteSelected();

    async void OnPrev(object sender, RoutedEventArgs e) => await Viewer.GoToSlideAsync(Viewer.CurrentSlideIndex - 1);

    async void OnNext(object sender, RoutedEventArgs e) => await Viewer.GoToSlideAsync(Viewer.CurrentSlideIndex + 1);

    void OnReadOnlyChanged(object sender, RoutedEventArgs e) => Viewer.IsReadOnly = ReadOnlyCheck.IsChecked == true;

    void UpdatePage() =>
        PageText.Text = Viewer.SlideCount == 0 ? "No file" : $"{Viewer.CurrentSlideIndex + 1} / {Viewer.SlideCount}";
}
