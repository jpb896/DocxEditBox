using DocxEditBox.Core.Api;
using DocxEditBox.Core.Model;
using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Controls;
using Windows.Storage.Pickers;
using WinRT.Interop;

namespace DocxEditBox.Sample;

public sealed partial class MainWindow : Window
{
    private string? _path;
    private bool _dirty;
    private bool _loading;

    public MainWindow()
    {
        InitializeComponent();
        Title = "DocxEditBox sample";

        _loading = true;
        Editor.Document.SetText(
            "Welcome to the DocxEditBox sample.\r" +
            "Open a .docx file, or just start typing here.\r" +
            "Select text and use the toolbar or Ctrl+B / Ctrl+I / Ctrl+U. Ctrl+Z / Ctrl+Y undo and redo.");
        _loading = false;

        Editor.TextChanged += (_, _) => { if (!_loading) { _dirty = true; UpdateTitle(); } UpdateStatus(); };
        Editor.SelectionChanged += (_, _) => UpdateStatus();
        UpdateStatus();
        Editor.Focus(FocusState.Programmatic);
    }

    // ---- file commands ---------------------------------------------------------------------

    private async void OnOpen(object sender, RoutedEventArgs e)
    {
        var picker = new FileOpenPicker();
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        picker.FileTypeFilter.Add(".docx");
        picker.FileTypeFilter.Add(".doc");
        var file = await picker.PickSingleFileAsync();
        if (file == null) return;

        try
        {
            using (var probe = File.OpenRead(file.Path))
            {
                if (!file.Path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) || DocxDocument.IsLegacyDoc(probe))
                {
                    await ShowMessage("Legacy .doc is not supported",
                        "Convert the file to .docx first (for example with Word or LibreOffice), then open the .docx.");
                    return;
                }
            }

            _loading = true;
            Editor.Document.LoadFromFile(file.Path);
            _loading = false;
            _path = file.Path;
            _dirty = false;
            UpdateTitle();
            UpdateStatus();
            Editor.Focus(FocusState.Programmatic);
        }
        catch (Exception ex)
        {
            _loading = false;
            await ShowMessage("Could not open file", ex.Message);
        }
    }

    private async void OnSave(object sender, RoutedEventArgs e)
    {
        if (_path == null) { await SaveAsAsync(); return; }
        await SaveToAsync(_path);
    }

    private async void OnSaveAs(object sender, RoutedEventArgs e) => await SaveAsAsync();

    private async Task SaveAsAsync()
    {
        var picker = new FileSavePicker { SuggestedFileName = "Document" };
        InitializeWithWindow.Initialize(picker, WindowNative.GetWindowHandle(this));
        picker.FileTypeChoices.Add("Word document", new List<string> { ".docx" });
        var file = await picker.PickSaveFileAsync();
        if (file != null) await SaveToAsync(file.Path);
    }

    private async Task SaveToAsync(string path)
    {
        try
        {
            Editor.Document.SaveToFile(path);
            _path = path;
            _dirty = false;
            UpdateTitle();
        }
        catch (Exception ex)
        {
            await ShowMessage("Could not save file", ex.Message);
        }
    }

    // ---- editing commands ------------------------------------------------------------------

    private void OnUndo(object sender, RoutedEventArgs e) { Editor.Document.Undo(); Editor.Focus(FocusState.Programmatic); }
    private void OnRedo(object sender, RoutedEventArgs e) { Editor.Document.Redo(); Editor.Focus(FocusState.Programmatic); }

    private void OnBold(object sender, RoutedEventArgs e) { Editor.Document.Selection.ToggleBold(); Editor.Focus(FocusState.Programmatic); }
    private void OnItalic(object sender, RoutedEventArgs e) { Editor.Document.Selection.ToggleItalic(); Editor.Focus(FocusState.Programmatic); }
    private void OnUnderline(object sender, RoutedEventArgs e) { Editor.Document.Selection.ToggleUnderline(); Editor.Focus(FocusState.Programmatic); }

    private void OnAlignLeft(object sender, RoutedEventArgs e) => Align(ParagraphAlignment.Left);
    private void OnAlignCenter(object sender, RoutedEventArgs e) => Align(ParagraphAlignment.Center);
    private void OnAlignRight(object sender, RoutedEventArgs e) => Align(ParagraphAlignment.Right);

    private void Align(ParagraphAlignment alignment)
    {
        Editor.Document.Selection.ApplyParagraphFormat(new ParagraphFormat { Alignment = alignment });
        Editor.Focus(FocusState.Programmatic);
    }

    private void OnReadOnlyChanged(object sender, RoutedEventArgs e)
    {
        Editor.IsReadOnly = ReadOnlyToggle.IsChecked == true;
        UpdateStatus();
    }

    // ---- UI state --------------------------------------------------------------------------

    private void UpdateTitle() =>
        Title = $"{(_path == null ? "Untitled" : Path.GetFileName(_path))}{(_dirty ? " *" : "")} - DocxEditBox sample";

    private void UpdateStatus()
    {
        var sel = Editor.Document.Selection;
        var f = sel.CharacterFormat;
        string Flag(bool? v, string name) => v == true ? name : v == null ? name + "?" : "";
        var flags = string.Join(" ", new[] { Flag(f.Bold, "Bold"), Flag(f.Italic, "Italic"), Flag(f.Underline, "Underline") }
            .Where(s => s.Length > 0));

        StatusText.Text =
            $"Position {sel.StartPosition}" + (sel.IsCaret ? "" : $"-{sel.EndPosition}") +
            $"  |  {Editor.Document.Length} chars" +
            (f.FontName != null ? $"  |  {f.FontName}" : "") +
            (f.FontSizePt != null ? $" {f.FontSizePt:0.#}pt" : "") +
            (flags.Length > 0 ? $"  |  {flags}" : "") +
            (Editor.IsReadOnly ? "  |  read-only" : "");
    }

    private async Task ShowMessage(string title, string message)
    {
        var dialog = new ContentDialog
        {
            Title = title,
            Content = message,
            CloseButtonText = "OK",
            XamlRoot = Root.XamlRoot,
        };
        await dialog.ShowAsync();
    }
}
