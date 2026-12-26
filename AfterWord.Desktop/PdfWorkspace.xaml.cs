using System.ComponentModel;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Input;
using Microsoft.Web.WebView2.Core;
using Microsoft.Win32;
using PdfSharp.Pdf.IO;

namespace AfterWord;

internal sealed record PdfProject(string Title, byte[] OriginalPdf, string Notes)
{
    [System.Text.Json.Serialization.JsonIgnore]
    public int PageCount { get; private set; }

    public static PdfProject Import(string path) =>
        new PdfProject(Path.GetFileNameWithoutExtension(path), File.ReadAllBytes(path), "").Validate();

    public static PdfProject Read(string json) =>
        (JsonSerializer.Deserialize<PdfProject>(json) ?? throw new InvalidDataException("Invalid PDF project.")).Validate();

    private PdfProject Validate()
    {
        if (OriginalPdf is not { Length: > 0 }) throw new InvalidDataException("The embedded PDF is missing.");
        using var stream = new MemoryStream(OriginalPdf, false);
        using var document = PdfReader.Open(stream, PdfDocumentOpenMode.Import);
        PageCount = document.PageCount;
        if (PageCount == 0) throw new InvalidDataException("This PDF contains no pages.");
        return this;
    }

    public void Save(string path) => Write(path, JsonSerializer.SerializeToUtf8Bytes(this));
    public void Export(string path) => Write(path, OriginalPdf);

    private static void Write(string path, byte[] bytes)
    {
        var temp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            File.WriteAllBytes(temp, bytes);
            File.Move(temp, path, true);
        }
        finally { if (File.Exists(temp)) File.Delete(temp); }
    }
}

public partial class MainWindow
{
    private void ImportPdf_Click(object sender, RoutedEventArgs e)
    {
        var picker = new OpenFileDialog { Title = "Import PDF", Filter = "PDF document (*.pdf)|*.pdf",
            InitialDirectory = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments) };
        if (picker.ShowDialog(this) != true) return;
        try { ShowPdf(PdfProject.Import(picker.FileName), null); }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "PDF import failed", MessageBoxButton.OK, MessageBoxImage.Error); }
    }

    private void ShowPdf(PdfProject project, string? path)
    {
        var window = new PdfWorkspace(project, path);
        window.Show();
    }
}

public partial class PdfWorkspace : Window
{
    private PdfProject _project;
    private string? _path;
    private bool _closed;
    private readonly string _preview = Path.Combine(Path.GetTempPath(), $"AfterWord-{Guid.NewGuid():N}.pdf");

    internal PdfWorkspace(PdfProject project, string? path)
    {
        _project = project;
        _path = path;
        InitializeComponent();
        Heading.Text = project.Title;
        Title = $"{project.Title} — AfterWord";
        Notes.Text = project.Notes;
        UpdateStatus();
        Viewer.KeyDown += Shortcut;
        Loaded += LoadViewer;
    }

    private async void LoadViewer(object sender, RoutedEventArgs e)
    {
        Loaded -= LoadViewer;
        try
        {
            var profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "AfterWord", "PdfViewer");
            var environment = await CoreWebView2Environment.CreateAsync(userDataFolder: profile);
            if (_closed) return;
            await Viewer.EnsureCoreWebView2Async(environment);
            if (_closed) return;
            RefreshPreview();

            var core = Viewer.CoreWebView2;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsWebMessageEnabled = false;
            core.NewWindowRequested += (_, args) => args.Handled = true;
            core.NavigationStarting += (_, args) =>
            {
                if (!Uri.TryCreate(args.Uri, UriKind.Absolute, out var dest) || !dest.IsFile || dest.LocalPath != _preview)
                    args.Cancel = true;
            };
            core.NavigationCompleted += (_, args) =>
            {
                if (!args.IsSuccess && args.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                    ShowError(args.WebErrorStatus.ToString());
            };
            core.Navigate(new Uri(_preview).AbsoluteUri);
        }
        catch (Exception ex) { if (!_closed) ShowError(ex.Message); }
    }

    private void ShowError(string detail)
    {
        Viewer.Visibility = Visibility.Collapsed;
        Message.Text = $"Unable to display the PDF. Check the Microsoft Edge WebView2 Runtime.\n{detail}";
    }

    private void UpdateStatus()
    {
        var state = Dirty ? "Unsaved changes" : _path == null ? "Imported" : "Saved";
        Status.Text = $"{_project.PageCount} pages   ·   Original layout   ·   {state}";
    }

    private void NotesChanged(object sender, RoutedEventArgs e) => UpdateStatus();

    private bool Save()
    {
        if (!CommitLine()) return false;
        var path = _path;
        if (path == null)
        {
            var dialog = new SaveFileDialog { Filter = "AfterWord PDF project (*.afterword)|*.afterword", DefaultExt = ".afterword", FileName = _project.Title };
            if (dialog.ShowDialog(this) != true) return false;
            path = dialog.FileName;
        }
        try
        {
            if (!Path.GetExtension(path).Equals(".afterword", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Choose an .afterword filename.");
            var updated = _project with { Notes = Notes.Text };
            updated.Save(path);
            _project = updated;
            _edited = false;
            _path = path;
            UpdateStatus();
            return true;
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Save failed"); return false; }
    }

    private void Save_Click(object sender, RoutedEventArgs e) => Save();
    private void Export_Click(object sender, RoutedEventArgs e)
    {
        if (!CommitLine()) return;
        var dialog = new SaveFileDialog { Filter = "PDF document (*.pdf)|*.pdf", DefaultExt = ".pdf", FileName = _project.Title + " - copy" };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            if (!Path.GetExtension(dialog.FileName).Equals(".pdf", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("Choose a .pdf filename.");
            _project.Export(dialog.FileName);
            Status.Text = $"PDF exported   ·   {_project.PageCount} pages";
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Export failed"); }
    }

    private void ToggleNotes(object sender, RoutedEventArgs e)
    {
        NotesPanel.Visibility = NotesPanel.IsVisible ? Visibility.Collapsed : Visibility.Visible;
        if (NotesPanel.IsVisible) Notes.Focus();
    }

    private static bool IsShortcut(Key key, ModifierKeys mods) =>
        (mods == ModifierKeys.Control && key is Key.S or Key.K or Key.W) ||
        (mods == (ModifierKeys.Control | ModifierKeys.Shift) && key == Key.E);

    private void Shortcut(object sender, KeyEventArgs e)
    {
        if (e.Handled || !IsShortcut(e.Key, Keyboard.Modifiers)) return;
        e.Handled = true;
        if (!e.IsRepeat) RunShortcut(e.Key);
    }

    private void RunShortcut(Key key)
    {
        if (_closed) return;
        if (key == Key.S) Save();
        if (key == Key.W) Close();
        if (key == Key.K) ToggleNotes(this, new RoutedEventArgs());
        if (key == Key.E) Export_Click(this, new RoutedEventArgs());
    }

    private void Close_Click(object sender, RoutedEventArgs e) => Close();
    private void ConfirmClose(object? sender, CancelEventArgs e)
    {
        if (!Dirty) return;
        var choice = MessageBox.Show(this, "Save your PDF edits and notes before closing?", "AfterWord", MessageBoxButton.YesNoCancel);
        e.Cancel = choice == MessageBoxResult.Cancel || (choice == MessageBoxResult.Yes && !Save());
    }

    protected override void OnClosed(EventArgs e)
    {
        _closed = true;
        Viewer.Dispose();
        try
        {
        if (Directory.Exists(_folder))
        {
            foreach (var name in new[] { "source.pdf", "edited.pdf", "page.json", "input.txt", "error.txt", "page.png" })
                File.Delete(Path.Combine(_folder, name));
            Directory.Delete(_folder);
        }
        File.Delete(_preview);
        }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
        base.OnClosed(e);
    }
}
