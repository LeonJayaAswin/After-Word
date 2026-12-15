using System.Collections.ObjectModel;
using System.IO;
using System.Media;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using Line = System.Windows.Shapes.Line;
using Microsoft.Win32;
using System.Windows.Interop;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using UglyToad.PdfPig;

namespace Nighttype;

public partial class MainWindow : Window
{
    private static readonly JsonSerializerOptions JsonOptions = new() { WriteIndented = true };
    private string _root;
    private string _sessionPath;
    private string _revisionPath;
    private readonly DispatcherTimer _saveTimer = new() { Interval = TimeSpan.FromMilliseconds(700) };
    private readonly DispatcherTimer _clock = new() { Interval = TimeSpan.FromSeconds(1) };
    private readonly DispatcherTimer _writingClock = new() { Interval = TimeSpan.FromSeconds(1) };
    private readonly ObservableCollection<Chapter> _chapterItems = [];
    private readonly List<RichTextBox> _pageEditors = [];
    private readonly Dictionary<RichTextBox, Canvas> _alignmentGuides = [];
    private readonly Dictionary<RichTextBox, Canvas> _floatingTextLayers = [];
    private Manuscript _book = new();
    private string? _filePath;
    private bool _loading = true;
    private bool _focus;
    private bool _moveTextMode;
    private Paragraph? _movingParagraph;
    private Figure? _movingFigure;
    private RichTextBox? _movingEditor;
    private Point _moveStartPoint;
    private Rect _moveStartBounds;
    private TextAlignment _moveStartAlignment;
    private Brush? _moveStartBackground;
    private double _moveStartFigureX;
    private double _moveStartFigureY;
    private double _moveFigureWidth;
    private double _moveFigureHeight;
    private bool _moveChanged;
    private bool _timerRunning;
    private int _sessionSeconds;
    private int _writingSeconds;
    private DateTime _lastRevision = DateTime.MinValue;
    private int _todayWords;
    private int _activePage;
    private string _lastSaveError = "";
    private RichTextBox Editor => _pageEditors.Count == 0 ? throw new InvalidOperationException("No chapter page is loaded.") : _pageEditors[Math.Clamp(_activePage, 0, _pageEditors.Count - 1)];
    private string EditorText => ReadEditorText(Editor);
    private string ChapterText => string.Concat(CurrentChapter.Pages ?? []);
    private static string ReadEditorText(RichTextBox editor) => DocumentFormatService.ReadDocumentText(editor.Document);

    public MainWindow()
    {
        InitializeComponent();
        ModeBox.ItemsSource = new[] { "Novel", "Short story", "Screenplay" };
        _root = ChooseDataRoot(Environment.GetCommandLineArgs());
        _sessionPath = Path.Combine(_root, "recovery-session.json");
        _revisionPath = Path.Combine(_root, "revisions");
        Directory.CreateDirectory(_revisionPath);
        ChapterList.ItemsSource = _chapterItems;
        _saveTimer.Tick += (_, _) => { _saveTimer.Stop(); SaveWorkspace(false); };
        _clock.Tick += (_, _) => { _sessionSeconds++; SessionTime.Text = $"{TimeSpan.FromSeconds(_sessionSeconds):hh\\:mm\\:ss}"; };
        _writingClock.Tick += (_, _) => { _writingSeconds++; TimerButton.Content = $"Pause · {TimeSpan.FromSeconds(_writingSeconds):mm\\:ss}"; };
        LoadSession();
        RenderBook();
        _clock.Start();
    }

    private static string ChooseDataRoot(string[] args)
    {
        var explicitIndex = Array.FindIndex(args, x => x.Equals("--data-dir", StringComparison.OrdinalIgnoreCase));
        var candidates = new List<string>();
        if (File.Exists(Path.Combine(AppContext.BaseDirectory, "portable.mode")))
            candidates.Add(Path.Combine(AppContext.BaseDirectory, "data"));
        if (explicitIndex >= 0 && explicitIndex + 1 < args.Length) candidates.Add(Path.GetFullPath(args[explicitIndex + 1]));
        candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Nighttype"));
        candidates.Add(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Nighttype", "Recovery"));
        candidates.Add(Path.Combine(Path.GetTempPath(), $"Nighttype-{Environment.UserName}"));
        foreach (var candidate in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            try
            {
                Directory.CreateDirectory(candidate);
                var probe = Path.Combine(candidate, $".write-check-{Guid.NewGuid():N}");
                File.WriteAllText(probe, "ok"); File.Delete(probe);
                return candidate;
            }
            catch { }
        }
        throw new UnauthorizedAccessException("Nighttype could not find a writable recovery folder. Choose a folder where you have write access.");
    }

    protected override void OnSourceInitialized(EventArgs e)
    {
        base.OnSourceInitialized(e);
        try
        {
            var handle = new WindowInteropHelper(this).Handle;
            var dark = 1;
            _ = DwmSetWindowAttribute(handle, 20, ref dark, sizeof(int));
            _ = DwmSetWindowAttribute(handle, 19, ref dark, sizeof(int));
        }
        catch { /* The app's own window chrome remains dark if the OS setting is unavailable. */ }
    }

    [DllImport("dwmapi.dll", EntryPoint = "DwmSetWindowAttribute")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attribute, ref int value, int valueSize);

    private Chapter CurrentChapter => _book.Chapters[Math.Clamp(_book.ActiveChapter, 0, _book.Chapters.Count - 1)];
    private static int CountWords(string text) => System.Text.RegularExpressions.Regex.Matches(text, @"[\p{L}\p{N}]+(?:['’-][\p{L}\p{N}]+)*").Count;

    private void LoadSession()
    {
        try
        {
            if (File.Exists(_sessionPath))
                _book = JsonSerializer.Deserialize<Manuscript>(File.ReadAllText(_sessionPath)) ?? new Manuscript();
        }
        catch { _book = new Manuscript(); }
        NormalizeBook();
        _todayWords = DateOnly.FromDateTime(_book.GoalDate) == DateOnly.FromDateTime(DateTime.Today) ? _book.TodayWords : 0;
        _book.GoalDate = DateTime.Today;
        _filePath = !string.IsNullOrWhiteSpace(_book.SourceFilePath) && File.Exists(_book.SourceFilePath) ? _book.SourceFilePath : null;
    }

    private void NormalizeBook()
    {
        _book.Chapters ??= [];
        if (_book.Chapters.Count == 0) _book.Chapters.Add(new Chapter());
        _book.ActiveChapter = Math.Clamp(_book.ActiveChapter, 0, _book.Chapters.Count - 1);
        foreach (var chapter in _book.Chapters)
        {
            chapter.Pages ??= [];
            chapter.PageBreakOffsets ??= [];
            chapter.PageMarkup ??= [];
            chapter.PageBreakOffsets = chapter.PageBreakOffsets.Where(x => x >= 0 && x <= (chapter.Text?.Length ?? 0)).Distinct().OrderBy(x => x).ToList();
            if (chapter.Pages.Count == 0 || !string.Concat(chapter.Pages).Equals(chapter.Text ?? "", StringComparison.Ordinal))
            {
                chapter.Pages = PaginateText(chapter.Text ?? "", PageCharacterCapacity(), chapter.PageBreakOffsets);
                chapter.PageMarkup.Clear();
            }
            if (chapter.PageMarkup.Count != chapter.Pages.Count) chapter.PageMarkup = Enumerable.Repeat("", chapter.Pages.Count).ToList();
            chapter.Text = string.Concat(chapter.Pages);
        }
    }

    private (double Width, double Height) PageDimensions => _book.PaperSize == "Letter" ? (816, 1056) : (794, 1123);

    private int PageCharacterCapacity()
    {
        var (width, height) = PageDimensions;
        var contentWidth = width - 2 * 88;
        var contentHeight = height - 2 * 72 - 76;
        var lineHeight = _book.LineSpacing switch { 1 => Math.Max(30, _book.EditorFontSize * 1.8), 2 => Math.Max(23, _book.EditorFontSize * 1.35), _ => Math.Max(27, _book.EditorFontSize * 1.6) };
        var charsPerLine = contentWidth / (_book.EditorFontSize * 0.62);
        return Math.Max(350, (int)(charsPerLine * contentHeight / lineHeight));
    }

    private static List<string> PaginateText(string text, int capacity, IEnumerable<int>? pageBreaks = null)
    {
        var breaks = (pageBreaks ?? []).Where(x => x >= 0 && x <= text.Length).Distinct().OrderBy(x => x).ToList();
        var pages = new List<string>();
        var start = 0;
        foreach (var boundary in breaks.Append(text.Length))
        {
            if (boundary < start) continue;
            var segment = text[start..boundary];
            pages.AddRange(PaginateAutomatic(segment, capacity));
            start = boundary;
        }
        return pages.Count == 0 ? [""] : pages;
    }

    private static List<string> PaginateAutomatic(string text, int capacity)
    {
        if (string.IsNullOrEmpty(text)) return [""];
        var pages = new List<string>(); var start = 0;
        while (start < text.Length)
        {
            var end = Math.Min(text.Length, start + capacity);
            if (end < text.Length)
            {
                var whitespace = text.LastIndexOfAny([' ', '\t', '\r', '\n'], end - 1, end - start);
                if (whitespace > start + capacity / 2) end = whitespace + 1;
            }
            if (end <= start) end = Math.Min(text.Length, start + capacity);
            pages.Add(text[start..end]); start = end;
        }
        return pages;
    }

    private void RenderBook()
    {
        _loading = true;
        NormalizeBook();
        BookTitle.Text = _book.Title;
        ModeBox.SelectedIndex = _book.Mode switch { "Short story" => 1, "Screenplay" => 2, _ => 0 };
        _chapterItems.Clear();
        foreach (var chapter in _book.Chapters) _chapterItems.Add(chapter);
        ChapterList.SelectedIndex = _book.ActiveChapter;
        ChapterTitle.Text = CurrentChapter.Title;
        ChapterEyebrow.Text = $"CHAPTER {(_book.ActiveChapter + 1):00}";
        BuildPageSheets();
        BookSummary.Text = $"{_book.Chapters.Sum(c => CountWords(c.Text)):N0} words · {_book.Chapters.Count} chapter{(_book.Chapters.Count == 1 ? "" : "s")}";
        UpdateStats();
        _loading = false;
        SaveStatus.Text = "Saved locally";
        SaveDot.Fill = new SolidColorBrush(Color.FromRgb(174, 181, 176));
    }

    private void BuildPageSheets(int focusOffset = -1)
    {
        EndParagraphMove(commit: true);
        PageStack.Children.Clear(); _pageEditors.Clear(); _alignmentGuides.Clear(); _floatingTextLayers.Clear(); _activePage = 0;
        var pages = CurrentChapter.Pages;
        var (pageWidth, pageHeight) = PageDimensions;
        var globalStart = _book.Chapters.Take(_book.ActiveChapter).Sum(c => c.Pages.Count);
        for (var i = 0; i < pages.Count; i++)
        {
            var page = new Border
            {
                Width = pageWidth, Height = pageHeight, MaxWidth = 1040,
                Background = GetPageBrush(),
                BorderBrush = GetPageBorderBrush(), BorderThickness = new Thickness(1),
                CornerRadius = new CornerRadius(3), Margin = new Thickness(0, 0, 0, 22),
                HorizontalAlignment = HorizontalAlignment.Center
            };
            var layout = new Grid { Margin = new Thickness(84, 62, 84, 58) };
            layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(24) });
            layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
            layout.RowDefinitions.Add(new RowDefinition { Height = new GridLength(24) });
            var header = CreatePageBand(RenderHeader(i, globalStart), 0);
            var footer = CreatePageBand(RenderFooter(i, globalStart), 2);
            layout.Children.Add(header); layout.Children.Add(footer);

            var editor = new RichTextBox
            {
                Tag = i, Background = Brushes.Transparent, Foreground = GetInkBrush(), BorderThickness = new Thickness(0),
                FontFamily = new FontFamily(string.IsNullOrWhiteSpace(_book.EditorFontFamily) ? "Cascadia Mono" : _book.EditorFontFamily),
                FontSize = Math.Clamp(_book.EditorFontSize, 12, 28), AcceptsTab = true, AcceptsReturn = true,
                VerticalScrollBarVisibility = ScrollBarVisibility.Hidden, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Padding = new Thickness(0), SelectionBrush = new SolidColorBrush(Color.FromRgb(160, 165, 170)),
                CaretBrush = GetInkBrush(), SelectionOpacity = .55, IsInactiveSelectionHighlightEnabled = true
            };
            SpellCheck.SetIsEnabled(editor, true);
            var paragraph = new Paragraph(new Run(pages[i])) { Margin = new Thickness(0) };
            paragraph.LineHeight = _book.LineSpacing switch { 1 => 34, 2 => 24, _ => double.NaN };
            editor.Document.Blocks.Add(paragraph);
            if (i < CurrentChapter.PageMarkup.Count && !string.IsNullOrWhiteSpace(CurrentChapter.PageMarkup[i]))
                RestorePageMarkup(editor, CurrentChapter.PageMarkup[i], pages[i]);
            editor.TextChanged += Editor_TextChanged;
            editor.PreviewKeyDown += Editor_PreviewKeyDown;
            editor.GotKeyboardFocus += (_, _) => { _activePage = (int)editor.Tag; };
            editor.PreviewMouseLeftButtonDown += MoveText_MouseDown;
            editor.PreviewMouseMove += MoveText_MouseMove;
            editor.PreviewMouseLeftButtonUp += MoveText_MouseUp;
            editor.LostMouseCapture += MoveText_LostMouseCapture;
            Grid.SetRow(editor, 1); layout.Children.Add(editor);
            var guideCanvas = new Canvas { IsHitTestVisible = false };
            Grid.SetRow(guideCanvas, 1); layout.Children.Add(guideCanvas);
            _alignmentGuides[editor] = guideCanvas;
            var floatingLayer = CreateFloatingTextLayer(editor);
            Grid.SetRow(floatingLayer, 1); layout.Children.Add(floatingLayer);
            _floatingTextLayers[editor] = floatingLayer;
            _pageEditors.Add(editor);
            page.Child = layout; PageStack.Children.Add(page);
        }
        if (_pageEditors.Count == 0)
        {
            CurrentChapter.Pages = [""];
            BuildPageSheets(focusOffset);
            return;
        }
        if (focusOffset >= 0) FocusAtOffset(focusOffset);
    }

    private Brush GetPageBrush() => _book.PageTheme switch
    {
        "White" => Brushes.White,
        "Aged paper" => new SolidColorBrush(Color.FromRgb(232, 217, 191)),
        _ => new SolidColorBrush(Color.FromRgb(26, 27, 29))
    };

    private Brush GetPageBorderBrush() => _book.PageTheme switch
    {
        "White" => new SolidColorBrush(Color.FromRgb(210, 212, 215)),
        "Aged paper" => new SolidColorBrush(Color.FromRgb(183, 161, 126)),
        _ => new SolidColorBrush(Color.FromRgb(53, 55, 58))
    };

    private Brush GetInkBrush() => _book.PageTheme switch
    {
        "White" => new SolidColorBrush(Color.FromRgb(34, 35, 36)),
        "Aged paper" => new SolidColorBrush(Color.FromRgb(55, 43, 29)),
        _ => _book.EditorTone switch { 1 => Brushes.WhiteSmoke, 2 => Brushes.DarkGray, _ => new SolidColorBrush(Color.FromRgb(209, 211, 213)) }
    };

    private Brush GetPageBandBrush() => _book.PageTheme == "Dark"
        ? new SolidColorBrush(Color.FromRgb(146, 150, 154))
        : new SolidColorBrush(Color.FromRgb(103, 88, 68));

    private static string SavePageMarkup(RichTextBox editor)
    {
        using var stream = new MemoryStream();
        new TextRange(editor.Document.ContentStart, editor.Document.ContentEnd).Save(stream, DataFormats.Xaml);
        return Encoding.UTF8.GetString(stream.ToArray());
    }

    private static void RestorePageMarkup(RichTextBox editor, string markup, string expectedText)
    {
        try
        {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(markup));
            new TextRange(editor.Document.ContentStart, editor.Document.ContentEnd).Load(stream, DataFormats.Xaml);
            if (ReadEditorText(editor).Equals(expectedText, StringComparison.Ordinal)) return;
        }
        catch { }
        editor.Document.Blocks.Clear();
        editor.Document.Blocks.Add(new Paragraph(new Run(expectedText)) { Margin = new Thickness(0) });
    }

    private Grid CreatePageBand(string pageText, int row)
    {
        var grid = new Grid(); grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        foreach (var _ in Enumerable.Range(0, 3)) grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        if (string.IsNullOrEmpty(pageText)) { Grid.SetRow(grid, row); return grid; }
        var parts = pageText.Split('\u001f');
        var numberInThisBand = parts.Length == 2;
        var placementTargetsBand = _book.PageNumberPlacement.StartsWith(row == 0 ? "Header" : "Footer", StringComparison.OrdinalIgnoreCase);
        var numberSlot = _book.PageNumberPlacement.EndsWith("left", StringComparison.OrdinalIgnoreCase) ? 0
            : _book.PageNumberPlacement.EndsWith("center", StringComparison.OrdinalIgnoreCase) ? 1 : 2;
        var textSlot = placementTargetsBand && numberSlot == 0 ? 2 : 0;
        if (!string.IsNullOrWhiteSpace(parts[0]))
        {
            var text = new TextBlock { Text = parts[0], FontSize = 9, Foreground = GetPageBandBrush(), VerticalAlignment = VerticalAlignment.Center, TextAlignment = textSlot == 2 ? TextAlignment.Right : TextAlignment.Left };
            Grid.SetColumn(text, textSlot); grid.Children.Add(text);
        }
        if (numberInThisBand && placementTargetsBand)
        {
            var number = new TextBlock { Text = parts[1], FontSize = 9, Foreground = GetPageBandBrush(), VerticalAlignment = VerticalAlignment.Center, TextAlignment = numberSlot switch { 1 => TextAlignment.Center, 2 => TextAlignment.Right, _ => TextAlignment.Left } };
            Grid.SetColumn(number, numberSlot); grid.Children.Add(number);
        }
        Grid.SetRow(grid, row); return grid;
    }

    private string RenderHeader(int pageIndex, int globalStart)
    {
        var number = globalStart + pageIndex + 1;
        return RenderBand(_book.HeaderText, _book.PageNumberPlacement.StartsWith("Header", StringComparison.Ordinal), number);
    }

    private string RenderFooter(int pageIndex, int globalStart)
    {
        var number = globalStart + pageIndex + 1;
        return RenderBand(_book.FooterText, _book.PageNumberPlacement.StartsWith("Footer", StringComparison.Ordinal), number);
    }

    private string RenderBand(string template, bool numberBelongsHere, int pageNumber)
    {
        var content = template.Replace("{chapter}", CurrentChapter.Title, StringComparison.OrdinalIgnoreCase)
            .Replace("{document}", _book.Title, StringComparison.OrdinalIgnoreCase)
            .Replace("{page}", pageNumber.ToString(), StringComparison.OrdinalIgnoreCase);
        return numberBelongsHere ? $"{content}\u001f{pageNumber}" : content;
    }


    private void UpdateStats()
    {
        var text = CurrentChapter.Text;
        var wordCount = CountWords(text);
        WordCount.Text = $"{wordCount:N0} words";
        CharCount.Text = $"{text.Count(char.IsLetterOrDigit):N0} characters";
        ReadTime.Text = $"{Math.Max(1, (int)Math.Ceiling(wordCount / 220d))} min read";
        PageCountText.Text = $"{CurrentChapter.Pages.Count} page{(CurrentChapter.Pages.Count == 1 ? "" : "s")} in chapter";
        GoalCount.Text = _todayWords.ToString("N0");
        GoalTarget.Text = _book.DailyGoal.ToString("N0");
        GoalProgress.Maximum = Math.Max(50, _book.DailyGoal);
        GoalProgress.Value = Math.Min(_todayWords, GoalProgress.Maximum);
        BookSummary.Text = $"{_book.Chapters.Sum(c => CountWords(c.Text)):N0} words · {_book.Chapters.Count} chapter{(_book.Chapters.Count == 1 ? "" : "s")}";
    }

    private void CaptureEditor()
    {
        if (_loading || _book.Chapters.Count == 0 || _pageEditors.Count == 0) return;
        CurrentChapter.Pages = _pageEditors.Select(ReadEditorText).ToList();
        if (CurrentChapter.Pages.Count == 0) CurrentChapter.Pages = [""];
        CurrentChapter.PageMarkup = _pageEditors.Select(SavePageMarkup).ToList();
        CurrentChapter.Text = string.Concat(CurrentChapter.Pages);
    }
    private void QueueSave()
    {
        if (_loading) return;
        SaveStatus.Text = "Saving…";
        SaveDot.Fill = new SolidColorBrush(Color.FromRgb(170, 173, 176));
        _saveTimer.Stop(); _saveTimer.Start();
    }

    private bool SaveWorkspace(bool revision, bool showFailure = false)
    {
        CaptureEditor();
        _book.Title = string.IsNullOrWhiteSpace(BookTitle.Text) ? "Untitled Manuscript" : BookTitle.Text.Trim();
        _book.UpdatedAt = DateTime.Now;
        _book.TodayWords = _todayWords;
        _book.GoalDate = DateTime.Today;
        _book.SourceFilePath = _filePath;
        var json = JsonSerializer.Serialize(_book, JsonOptions);
        var recoveryWritten = false;
        var recoveryError = "";
        foreach (var root in RecoveryRoots())
        {
            try
            {
                Directory.CreateDirectory(root);
                var probe = Path.Combine(root, $".write-check-{Guid.NewGuid():N}");
                File.WriteAllText(probe, "ok"); File.Delete(probe);
                _root = root; _sessionPath = Path.Combine(root, "recovery-session.json"); _revisionPath = Path.Combine(root, "revisions");
                WriteAtomic(_sessionPath, json);
                recoveryWritten = true; break;
            }
            catch (Exception ex) { recoveryError = ex.Message; }
        }
        if (!recoveryWritten)
        {
            SaveStatus.Text = "Recovery save failed"; SaveDot.Fill = Brushes.IndianRed;
            if (showFailure) MessageBox.Show(this, $"Nighttype couldn't write a recovery copy.\n\n{recoveryError}\n\nChoose a writable folder when saving this manuscript.", "Save error", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }

        if (_filePath is not null)
        {
            try
            {
                if (Directory.Exists(_filePath)) throw new UnauthorizedAccessException("The selected save path is a folder. Choose a filename ending in .nighttype.");
                WriteAtomic(_filePath, json);
            }
            catch (Exception ex)
            {
                var blockedPath = _filePath;
                _lastSaveError = ex.Message;
                SaveStatus.Text = "Recovery copy saved · named file blocked"; SaveDot.Fill = Brushes.DarkOrange;
                _filePath = null; _book.SourceFilePath = null;
                try { WriteAtomic(_sessionPath, JsonSerializer.Serialize(_book, JsonOptions)); } catch { }
                if (showFailure) MessageBox.Show(this, $"Your latest writing is safe in Nighttype recovery, but the named manuscript could not be updated.\n\n{blockedPath}\n{ex.Message}\n\nUse Save As to choose a writable location.", "Named file not updated", MessageBoxButton.OK, MessageBoxImage.Warning);
                return true;
            }
        }

        if (revision || DateTime.Now - _lastRevision >= TimeSpan.FromMinutes(10))
        {
            try { SaveRevision(); }
            catch (Exception ex) { _lastSaveError = ex.Message; _lastRevision = DateTime.Now; }
        }
        _lastSaveError = "";
        SaveStatus.Text = $"Saved locally · {DateTime.Now:HH:mm}"; SaveDot.Fill = new SolidColorBrush(Color.FromRgb(174, 181, 176));
        return true;
    }

    private IEnumerable<string> RecoveryRoots()
    {
        yield return _root;
        yield return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments), "Nighttype", "Recovery");
        yield return Path.Combine(Path.GetTempPath(), $"Nighttype-{Environment.UserName}");
    }

    private static void WriteAtomic(string path, string contents)
    {
        var directory = Path.GetDirectoryName(path) ?? throw new IOException("The destination folder is invalid.");
        Directory.CreateDirectory(directory);
        var temp = Path.Combine(directory, $".{Path.GetFileName(path)}.{Guid.NewGuid():N}.tmp");
        try
        {
            File.WriteAllText(temp, contents, new UTF8Encoding(false));
            if (File.Exists(path))
            {
                try { File.Replace(temp, path, null, true); }
                catch (IOException) { File.Move(temp, path, true); }
            }
            else File.Move(temp, path);
        }
        finally { try { if (File.Exists(temp)) File.Delete(temp); } catch { } }
    }

    private void SaveRevision()
    {
        var dir = Path.Combine(_revisionPath, SafeName(_book.Title));
        Directory.CreateDirectory(dir);
        var name = $"{DateTime.Now:yyyyMMdd-HHmmss-fff}.json";
        File.WriteAllText(Path.Combine(dir, name), JsonSerializer.Serialize(_book, JsonOptions), Encoding.UTF8);
        _lastRevision = DateTime.Now;
        var old = new DirectoryInfo(dir).GetFiles("*.json").OrderByDescending(f => f.Name).Skip(30).ToArray();
        foreach (var file in old) file.Delete();
    }

    private static string SafeName(string s)
    {
        foreach (var c in Path.GetInvalidFileNameChars()) s = s.Replace(c, '_');
        return string.IsNullOrWhiteSpace(s) ? "Manuscript" : s;
    }

    private void Editor_TextChanged(object sender, TextChangedEventArgs e)
    {
        if (_loading || sender is not RichTextBox editor || editor.Tag is not int pageIndex || pageIndex >= CurrentChapter.Pages.Count) return;
        var oldPage = CurrentChapter.Pages[pageIndex];
        var current = ReadEditorText(editor);
        var oldChapterText = CurrentChapter.Text;
        var startOffset = CurrentChapter.Pages.Take(pageIndex).Sum(p => p.Length);
        AdjustPageBreaks(startOffset, oldPage, current);
        CurrentChapter.Pages[pageIndex] = current;
        while (CurrentChapter.PageMarkup.Count < CurrentChapter.Pages.Count) CurrentChapter.PageMarkup.Add("");
        CurrentChapter.PageMarkup[pageIndex] = SavePageMarkup(editor);
        CurrentChapter.Text = string.Concat(CurrentChapter.Pages);
        RefreshFloatingTextLayer(editor);
        var count = CountWords(CurrentChapter.Text);
        var previousCount = CountWords(oldChapterText);
        if (count > previousCount) _todayWords += count - previousCount;
        var caretOffset = startOffset + GetCaretCharacterOffset(editor);
        if (current.Length > PageCharacterCapacity())
        {
            CurrentChapter.Pages = PaginateText(CurrentChapter.Text, PageCharacterCapacity(), CurrentChapter.PageBreakOffsets);
            CurrentChapter.PageMarkup = Enumerable.Repeat("", CurrentChapter.Pages.Count).ToList();
            CurrentChapter.Text = string.Concat(CurrentChapter.Pages);
            BuildPageSheets(caretOffset);
        }
        UpdateStats();
        QueueSave();
    }

    private void AdjustPageBreaks(int pageStart, string before, string after)
    {
        var prefix = 0;
        while (prefix < before.Length && prefix < after.Length && before[prefix] == after[prefix]) prefix++;
        var suffix = 0;
        while (suffix < before.Length - prefix && suffix < after.Length - prefix && before[before.Length - 1 - suffix] == after[after.Length - 1 - suffix]) suffix++;
        var changeStart = pageStart + prefix;
        var oldEnd = pageStart + before.Length - suffix;
        var newEnd = pageStart + after.Length - suffix;
        var delta = newEnd - oldEnd;
        for (var i = 0; i < CurrentChapter.PageBreakOffsets.Count; i++)
        {
            var point = CurrentChapter.PageBreakOffsets[i];
            if (point <= changeStart) continue;
            CurrentChapter.PageBreakOffsets[i] = point >= oldEnd ? point + delta : newEnd;
        }
        CurrentChapter.PageBreakOffsets = CurrentChapter.PageBreakOffsets.Where(x => x > 0 && x < pageStart + before.Length + delta).Distinct().OrderBy(x => x).ToList();
    }

    private static int GetCaretCharacterOffset(RichTextBox editor)
    {
        try { return new TextRange(editor.Document.ContentStart, editor.CaretPosition).Text.TrimEnd('\r', '\n').Length; }
        catch { return ReadEditorText(editor).Length; }
    }

    private void FocusAtOffset(int globalOffset)
    {
        var start = 0;
        for (var i = 0; i < _pageEditors.Count; i++)
        {
            var length = CurrentChapter.Pages[i].Length;
            if (globalOffset < start + length || i == _pageEditors.Count - 1)
            {
                _activePage = i;
                var localOffset = Math.Clamp(globalOffset - start, 0, length);
                var pointer = _pageEditors[i].Document.ContentStart.GetPositionAtOffset(localOffset, LogicalDirection.Forward)
                    ?? _pageEditors[i].Document.ContentEnd;
                _pageEditors[i].CaretPosition = pointer;
                _pageEditors[i].Focus();
                if (PageStack.Children[i] is FrameworkElement page) page.BringIntoView();
                return;
            }
            start += length;
        }
    }

    private void ChapterList_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_loading || ChapterList.SelectedIndex < 0 || ChapterList.SelectedIndex == _book.ActiveChapter) return;
        CaptureEditor(); _book.ActiveChapter = ChapterList.SelectedIndex; RenderBook();
    }

    private void ChapterMenu_Opening(object sender, ContextMenuEventArgs e)
    {
        if (e.OriginalSource is DependencyObject source && ItemsControl.ContainerFromElement(ChapterList, source) is ListBoxItem item)
            ChapterList.SelectedItem = item.DataContext;
    }

    private void RenameChapter_Click(object sender, RoutedEventArgs e)
    {
        var input = new TextBox { Text = CurrentChapter.Title, Width = 360, Margin = new Thickness(14) };
        var panel = new StackPanel(); panel.Children.Add(new TextBlock { Text = "Chapter title", Margin = new Thickness(14, 14, 14, 0) }); panel.Children.Add(input);
        var dialog = SmallDialog("Rename chapter", panel, "Save title");
        if (dialog.ShowDialog() == true && !string.IsNullOrWhiteSpace(input.Text))
        {
            CurrentChapter.Title = input.Text.Trim(); ChapterTitle.Text = CurrentChapter.Title;
            _chapterItems[_book.ActiveChapter] = CurrentChapter; BuildPageSheets(); QueueSave();
        }
    }

    private void DuplicateChapter_Click(object sender, RoutedEventArgs e)
    {
        CaptureEditor();
        var current = CurrentChapter;
        _book.Chapters.Insert(_book.ActiveChapter + 1, new Chapter { Title = current.Title + " copy", Text = current.Text, Pages = current.Pages.ToList(), PageBreakOffsets = current.PageBreakOffsets.ToList() });
        _book.ActiveChapter++;
        RenderBook(); QueueSave();
    }

    private void DeleteChapter_Click(object sender, RoutedEventArgs e)
    {
        if (_book.Chapters.Count < 2)
        {
            MessageBox.Show(this, "A manuscript needs at least one chapter.", "Chapter", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        var answer = MessageBox.Show(this, $"Delete ‘{CurrentChapter.Title}’ and its text?", "Delete chapter", MessageBoxButton.YesNo, MessageBoxImage.Warning);
        if (answer != MessageBoxResult.Yes) return;
        SaveWorkspace(true);
        _book.Chapters.RemoveAt(_book.ActiveChapter);
        _book.ActiveChapter = Math.Min(_book.ActiveChapter, _book.Chapters.Count - 1);
        RenderBook(); QueueSave();
    }

    private void ChapterTitle_Changed(object sender, TextChangedEventArgs e)
    {
        if (_loading || _book.Chapters.Count == 0) return;
        CurrentChapter.Title = ChapterTitle.Text;
        var selected = _book.ActiveChapter;
        _chapterItems[selected] = CurrentChapter;
        BuildPageSheets();
        QueueSave();
    }

    private void BookTitle_Changed(object sender, TextChangedEventArgs e)
    {
        if (_loading) return;
        _book.Title = BookTitle.Text;
        BuildPageSheets();
        QueueSave();
    }

    private void Mode_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_loading || ModeBox.SelectedItem is not string mode) return;
        _book.Mode = mode;
        QueueSave();
    }

    private void AddChapter_Click(object sender, RoutedEventArgs e)
    {
        CaptureEditor();
        var next = new Chapter { Title = $"Chapter {_book.Chapters.Count + 1}" };
        _book.Chapters.Add(next); _book.ActiveChapter = _book.Chapters.Count - 1; RenderBook();
        ChapterTitle.Focus(); ChapterTitle.SelectAll(); QueueSave();
    }

    private void New_Click(object sender, RoutedEventArgs e)
    {
        SaveWorkspace(true);
        _book = new Manuscript(); _filePath = null; RenderBook(); QueueSave();
    }

    private void Open_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Nighttype manuscript (*.nighttype;*.json)|*.nighttype;*.json|All files (*.*)|*.*", Title = "Open a Nighttype manuscript" };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            SaveWorkspace(true);
            _book = JsonSerializer.Deserialize<Manuscript>(File.ReadAllText(dialog.FileName)) ?? new Manuscript();
            _filePath = dialog.FileName; _book.SourceFilePath = _filePath; NormalizeBook(); RenderBook();
        }
        catch (Exception ex) { MessageBox.Show(this, $"This file could not be opened.\n\n{ex.Message}", "Open error", MessageBoxButton.OK, MessageBoxImage.Error); }
    }

    private void Save_Click(object sender, RoutedEventArgs e)
    {
        if (_filePath is null)
        {
            var dialog = new SaveFileDialog { Filter = "Nighttype manuscript (*.nighttype)|*.nighttype|Word document (*.docx)|*.docx|PDF document (*.pdf)|*.pdf", DefaultExt = ".nighttype", FileName = SafeName(BookTitle.Text) };
            if (dialog.ShowDialog(this) != true) return;
            var extension = Path.GetExtension(dialog.FileName).ToLowerInvariant();
            if (extension is ".pdf" or ".docx") { ExportDocument(dialog.FileName, extension); return; }
            _filePath = dialog.FileName;
        }
        if (!SaveWorkspace(true, true)) return;
    }

    private void Import_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Supported documents (*.docx;*.pdf;*.txt;*.md)|*.docx;*.pdf;*.txt;*.md|Word document (*.docx)|*.docx|PDF document (*.pdf)|*.pdf|Text documents (*.txt;*.md)|*.txt;*.md|All files (*.*)|*.*", Title = "Import into the current chapter" };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            SaveWorkspace(true);
            var extension = Path.GetExtension(dialog.FileName).ToLowerInvariant();
            if (extension == ".docx")
            {
                var imported = DocumentFormatService.ImportDocx(dialog.FileName);
                CurrentChapter.Pages = imported.Text;
                CurrentChapter.PageMarkup = imported.Markup;
                CurrentChapter.PageBreakOffsets = PageOffsets(CurrentChapter.Pages);
            }
            else if (extension == ".pdf")
            {
                using var pdf = UglyToad.PdfPig.PdfDocument.Open(dialog.FileName);
                CurrentChapter.Pages = pdf.GetPages().Select(page => page.Text).ToList();
                if (CurrentChapter.Pages.Count == 0) CurrentChapter.Pages = [""];
                CurrentChapter.PageMarkup = Enumerable.Repeat("", CurrentChapter.Pages.Count).ToList();
                CurrentChapter.PageBreakOffsets = PageOffsets(CurrentChapter.Pages);
            }
            else
            {
                var text = File.ReadAllText(dialog.FileName);
                CurrentChapter.Pages = PaginateText(text, PageCharacterCapacity());
                CurrentChapter.PageMarkup = Enumerable.Repeat("", CurrentChapter.Pages.Count).ToList();
                CurrentChapter.PageBreakOffsets.Clear();
            }
            CurrentChapter.Text = string.Concat(CurrentChapter.Pages);
            _loading = true; BuildPageSheets(); _loading = false; UpdateStats(); SaveWorkspace(true);
        }
        catch (Exception ex) { _loading = false; MessageBox.Show(this, ex.Message, "Import error", MessageBoxButton.OK, MessageBoxImage.Error); }
    }

    private void Export_Click(object sender, RoutedEventArgs e)
    {
        CaptureEditor();
        var dialog = new SaveFileDialog { Filter = "PDF document (*.pdf)|*.pdf|Word document (*.docx)|*.docx|Plain text (*.txt)|*.txt|HTML manuscript (*.html)|*.html|Nighttype backup (*.json)|*.json", FileName = SafeName(_book.Title) };
        if (dialog.ShowDialog(this) != true) return;
        try
        {
            var ext = Path.GetExtension(dialog.FileName).ToLowerInvariant();
            if (ext is ".pdf" or ".docx") { ExportDocument(dialog.FileName, ext); return; }
            if (ext == ".json") File.WriteAllText(dialog.FileName, JsonSerializer.Serialize(_book, JsonOptions), Encoding.UTF8);
            else if (ext == ".html")
            {
                var html = new StringBuilder($"<!doctype html><meta charset=\"utf-8\"><title>{System.Net.WebUtility.HtmlEncode(_book.Title)}</title><style>body{{max-width:720px;margin:60px auto;background:#222;color:#ddd;font:16px Consolas,monospace;line-height:1.8}}h1,h2{{font-weight:normal}}</style><h1>{System.Net.WebUtility.HtmlEncode(_book.Title)}</h1>");
                foreach (var chapter in _book.Chapters) html.Append($"<h2>{System.Net.WebUtility.HtmlEncode(chapter.Title)}</h2><p>{System.Net.WebUtility.HtmlEncode(chapter.Text).Replace("\r\n", "<br>").Replace("\n", "<br>")}</p>");
                File.WriteAllText(dialog.FileName, html.ToString(), Encoding.UTF8);
            }
            else File.WriteAllText(dialog.FileName, string.Join(Environment.NewLine + Environment.NewLine, _book.Chapters.Select((c, i) => $"CHAPTER {i + 1}\n{c.Title}\n\n{c.Text}")), Encoding.UTF8);
            SaveStatus.Text = "Export complete";
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Export error", MessageBoxButton.OK, MessageBoxImage.Error); }
    }

    private static List<int> PageOffsets(IReadOnlyList<string> pages)
    {
        var offsets = new List<int>(); var total = 0;
        for (var i = 0; i < pages.Count - 1; i++) { total += pages[i].Length; offsets.Add(total); }
        return offsets;
    }

    private void ExportDocument(string path, string extension)
    {
        try
        {
            CaptureEditor();
            var options = ChooseExportAppearance(extension == ".docx");
            if (options is null) return;
            if (extension == ".docx")
            {
                if (options.Value.FixedDocxLayout)
                    DocumentFormatService.ExportFixedLayoutDocx(path, _book, PageDimensions.Width, PageDimensions.Height,
                        (chapter, pageIndex, number, keepAppearance) => RenderExportPage(chapter, pageIndex, number, keepAppearance), options.Value.KeepAppearance);
                else DocumentFormatService.ExportDocx(path, _book, options.Value.KeepAppearance);
            }
            else ExportPdf(path, options.Value.KeepAppearance);
            SaveStatus.Text = $"{extension[1..].ToUpperInvariant()} exported";
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Export error", MessageBoxButton.OK, MessageBoxImage.Error); }
    }

    private (bool KeepAppearance, bool FixedDocxLayout)? ChooseExportAppearance(bool isDocx)
    {
        var keep = new RadioButton { Content = "Keep Nighttype page color, headers, and text styling", IsChecked = true, Margin = new Thickness(0, 5, 0, 8) };
        var white = new RadioButton { Content = "Clean white pages with dark text", Margin = new Thickness(0, 0, 0, 8) };
        var panel = new StackPanel { Margin = new Thickness(15) };
        panel.Children.Add(new TextBlock { Text = $"Choose how your {(isDocx ? "Word document" : "PDF")} should look." });
        panel.Children.Add(keep); panel.Children.Add(white);
        RadioButton? fixedLayout = null;
        RadioButton? editableText = null;
        if (isDocx)
        {
            panel.Children.Add(new TextBlock { Text = "Word layout", Margin = new Thickness(0, 8, 0, 3) });
            fixedLayout = new RadioButton { Content = "Match Nighttype exactly (fixed page images)", IsChecked = true, Margin = new Thickness(0, 3, 0, 5) };
            editableText = new RadioButton { Content = "Editable Word text (Word may reflow pages)", Margin = new Thickness(0, 0, 0, 5) };
            panel.Children.Add(fixedLayout);
            panel.Children.Add(editableText);
            panel.Children.Add(new TextBlock { Text = "Fixed pages preserve the page colors, headers, footers, and text positions. Choose editable text to revise the words in Word.", TextWrapping = TextWrapping.Wrap, Foreground = (Brush)FindResource("MutedBrush"), Margin = new Thickness(0, 2, 0, 2) });
        }
        var dialog = SmallDialog($"{(isDocx ? "Word" : "PDF")} appearance", panel, "Export");
        var result = dialog.ShowDialog();
        return result == true ? (keep.IsChecked == true, !isDocx || fixedLayout?.IsChecked == true) : null;
    }

    private void ExportPdf(string path, bool keepAppearance)
    {
        var pdf = new PdfSharp.Pdf.PdfDocument();
        var pageNumber = 1;
        foreach (var chapter in _book.Chapters)
        {
            var pages = chapter.Pages is { Count: > 0 } ? chapter.Pages : [chapter.Text ?? ""];
            for (var i = 0; i < pages.Count; i++, pageNumber++)
            {
                var (width, height) = PageDimensions;
                var page = pdf.AddPage();
                page.Width = XUnit.FromPoint(width * .75); page.Height = XUnit.FromPoint(height * .75);
                var png = RenderExportPage(chapter, i, pageNumber, keepAppearance);
                using var stream = new MemoryStream(png);
                using var image = XImage.FromStream(stream);
                using var graphics = XGraphics.FromPdfPage(page);
                graphics.DrawImage(image, 0, 0, page.Width.Point, page.Height.Point);
            }
        }
        pdf.Save(path);
    }

    private byte[] RenderExportPage(Chapter chapter, int pageIndex, int pageNumber, bool keepAppearance)
    {
        var (width, height) = PageDimensions;
        var theme = keepAppearance ? _book.PageTheme : "White";
        Brush background = theme switch { "White" => Brushes.White, "Aged paper" => new SolidColorBrush(Color.FromRgb(232, 217, 191)), _ => new SolidColorBrush(Color.FromRgb(26, 27, 29)) };
        Brush ink = theme switch { "White" => new SolidColorBrush(Color.FromRgb(34, 35, 36)), "Aged paper" => new SolidColorBrush(Color.FromRgb(55, 43, 29)), _ => GetInkBrush() };
        Brush subtle = theme == "Dark" ? new SolidColorBrush(Color.FromRgb(146, 150, 154)) : new SolidColorBrush(Color.FromRgb(103, 88, 68));
        var surface = new Border { Width = width, Height = height, Background = background, BorderBrush = theme == "Dark" ? GetPageBorderBrush() : Brushes.Transparent, BorderThickness = theme == "Dark" ? new Thickness(1) : new Thickness(0) };
        var grid = new Grid { Margin = new Thickness(84, 62, 84, 58) };
        grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(24) });
        grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        grid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(24) });
        var globalStart = _book.Chapters.TakeWhile(c => c.Id != chapter.Id).Sum(c => c.Pages.Count);
        var number = globalStart + pageIndex + 1;
        var headerText = ResolvePageTemplate(_book.HeaderText, chapter, number);
        var footerText = ResolvePageTemplate(_book.FooterText, chapter, number);
        grid.Children.Add(ExportPageBand(headerText, _book.PageNumberPlacement.StartsWith("Header", StringComparison.OrdinalIgnoreCase) ? number.ToString() : null, _book.PageNumberPlacement, 0, subtle));
        grid.Children.Add(ExportPageBand(footerText, _book.PageNumberPlacement.StartsWith("Footer", StringComparison.OrdinalIgnoreCase) ? number.ToString() : null, _book.PageNumberPlacement, 2, subtle));
        var pages = chapter.Pages is { Count: > 0 } ? chapter.Pages : [chapter.Text ?? ""];
        var markup = pageIndex < chapter.PageMarkup.Count ? chapter.PageMarkup[pageIndex] : "";
        var richBox = new RichTextBox
        {
            IsReadOnly = true, IsDocumentEnabled = false, Background = Brushes.Transparent, Foreground = ink,
            BorderThickness = new Thickness(0), Padding = new Thickness(0), FontSize = Math.Clamp(_book.EditorFontSize, 12, 28),
            FontFamily = new FontFamily(string.IsNullOrWhiteSpace(_book.EditorFontFamily) ? "Cascadia Mono" : _book.EditorFontFamily)
        };
        richBox.Document = DocumentFormatService.RestoreDocument(markup, pages[pageIndex]);
        foreach (var paragraph in richBox.Document.Blocks.OfType<Paragraph>())
            if (double.IsNaN(paragraph.LineHeight)) paragraph.LineHeight = _book.LineSpacing switch { 1 => 34, 2 => 24, _ => double.NaN };
        Grid.SetRow(richBox, 1); grid.Children.Add(richBox);
        var exportFloatingLayer = CreateFloatingTextLayer(richBox);
        Grid.SetRow(exportFloatingLayer, 1); grid.Children.Add(exportFloatingLayer);
        surface.Child = grid;
        surface.Measure(new Size(width, height)); surface.Arrange(new Rect(0, 0, width, height)); surface.UpdateLayout();
        var pixelWidth = (int)Math.Ceiling(width * 300 / 96); var pixelHeight = (int)Math.Ceiling(height * 300 / 96);
        var bitmap = new RenderTargetBitmap(pixelWidth, pixelHeight, 300, 300, PixelFormats.Pbgra32);
        bitmap.Render(surface);
        var encoder = new PngBitmapEncoder(); encoder.Frames.Add(BitmapFrame.Create(bitmap));
        using var output = new MemoryStream(); encoder.Save(output); return output.ToArray();
    }

    private Grid ExportPageBand(string template, string? pageNumber, string placement, int row, Brush foreground)
    {
        var grid = new Grid();
        for (var i = 0; i < 3; i++) grid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        if (!string.IsNullOrWhiteSpace(template))
        {
            var isNumberBand = placement.StartsWith(row == 0 ? "Header" : "Footer", StringComparison.OrdinalIgnoreCase);
            var numberSlot = placement.EndsWith("left", StringComparison.OrdinalIgnoreCase) ? 0 : placement.EndsWith("center", StringComparison.OrdinalIgnoreCase) ? 1 : 2;
            var textSlot = isNumberBand && numberSlot == 0 ? 2 : 0;
            var text = new TextBlock { Text = template, FontSize = 9, Foreground = foreground, TextAlignment = textSlot == 2 ? TextAlignment.Right : TextAlignment.Left };
            Grid.SetColumn(text, textSlot); grid.Children.Add(text);
        }
        if (!string.IsNullOrWhiteSpace(pageNumber))
        {
            var slot = placement.EndsWith("left", StringComparison.OrdinalIgnoreCase) ? 0 : placement.EndsWith("center", StringComparison.OrdinalIgnoreCase) ? 1 : 2;
            var number = new TextBlock { Text = pageNumber, FontSize = 9, Foreground = foreground, TextAlignment = slot switch { 1 => TextAlignment.Center, 2 => TextAlignment.Right, _ => TextAlignment.Left } };
            Grid.SetColumn(number, slot); grid.Children.Add(number);
        }
        Grid.SetRow(grid, row); return grid;
    }

    private string ResolvePageTemplate(string template, Chapter chapter, int pageNumber) => template
        .Replace("{chapter}", chapter.Title, StringComparison.OrdinalIgnoreCase)
        .Replace("{document}", _book.Title, StringComparison.OrdinalIgnoreCase)
        .Replace("{page}", pageNumber.ToString(), StringComparison.OrdinalIgnoreCase);

    private void Print_Click(object sender, RoutedEventArgs e)
    {
        CaptureEditor();
        var dlg = new System.Windows.Controls.PrintDialog();
        if (dlg.ShowDialog() != true) return;
        var doc = new FlowDocument { PagePadding = new Thickness(72), FontFamily = new FontFamily("Consolas"), FontSize = 12, PageWidth = dlg.PrintableAreaWidth, PageHeight = dlg.PrintableAreaHeight };
        doc.Blocks.Add(new Paragraph(new Run(_book.Title)) { FontSize = 18, TextAlignment = TextAlignment.Center, Margin = new Thickness(0, 0, 0, 36) });
        foreach (var chapter in _book.Chapters)
        {
            doc.Blocks.Add(new Paragraph(new Run(chapter.Title)) { FontSize = 14, TextAlignment = TextAlignment.Center, Margin = new Thickness(0, 0, 0, 28) });
            doc.Blocks.Add(new Paragraph(new Run(chapter.Text)) { LineHeight = 21 });
        }
        var basePaginator = ((IDocumentPaginatorSource)doc).DocumentPaginator;
        basePaginator.ComputePageCount();
        var paginator = new RunningHeaderPaginator(basePaginator, _book.Title, CurrentChapter.Title, _book.HeaderText, _book.FooterText, _book.PageNumberPlacement);
        dlg.PrintDocument(paginator, _book.Title);
    }

    private void Goal_Click(object sender, RoutedEventArgs e)
    {
        var input = new TextBox { Text = _book.DailyGoal.ToString(), Width = 100, Margin = new Thickness(0, 8, 0, 5) };
        var panel = new StackPanel { Margin = new Thickness(15) }; panel.Children.Add(new TextBlock { Text = "Daily word target" }); panel.Children.Add(input);
        var dlg = SmallDialog("Writing goal", panel, "Save");
        if (dlg.ShowDialog() == true && int.TryParse(input.Text, out var goal)) { _book.DailyGoal = Math.Clamp(goal, 50, 50000); UpdateStats(); QueueSave(); }
    }

    private void Notes_Click(object sender, RoutedEventArgs e)
    {
        var input = new TextBox { Text = _book.Notes, AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, VerticalScrollBarVisibility = ScrollBarVisibility.Auto, MinHeight = 250, Width = 470 };
        var panel = new StackPanel { Margin = new Thickness(15) }; panel.Children.Add(new TextBlock { Text = "Outline, character notes, plot threads" }); panel.Children.Add(input);
        var dlg = SmallDialog("Story notes", panel, "Save notes");
        if (dlg.ShowDialog() == true) { _book.Notes = input.Text; QueueSave(); }
    }

    private Window SmallDialog(string title, UIElement content, string action)
    {
        var w = new Window { Title = title, Owner = this, Width = 540, SizeToContent = SizeToContent.Height, WindowStartupLocation = WindowStartupLocation.CenterOwner, ResizeMode = ResizeMode.NoResize, Background = new SolidColorBrush(Color.FromRgb(30, 31, 33)), Foreground = Brushes.Gainsboro, FontFamily = new FontFamily("Segoe UI Variable") };
        var root = new DockPanel(); DockPanel.SetDock(content, Dock.Top); root.Children.Add(content);
        var ok = new Button { Content = action, IsDefault = true, HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(12) }; ok.Click += (_, _) => { w.DialogResult = true; };
        DockPanel.SetDock(ok, Dock.Bottom); root.Children.Add(ok); w.Content = root; return w;
    }

    private void History_Click(object sender, RoutedEventArgs e)
    {
        var files = Directory.GetFiles(_revisionPath, "*.json", SearchOption.AllDirectories)
            .Select(path =>
            {
                try
                {
                    var snapshot = JsonSerializer.Deserialize<Manuscript>(File.ReadAllText(path));
                    return snapshot is null ? null : new RevisionEntry(snapshot.Title, File.GetCreationTime(path), path);
                }
                catch { return null; }
            })
            .Where(entry => entry is not null).Cast<RevisionEntry>()
            .OrderByDescending(entry => entry.Time).Take(60).ToArray();
        var list = new ListBox { MinWidth = 530, MinHeight = 300, Margin = new Thickness(12) };
        foreach (var entry in files)
        {
            var row = new StackPanel();
            row.Children.Add(new TextBlock { Text = entry.Title, FontSize = 12 });
            row.Children.Add(new TextBlock { Text = entry.Time.ToString("ddd, d MMM · HH:mm"), FontSize = 9, Foreground = (Brush)FindResource("MutedBrush"), Margin = new Thickness(0, 3, 0, 0) });
            list.Items.Add(new ListBoxItem { Content = row, Tag = entry });
        }
        var restore = new Button { Content = "Restore selected version", HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(12) };
        var w = new Window { Title = "Version history", Width = 600, Height = 470, Owner = this, WindowStartupLocation = WindowStartupLocation.CenterOwner, Background = (Brush)FindResource("WindowBg"), Foreground = (Brush)FindResource("TextBrush"), FontFamily = new FontFamily("Segoe UI Variable") };
        var root = new DockPanel(); DockPanel.SetDock(restore, Dock.Bottom); root.Children.Add(restore); root.Children.Add(list); w.Content = root;
        restore.IsEnabled = files.Length > 0;
        restore.Click += (_, _) => { if (list.SelectedItem is not ListBoxItem { Tag: RevisionEntry selected }) return; try { SaveWorkspace(true); _book = JsonSerializer.Deserialize<Manuscript>(File.ReadAllText(selected.Path)) ?? _book; _filePath = null; RenderBook(); SaveWorkspace(true); w.Close(); } catch (Exception ex) { MessageBox.Show(this, ex.Message, "Restore error"); } };
        w.ShowDialog();
    }

    private sealed record RevisionEntry(string Title, DateTime Time, string Path);

    private void Settings_Click(object sender, RoutedEventArgs e)
    {
        var font = new ComboBox { Width = 190, Margin = new Thickness(0, 4, 0, 10) };
        foreach (var name in new[] { "Cascadia Mono", "Consolas", "Segoe UI", "Georgia" }) font.Items.Add(name);
        font.SelectedItem = _book.EditorFontFamily;
        if (font.SelectedIndex < 0) font.SelectedIndex = 0;
        var size = new TextBox { Text = _book.EditorFontSize.ToString(), Width = 70, Margin = new Thickness(0, 4, 0, 10) };
        var ink = new ComboBox { Width = 150, Margin = new Thickness(0, 4, 0, 10) };
        ink.Items.Add("Light grey"); ink.Items.Add("Soft white"); ink.Items.Add("Dim grey"); ink.SelectedIndex = Math.Clamp(_book.EditorTone, 0, 2);
        var space = new ComboBox { Width = 150, Margin = new Thickness(0, 4, 0, 10) }; space.Items.Add("Comfortable"); space.Items.Add("Open"); space.Items.Add("Compact"); space.SelectedIndex = Math.Clamp(_book.LineSpacing, 0, 2);
        var panel = new StackPanel { Margin = new Thickness(15) };
        panel.Children.Add(new TextBlock { Text = "Typeface" }); panel.Children.Add(font);
        panel.Children.Add(new TextBlock { Text = "Type size (12–28)" }); panel.Children.Add(size);
        panel.Children.Add(new TextBlock { Text = "Writing text color" }); panel.Children.Add(ink);
        panel.Children.Add(new TextBlock { Text = "Line spacing" }); panel.Children.Add(space);
        panel.Children.Add(new TextBlock { Text = "The writing surface and interface stay in black and grey." , Foreground = (Brush)FindResource("MutedBrush"), Margin = new Thickness(0, 8, 0, 0) });
        var dlg = SmallDialog("Writing settings", panel, "Apply");
        if (dlg.ShowDialog() == true)
        {
            if (double.TryParse(size.Text, out var px)) _book.EditorFontSize = Math.Clamp(px, 12, 28);
            if (font.SelectedItem is string family) _book.EditorFontFamily = family;
            _book.EditorTone = ink.SelectedIndex;
            _book.LineSpacing = space.SelectedIndex;
            CurrentChapter.Pages = PaginateText(CurrentChapter.Text, PageCharacterCapacity(), CurrentChapter.PageBreakOffsets);
            BuildPageSheets(); UpdateStats();
            QueueSave();
        }
    }

    private void HeaderFooter_Click(object sender, RoutedEventArgs e)
    {
        var header = new TextBox { Text = _book.HeaderText, Margin = new Thickness(0, 4, 0, 10), Width = 450 };
        var footer = new TextBox { Text = _book.FooterText, Margin = new Thickness(0, 4, 0, 10), Width = 450 };
        var placement = new ComboBox { Width = 190, Margin = new Thickness(0, 4, 0, 10) };
        foreach (var option in new[] { "Header left", "Header center", "Header right", "Footer left", "Footer center", "Footer right" }) placement.Items.Add(option);
        placement.SelectedItem = _book.PageNumberPlacement;
        var size = new ComboBox { Width = 150, Margin = new Thickness(0, 4, 0, 10) }; size.Items.Add("A4"); size.Items.Add("Letter"); size.SelectedItem = _book.PaperSize;
        var theme = new ComboBox { Width = 190, Margin = new Thickness(0, 4, 0, 10) };
        foreach (var option in new[] { "Dark", "White", "Aged paper" }) theme.Items.Add(option);
        theme.SelectedItem = _book.PageTheme;
        if (theme.SelectedIndex < 0) theme.SelectedItem = "Dark";
        if (placement.SelectedIndex < 0) placement.SelectedItem = "Footer right";
        if (size.SelectedIndex < 0) size.SelectedItem = "A4";
        var panel = new StackPanel { Margin = new Thickness(15) };
        panel.Children.Add(new TextBlock { Text = "Running header" }); panel.Children.Add(header);
        panel.Children.Add(new TextBlock { Text = "Running footer" }); panel.Children.Add(footer);
        panel.Children.Add(new TextBlock { Text = "Page number position" }); panel.Children.Add(placement);
        panel.Children.Add(new TextBlock { Text = "Page size" }); panel.Children.Add(size);
        panel.Children.Add(new TextBlock { Text = "Page color" }); panel.Children.Add(theme);
        panel.Children.Add(new TextBlock { Text = "Use {chapter}, {document}, or {page} in header and footer text.", Foreground = (Brush)FindResource("MutedBrush"), Margin = new Thickness(0, 4, 0, 0) });
        var dialog = SmallDialog("Page headers and footers", panel, "Apply");
        if (dialog.ShowDialog() != true) return;
        _book.HeaderText = header.Text; _book.FooterText = footer.Text;
        _book.PageNumberPlacement = placement.SelectedItem?.ToString() ?? "Footer right";
        _book.PaperSize = size.SelectedItem?.ToString() ?? "A4";
        _book.PageTheme = theme.SelectedItem?.ToString() ?? "Dark";
        CurrentChapter.Pages = PaginateText(CurrentChapter.Text, PageCharacterCapacity(), CurrentChapter.PageBreakOffsets);
        BuildPageSheets(); UpdateStats(); QueueSave();
    }

    private void Find_Click(object sender, RoutedEventArgs e)
    {
        var input = new TextBox { Width = 280, Margin = new Thickness(0, 4, 0, 8) };
        var next = new Button { Content = "Find next", Margin = new Thickness(0, 4, 0, 8) };
        var panel = new StackPanel { Margin = new Thickness(15) }; panel.Children.Add(new TextBlock { Text = "Find in this chapter" }); panel.Children.Add(input); panel.Children.Add(next);
        var dlg = SmallDialog("Find", panel, "Close"); next.Click += (_, _) => FindNext(input.Text);
        dlg.ShowDialog();
    }

    private void Undo_Click(object sender, RoutedEventArgs e) { if (Editor.CanUndo) Editor.Undo(); Editor.Focus(); }
    private void Redo_Click(object sender, RoutedEventArgs e) { if (Editor.CanRedo) Editor.Redo(); Editor.Focus(); }

    private void FindNext(string query)
    {
        if (string.IsNullOrEmpty(query)) return;
        var text = CurrentChapter.Text;
        var from = CurrentChapter.Pages.Take(_activePage).Sum(p => p.Length) + GetCaretCharacterOffset(Editor);
        var index = text.IndexOf(query, from, StringComparison.CurrentCultureIgnoreCase);
        if (index < 0 && from > 0) index = text.IndexOf(query, StringComparison.CurrentCultureIgnoreCase);
        if (index < 0) { SystemSounds.Beep.Play(); return; }
        var offset = 0;
        for (var i = 0; i < CurrentChapter.Pages.Count; i++)
        {
            var pageText = CurrentChapter.Pages[i];
            if (index < offset + pageText.Length || i == CurrentChapter.Pages.Count - 1)
            {
                _activePage = i; var pageEditor = _pageEditors[i];
                var local = Math.Clamp(index - offset, 0, pageText.Length);
                pageEditor.Selection.Select(GetTextPosition(pageEditor, local), GetTextPosition(pageEditor, Math.Min(pageText.Length, local + query.Length)));
                pageEditor.Focus(); if (PageStack.Children[i] is FrameworkElement page) page.BringIntoView(); return;
            }
            offset += pageText.Length;
        }
    }

    private static TextPointer GetTextPosition(RichTextBox editor, int offset)
    {
        var pointer = editor.Document.ContentStart; var remaining = offset;
        while (pointer is not null)
        {
            if (pointer.GetPointerContext(LogicalDirection.Forward) == TextPointerContext.Text)
            {
                var run = pointer.GetTextInRun(LogicalDirection.Forward);
                if (remaining <= run.Length) return pointer.GetPositionAtOffset(remaining, LogicalDirection.Forward) ?? pointer;
                remaining -= run.Length; pointer = pointer.GetPositionAtOffset(run.Length, LogicalDirection.Forward);
            }
            else pointer = pointer.GetNextContextPosition(LogicalDirection.Forward);
            if (pointer is null) break;
        }
        return editor.Document.ContentEnd;
    }

    private void Replace_Click(object sender, RoutedEventArgs e)
    {
        var find = new TextBox { Width = 300, Margin = new Thickness(0, 3, 0, 8) };
        var replacement = new TextBox { Width = 300, Margin = new Thickness(0, 3, 0, 8) };
        var all = new Button { Content = "Replace all", Margin = new Thickness(0, 6, 0, 8) };
        var panel = new StackPanel { Margin = new Thickness(15) }; panel.Children.Add(new TextBlock { Text = "Find" }); panel.Children.Add(find); panel.Children.Add(new TextBlock { Text = "Replace with" }); panel.Children.Add(replacement); panel.Children.Add(all);
        var dlg = SmallDialog("Find and replace", panel, "Close");
        all.Click += (_, _) =>
        {
            if (string.IsNullOrEmpty(find.Text)) return;
            SaveWorkspace(true);
            var changed = CurrentChapter.Text.Replace(find.Text, replacement.Text, StringComparison.CurrentCultureIgnoreCase);
            _loading = true;
            CurrentChapter.Text = changed; CurrentChapter.PageBreakOffsets.Clear();
            CurrentChapter.Pages = PaginateText(changed, PageCharacterCapacity());
            BuildPageSheets(); _loading = false; UpdateStats(); SaveWorkspace(false);
        };
        dlg.ShowDialog();
    }

    private void Focus_Click(object sender, RoutedEventArgs e)
    {
        _focus = !_focus;
        WorkspaceGrid.ColumnDefinitions[0].Width = _focus ? new GridLength(0) : new GridLength(250);
        SidePanel.Visibility = _focus ? Visibility.Collapsed : Visibility.Visible;
        TopBar.Visibility = _focus ? Visibility.Collapsed : Visibility.Visible;
        FocusButton.Content = _focus ? "Exit focus" : "Focus";
    }

    private void Timer_Click(object sender, RoutedEventArgs e)
    {
        _timerRunning = !_timerRunning;
        if (_timerRunning) _writingClock.Start(); else _writingClock.Stop();
        TimerButton.Content = _timerRunning ? $"Pause · {TimeSpan.FromSeconds(_writingSeconds):mm\\:ss}" : (_writingSeconds > 0 ? $"Resume · {TimeSpan.FromSeconds(_writingSeconds):mm\\:ss}" : "Start timer");
    }

    private void MoveText_Click(object sender, RoutedEventArgs e)
    {
        _moveTextMode = !_moveTextMode;
        if (!_moveTextMode) EndParagraphMove(commit: true);
        MoveTextButton.Content = _moveTextMode ? "Done moving" : "Move text";
        MoveTextButton.Style = (Style)FindResource(_moveTextMode ? "OutlineButton" : "QuietButton");
        MoveTextButton.ToolTip = _moveTextMode
            ? "Drag a paragraph to move it; click Done moving to return to typing"
            : "Move a paragraph on the page; center guides appear while dragging";
        foreach (var editor in _pageEditors)
            editor.Cursor = _moveTextMode ? Cursors.SizeAll : null;
        SaveStatus.Text = _moveTextMode ? "Move mode · drag a paragraph" : "Ready to write";
    }

    private void MoveText_MouseDown(object sender, MouseButtonEventArgs e)
    {
        if (!_moveTextMode || e.ChangedButton != MouseButton.Left || sender is not RichTextBox editor) return;
        e.Handled = true;
        var point = e.GetPosition(editor);
        var figure = FindFloatingFigureAtPoint(editor, point);
        var pointer = editor.GetPositionFromPoint(point, snapToText: true);
        var paragraph = figure?.Blocks.OfType<Paragraph>().FirstOrDefault() ?? FindParagraph(pointer);
        if (paragraph is null) return;

        var startPoint = e.GetPosition(editor);
        if (figure is null)
        {
            _moveStartBounds = GetParagraphBounds(paragraph);
            try { figure = FloatParagraph(editor, paragraph, _moveStartBounds); }
            catch (InvalidOperationException ex) { SaveStatus.Text = ex.Message; return; }
        }
        _movingEditor = editor;
        _movingParagraph = paragraph;
        _moveStartPoint = startPoint;
        _movingFigure = figure;
        _moveFigureWidth = figure.Width.IsAuto ? _moveStartBounds.Width : figure.Width.Value;
        _moveFigureHeight = GetFloatingFigureHeight(figure);
        _moveStartFigureX = figure.HorizontalOffset;
        _moveStartFigureY = figure.VerticalOffset;
        _moveStartBounds = new Rect(_moveStartFigureX, _moveStartFigureY, Math.Max(1, _moveFigureWidth), Math.Max(1, _moveFigureHeight));
        _moveStartAlignment = paragraph.TextAlignment;
        _moveStartBackground = paragraph.Background;
        _moveChanged = false;
        paragraph.Background = new SolidColorBrush(Color.FromArgb(42, 85, 190, 205));
        _activePage = (int)editor.Tag;
        editor.CaptureMouse();
        Mouse.OverrideCursor = Cursors.SizeAll;
    }

    private void MoveText_MouseMove(object sender, MouseEventArgs e)
    {
        if (!_moveTextMode || _movingEditor is not { } editor || _movingParagraph is not { } paragraph || _movingFigure is not { } figure || !ReferenceEquals(sender, editor)) return;
        if (e.LeftButton != MouseButtonState.Pressed) { EndParagraphMove(commit: true); return; }

        var point = e.GetPosition(editor);
        var dx = point.X - _moveStartPoint.X;
        var dy = point.Y - _moveStartPoint.Y;
        var minX = -_moveStartFigureX;
        var maxX = Math.Max(minX, editor.ActualWidth - _moveFigureWidth - _moveStartFigureX);
        var minY = -_moveStartFigureY;
        var maxY = Math.Max(minY, editor.ActualHeight - _moveFigureHeight - _moveStartFigureY);
        dx = Math.Clamp(dx, minX, maxX);
        dy = Math.Clamp(dy, minY, maxY);

        const double guideSnapDistance = 10;
        var boundsCenterX = _moveStartFigureX + _moveFigureWidth / 2;
        var boundsCenterY = _moveStartFigureY + _moveFigureHeight / 2;
        var snapX = Math.Abs(boundsCenterX + dx - editor.ActualWidth / 2) <= guideSnapDistance;
        var snapY = Math.Abs(boundsCenterY + dy - editor.ActualHeight / 2) <= guideSnapDistance;
        figure.HorizontalOffset = snapX ? (editor.ActualWidth - _moveFigureWidth) / 2 : _moveStartFigureX + dx;
        figure.VerticalOffset = snapY ? (editor.ActualHeight - _moveFigureHeight) / 2 : _moveStartFigureY + dy;
        if (_floatingTextLayers.TryGetValue(editor, out var layer))
        {
            foreach (var visual in layer.Children.OfType<TextBlock>().Where(x => ReferenceEquals(x.Tag, figure)))
            {
                Canvas.SetLeft(visual, figure.HorizontalOffset);
                Canvas.SetTop(visual, figure.VerticalOffset);
            }
        }
        paragraph.TextAlignment = snapX ? TextAlignment.Center : _moveStartAlignment;
        _moveChanged = _moveChanged || Math.Abs(dx) > 2 || Math.Abs(dy) > 2;
        DrawAlignmentGuides(editor, snapX, snapY);
    }

    private void MoveText_MouseUp(object sender, MouseButtonEventArgs e)
    {
        if (_movingEditor is null || !ReferenceEquals(sender, _movingEditor)) return;
        e.Handled = true;
        EndParagraphMove(commit: true);
    }

    private void MoveText_LostMouseCapture(object sender, MouseEventArgs e)
    {
        if (_movingEditor is not null && ReferenceEquals(sender, _movingEditor)) EndParagraphMove(commit: true);
    }

    private void EndParagraphMove(bool commit)
    {
        var editor = _movingEditor;
        var paragraph = _movingParagraph;
        var changed = _moveChanged;
        _movingFigure = null;
        if (paragraph is not null) paragraph.Background = _moveStartBackground;
        if (editor is not null && _alignmentGuides.TryGetValue(editor, out var guides)) guides.Children.Clear();
        _movingEditor = null;
        _movingParagraph = null;
        _moveChanged = false;
        if (editor is not null && editor.IsMouseCaptured) editor.ReleaseMouseCapture();
        Mouse.OverrideCursor = null;

        if (commit && changed && editor?.Tag is int pageIndex && pageIndex < CurrentChapter.PageMarkup.Count)
        {
            CurrentChapter.PageMarkup[pageIndex] = SavePageMarkup(editor);
            QueueSave();
        }
    }

    private void DrawAlignmentGuides(RichTextBox editor, bool verticalCenter, bool horizontalCenter)
    {
        if (!_alignmentGuides.TryGetValue(editor, out var canvas)) return;
        canvas.Children.Clear();
        var guideBrush = new SolidColorBrush(Color.FromRgb(81, 198, 211));
        if (verticalCenter)
            canvas.Children.Add(new Line { X1 = editor.ActualWidth / 2, X2 = editor.ActualWidth / 2, Y1 = 0, Y2 = editor.ActualHeight, Stroke = guideBrush, StrokeThickness = 1, StrokeDashArray = [3, 3] });
        if (horizontalCenter)
            canvas.Children.Add(new Line { X1 = 0, X2 = editor.ActualWidth, Y1 = editor.ActualHeight / 2, Y2 = editor.ActualHeight / 2, Stroke = guideBrush, StrokeThickness = 1, StrokeDashArray = [3, 3] });
    }

    private static Paragraph? FindParagraph(TextPointer? pointer)
    {
        for (var element = pointer?.Parent as TextElement; element is not null; element = element.Parent as TextElement)
            if (element is Paragraph paragraph) return paragraph;
        return null;
    }

    private static Figure? FindFloatingFigure(TextPointer? pointer)
    {
        for (var element = pointer?.Parent as TextElement; element is not null; element = element.Parent as TextElement)
            if (element is Figure figure && DocumentFormatService.FindFloatingMarker(figure) is not null) return figure;
        return null;
    }

    private Figure FloatParagraph(RichTextBox editor, Paragraph paragraph, Rect textBounds)
    {
        var blocks = GetContainingBlocks(paragraph);
        if (blocks is null)
            throw new InvalidOperationException("This paragraph is inside a layout that cannot be moved safely.");

        var wasLoading = _loading;
        _loading = true;
        var next = paragraph.NextBlock;
        var marker = DocumentFormatService.CreateFloatingMarker();
        var flowHeight = GetParagraphFlowHeight(paragraph);
        var originalMargin = paragraph.Margin;
        blocks.Remove(paragraph);

        var placeholder = new Paragraph { FontSize = 1, LineHeight = flowHeight, Margin = originalMargin };
        placeholder.Inlines.Add(new Run(marker) { FontSize = 1, Foreground = Brushes.Transparent });
        if (next is not null) blocks.InsertBefore(next, placeholder); else blocks.Add(placeholder);

        paragraph.Inlines.InsertBefore(paragraph.Inlines.FirstInline, new Run(marker) { FontSize = 1, Foreground = Brushes.Transparent });
        var width = Math.Clamp(textBounds.Width + originalMargin.Left + originalMargin.Right, 24, Math.Max(24, editor.ActualWidth));
        var figure = new Figure(paragraph)
        {
            HorizontalAnchor = FigureHorizontalAnchor.PageLeft,
            VerticalAnchor = FigureVerticalAnchor.PageTop,
            HorizontalOffset = Math.Max(0, textBounds.Left - originalMargin.Left),
            VerticalOffset = Math.Max(0, textBounds.Top),
            Width = new FigureLength(width),
            WrapDirection = WrapDirection.None
        };
        var anchor = new Paragraph { FontSize = 1, LineHeight = 1, Margin = new Thickness(0) };
        anchor.Inlines.Add(figure);
        editor.Document.Blocks.Add(anchor);
        _loading = wasLoading;
        RefreshFloatingTextLayer(editor);
        return figure;
    }

    private static BlockCollection? GetContainingBlocks(Paragraph paragraph) => paragraph.Parent switch
    {
        FlowDocument document => document.Blocks,
        Section section => section.Blocks,
        ListItem listItem => listItem.Blocks,
        TableCell tableCell => tableCell.Blocks,
        _ => null
    };

    private Figure? FindFloatingFigureAtPoint(RichTextBox editor, Point point)
    {
        if (!_floatingTextLayers.TryGetValue(editor, out var layer)) return null;
        foreach (var visual in layer.Children.OfType<TextBlock>().Reverse())
        {
            var rect = new Rect(Canvas.GetLeft(visual), Canvas.GetTop(visual), visual.ActualWidth, visual.ActualHeight);
            if (rect.Contains(point) && visual.Tag is Figure figure) return figure;
        }
        return null;
    }

    private Canvas CreateFloatingTextLayer(RichTextBox editor)
    {
        var layer = new Canvas { IsHitTestVisible = true, ClipToBounds = true };
        foreach (var figure in DocumentFormatService.FindFloatingFigures(editor.Document))
        {
            var paragraph = figure.Blocks.OfType<Paragraph>().FirstOrDefault();
            if (paragraph is null) continue;
            var width = figure.Width.IsAuto ? Math.Max(24, editor.ActualWidth - figure.HorizontalOffset) : figure.Width.Value;
            var visual = new TextBlock
            {
                Tag = figure,
                Width = Math.Max(24, width),
                TextWrapping = TextWrapping.Wrap,
                FontFamily = paragraph.FontFamily,
                FontSize = double.IsNaN(paragraph.FontSize) || paragraph.FontSize <= 1 ? editor.FontSize : paragraph.FontSize,
                FontWeight = paragraph.FontWeight,
                FontStyle = paragraph.FontStyle,
                Foreground = editor.Foreground,
                TextAlignment = paragraph.TextAlignment,
                LineHeight = double.IsNaN(paragraph.LineHeight) ? double.NaN : paragraph.LineHeight,
                Padding = new Thickness(0),
                Margin = paragraph.Margin,
                IsHitTestVisible = true
            };
            var marker = DocumentFormatService.FindFloatingMarker(figure);
            foreach (var inline in paragraph.Inlines)
            {
                if (inline is Run run)
                {
                    if (string.Equals(run.Text, marker, StringComparison.Ordinal)) continue;
                    var copy = new Run(run.Text);
                    if (run.ReadLocalValue(TextElement.FontFamilyProperty) != DependencyProperty.UnsetValue) copy.FontFamily = run.FontFamily;
                    if (run.ReadLocalValue(TextElement.FontSizeProperty) != DependencyProperty.UnsetValue && run.FontSize > 1) copy.FontSize = run.FontSize;
                    if (run.ReadLocalValue(TextElement.FontWeightProperty) != DependencyProperty.UnsetValue) copy.FontWeight = run.FontWeight;
                    if (run.ReadLocalValue(TextElement.FontStyleProperty) != DependencyProperty.UnsetValue) copy.FontStyle = run.FontStyle;
                    if (run.ReadLocalValue(TextElement.ForegroundProperty) != DependencyProperty.UnsetValue) copy.Foreground = run.Foreground;
                    if (run.ReadLocalValue(Inline.TextDecorationsProperty) != DependencyProperty.UnsetValue) copy.TextDecorations = run.TextDecorations;
                    visual.Inlines.Add(copy);
                }
                else if (inline is LineBreak) visual.Inlines.Add(new LineBreak());
            }
            layer.Children.Add(visual);
            visual.PreviewMouseLeftButtonDown += FloatingText_MouseDown;
            Canvas.SetLeft(visual, figure.HorizontalOffset);
            Canvas.SetTop(visual, figure.VerticalOffset);
        }
        return layer;
    }

    private void RefreshFloatingTextLayer(RichTextBox editor)
    {
        if (!_floatingTextLayers.TryGetValue(editor, out var current) || !DocumentFormatService.FindFloatingFigures(editor.Document).Any()) return;
        var rebuilt = CreateFloatingTextLayer(editor);
        current.Children.Clear();
        foreach (var child in rebuilt.Children.Cast<UIElement>().ToArray())
        {
            rebuilt.Children.Remove(child);
            current.Children.Add(child);
        }
    }

    private void FloatingText_MouseDown(object sender, MouseButtonEventArgs e)
    {
        if (_moveTextMode || sender is not TextBlock visual || visual.Tag is not Figure figure) return;
        var editor = _floatingTextLayers.FirstOrDefault(pair => ReferenceEquals(pair.Value, visual.Parent)).Key;
        var paragraph = figure.Blocks.OfType<Paragraph>().FirstOrDefault();
        if (editor is null || paragraph is null) return;
        var marker = DocumentFormatService.FindFloatingMarker(figure);
        var markerRun = paragraph.Inlines.OfType<Run>().FirstOrDefault(run => run.Text == marker);
        var textStart = markerRun?.ElementEnd ?? paragraph.ContentStart;
        var point = e.GetPosition(visual);
        var visualPointer = visual.GetPositionFromPoint(point, snapToText: true);
        var visibleOffset = visualPointer is null ? 0 : new TextRange(visual.ContentStart, visualPointer).Text.Length;
        var caret = textStart.GetPositionAtOffset(Math.Clamp(visibleOffset, 0, Math.Max(0, textStart.GetOffsetToPosition(paragraph.ContentEnd))), LogicalDirection.Forward) ?? textStart;
        editor.CaretPosition = caret;
        editor.Focus();
        _activePage = (int)editor.Tag;
        e.Handled = true;
    }

    private static double GetParagraphFlowHeight(Paragraph paragraph)
    {
        var bounds = GetParagraphBounds(paragraph);
        var lines = Math.Max(1, (int)Math.Round(bounds.Height / Math.Max(1, paragraph.FontSize * 1.2)));
        var lineHeight = double.IsNaN(paragraph.LineHeight) ? Math.Max(1, paragraph.FontSize * 1.2) : Math.Max(1, paragraph.LineHeight);
        return Math.Max(1, lines * lineHeight);
    }

    private static double GetFloatingFigureHeight(Figure figure)
    {
        var total = 0d;
        foreach (var paragraph in figure.Blocks.OfType<Paragraph>())
        {
            var lines = Math.Max(1, (int)Math.Round(GetParagraphBounds(paragraph).Height / Math.Max(1, paragraph.FontSize * 1.2)));
            var lineHeight = double.IsNaN(paragraph.LineHeight) ? Math.Max(1, paragraph.FontSize * 1.2) : Math.Max(1, paragraph.LineHeight);
            total += lines * lineHeight + paragraph.Margin.Top + paragraph.Margin.Bottom;
        }
        return Math.Max(1, total);
    }

    private static Rect GetParagraphBounds(Paragraph paragraph)
    {
        var bounds = Rect.Empty;
        var pointer = paragraph.ContentStart;
        var steps = 0;
        while (pointer is not null && pointer.CompareTo(paragraph.ContentEnd) < 0)
        {
            var rect = pointer.GetCharacterRect(LogicalDirection.Forward);
            if (!rect.IsEmpty) bounds.Union(rect);
            var next = pointer.GetNextInsertionPosition(LogicalDirection.Forward);
            if (next is null || next.CompareTo(pointer) <= 0 || ++steps > 10000) break;
            pointer = next;
        }
        if (bounds.IsEmpty)
        {
            var caret = paragraph.ContentStart.GetCharacterRect(LogicalDirection.Forward);
            bounds = new Rect(caret.X, caret.Y, Math.Max(caret.Width, 1), Math.Max(caret.Height, 1));
        }
        return bounds;
    }

    private void Editor_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (sender is not RichTextBox pageEditor) return;
        _activePage = (int)pageEditor.Tag;
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.S) { Save_Click(this, new RoutedEventArgs()); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.Z)
        {
            if ((Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift) pageEditor.Redo(); else pageEditor.Undo();
            e.Handled = true;
        }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.Y) { pageEditor.Redo(); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.Enter)
        {
            AddPageBreak(pageEditor); e.Handled = true; return;
        }
        if (_book.Mode == "Screenplay" && (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key is Key.D1 or Key.D2 or Key.D3 or Key.D4)
        {
            e.Handled = true;
            var type = e.Key switch { Key.D1 => "INT. LOCATION - DAY", Key.D2 => "CHARACTER", Key.D3 => "Dialogue", _ => "CUT TO:" };
            var paragraph = pageEditor.CaretPosition.Paragraph;
            if (paragraph is not null)
            {
                paragraph.TextAlignment = e.Key switch { Key.D2 => TextAlignment.Center, Key.D4 => TextAlignment.Right, _ => TextAlignment.Left };
                paragraph.Margin = e.Key switch
                {
                    Key.D2 => new Thickness(115, 14, 115, 0),
                    Key.D3 => new Thickness(95, 0, 95, 8),
                    Key.D4 => new Thickness(0, 12, 0, 0),
                    _ => new Thickness(0, 12, 0, 7)
                };
            }
            if (e.Key is Key.D1 or Key.D2 or Key.D4) type = type.ToUpperInvariant();
            pageEditor.CaretPosition.InsertTextInRun(type); QueueSave();
        }
    }

    private void AddPageBreak(RichTextBox pageEditor)
    {
        CaptureEditor();
        var pageIndex = (int)pageEditor.Tag;
        var pageStart = CurrentChapter.Pages.Take(pageIndex).Sum(p => p.Length);
        var offset = Math.Clamp(pageStart + GetCaretCharacterOffset(pageEditor), 0, CurrentChapter.Text.Length);
        if (!CurrentChapter.PageBreakOffsets.Contains(offset)) CurrentChapter.PageBreakOffsets.Add(offset);
        CurrentChapter.PageBreakOffsets.Sort();
        CurrentChapter.Pages = PaginateText(CurrentChapter.Text, PageCharacterCapacity(), CurrentChapter.PageBreakOffsets);
        BuildPageSheets(offset); UpdateStats(); QueueSave();
    }

    private void Window_KeyDown(object sender, KeyEventArgs e)
    {
        if (e.Key == Key.Escape && _focus) Focus_Click(this, new RoutedEventArgs());
        if (e.Key == Key.F9) Focus_Click(this, new RoutedEventArgs());
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.S) { Save_Click(this, new RoutedEventArgs()); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.N) { New_Click(this, new RoutedEventArgs()); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.O) { Open_Click(this, new RoutedEventArgs()); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.F) { Find_Click(this, new RoutedEventArgs()); e.Handled = true; }
        if ((Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control && e.Key == Key.H) { Replace_Click(this, new RoutedEventArgs()); e.Handled = true; }
    }

    protected override void OnClosed(EventArgs e)
    {
        _saveTimer.Stop(); SaveWorkspace(false); base.OnClosed(e);
    }
}
