#if WORKSPACE_TESTS
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
namespace AfterWord;

internal static class WorkspaceTests
{
    [STAThread]
    public static int Main()
    {
        try
        {
            var app = new App();
            app.InitializeComponent();
            new MainWindow().VerifyWorkspace();
            Console.WriteLine("Workspace checks passed");
            return 0;
        }
        catch (Exception ex) { Console.WriteLine(ex); return 1; }
    }
}

public partial class MainWindow
{
    internal void VerifyWorkspace()
    {
        static void Check(bool ok, string message)
        {
            if (!ok) throw new Exception(message);
        }
        _book = new Manuscript { Mode = "Short story" };
        RenderBook();
        Check(ModeBox.Items.Count == 2 && _book.Mode == "Novel", "legacy mode");
        _book.Mode = "Screenplay";
        RenderBook();
        ApplyScreenplayTemplate();
        Check(Editor.Selection.Text == "[LOCATION]", "landing: " + Editor.Selection.Text);
        var root = (FrameworkElement)Content;
        var size = new Size(1240, 720);
        void Layout()
        {
            root.Measure(size);
            root.Arrange(new Rect(size));
            root.UpdateLayout();
        }
        Layout();
        Dispatcher.Invoke(() => { }, System.Windows.Threading.DispatcherPriority.ApplicationIdle);
        Layout();
        Check(ScreenplayTools.TranslatePoint(new Point(), root).Y >= PageScroll.TranslatePoint(new Point(0, PageScroll.ActualHeight), root).Y, "bottom hints");
        Check(CompletionSuffixes("", "CHARACTER\r\nHello").Length == 0 && CompletionSuffixes("   ", CurrentChapter.Text).Length == 0, "no empty suggestions");
        Check(_keys.Values.All(c => c.ToolTip is string tip && tip.Contains(System.Windows.Automation.AutomationProperties.GetAcceleratorKey(c))), "shortcut tooltips");
        var rect = Editor.Selection.Start.GetCharacterRect(LogicalDirection.Forward);
        var y = Editor.TranslatePoint(rect.TopLeft, PageScroll).Y;
        Check(y > 0 && y + rect.Height < PageScroll.ActualHeight, $"location outside viewport {y}/{PageScroll.ActualHeight}");
        var original = CurrentChapter.Text;
        Check(original.Contains("Write dialogue here.") && original.EndsWith("CUT TO:"), "template body");
        RenderBook();
        Check(ReadEditorText(Editor) == original, "rebuild");
        var dir = System.IO.Path.GetFullPath("obj/exports");
        System.IO.Directory.CreateDirectory(dir);
        foreach (bool keep in new[]{true, false})
        {
            ExportPdf($"{dir}/{keep}.pdf", keep);
            DocumentFormatService.ExportDocx($"{dir}/editable{keep}.docx", _book, keep);
            DocumentFormatService.ExportFixedLayoutDocx($"{dir}/fixed{keep}.docx", _book, PageDimensions.Width, PageDimensions.Height, RenderExportPage, keep);
        }
        var scene = Destinations(1, "").Single();
        Editor.Selection.Select(GetTextPosition(Editor, scene.Offset), GetTextPosition(Editor, scene.Offset + scene.Length));
        Check(Editor.Selection.Text == "INT. [LOCATION] - DAY", "scene selection: " + Editor.Selection.Text);
        Check(Destinations(2, "").Count() == 2, "placeholders");
        foreach (var theme in new[] { "White", "Aged paper", "Dark" })
        {
            PageColorBox.SelectedItem = theme;
            Check(_book.PageTheme == theme && Editor.Selection.Text == "INT. [LOCATION] - DAY" && original == CurrentChapter.Text, "theme selection");
        }
        Check(CompletionSuffixes("INT. CABIN - N", "").Single() == "IGHT", "time completion");
        Check(CompletionSuffixes("FADE", "").Length == 2, "transition choices");
        Check(CompletionSuffixes("AL", "ALICE\r\nHello").Contains("ICE"), "character cue");
        var chapter = new Chapter { Text = "EXT. FOREST - NIGHT\r\nthe the rain" };
        _book.Chapters.Add(chapter);
        _book.ActiveChapter = 1;
        RenderBook();
        DocumentFormatService.ExportDocx($"{dir}/multi.docx", _book, false);
        Check(Editor.Document.Blocks.FirstBlock!.TextAlignment == TextAlignment.Left, "scene alignment");
        Check(Destinations(3, "").Count() == 1 && Destinations(0, "FOREST").Count() == 1, "search");
        MoveChapter_Click(new MenuItem { Tag = "-1" }, new RoutedEventArgs());
        Check(_book.Chapters[0] == chapter && _book.Chapters[1].Text == original, "move");
        var last = (Paragraph)Editor.Document.Blocks.LastBlock!;
        last.Inlines.Clear();
        last.Inlines.Add(new Run("INT."));
        Editor.CaretPosition = last.ContentEnd;
        Layout();
        ShowCompletion(Editor);
        Layout();
        Check(_ghost.Parent != null && _ghost.Text == " [LOCATION] - DAY" && ReadEditorText(Editor).EndsWith("INT."), "preview");
        var preview = new System.Windows.Media.Imaging.RenderTargetBitmap(1240, 720, 96, 96, PixelFormats.Pbgra32);
        preview.Render(PageStack.Children[0]);
        var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
        encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(preview));
        using (var stream = System.IO.File.Create("obj/toolbar-preview.png")) encoder.Save(stream);
        AcceptCompletion(Editor);
        Check(ReadEditorText(Editor).EndsWith("INT. [LOCATION] - DAY") && _ghost.Parent == null, "accept");
        var blank = new Paragraph();
        Editor.Document.Blocks.Add(blank);
        Editor.CaretPosition = blank.ContentStart;
        Layout();
        ShowCompletion(Editor);
        Check(_ghost.Parent == null, "no character after scene heading");
        void Shortcut(System.Windows.Input.Key key) => _keys[(System.Windows.Input.ModifierKeys.Control, key)].RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        Shortcut(System.Windows.Input.Key.E);
        Check(blank.TextAlignment == TextAlignment.Center, "center shortcut");
        Shortcut(System.Windows.Input.Key.R);
        Check(blank.TextAlignment == TextAlignment.Right, "right shortcut");
        Shortcut(System.Windows.Input.Key.L);
        Check(blank.TextAlignment == TextAlignment.Left, "left shortcut");
        Shortcut(System.Windows.Input.Key.Z);
        Check(Editor.CaretPosition.Paragraph?.TextAlignment == TextAlignment.Right, "undo shortcut");
        Shortcut(System.Windows.Input.Key.Y);
        Check(Editor.CaretPosition.Paragraph?.TextAlignment == TextAlignment.Left, "redo shortcut");
        Zoom_Click(new Button { Tag = "10" }, new RoutedEventArgs());
        Check(PageZoom.ScaleX == 1.1, "zoom");
    }
}
#endif

