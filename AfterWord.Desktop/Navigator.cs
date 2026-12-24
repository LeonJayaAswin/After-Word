using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace AfterWord;

public partial class MainWindow
{
    private void Zoom_Click(object sender, RoutedEventArgs e)
    {
        var step = int.Parse((string)((Button)sender).Tag);
        var percent = step == 0 ? 100 : Math.Clamp((int)Math.Round(PageZoom.ScaleX * 100) + step, 50, 200);
        var ratio = (PageScroll.VerticalOffset + PageScroll.ViewportHeight / 2) / PageZoom.ScaleY;
        PageZoom.ScaleX = PageZoom.ScaleY = percent / 100d;
        ZoomLabel.Content = $"{percent}%";
        PageScroll.ScrollToVerticalOffset(ratio * PageZoom.ScaleY - PageScroll.ViewportHeight / 2);
    }

    private void MoveChapter_Click(object sender, RoutedEventArgs e)
    {
        var target = _book.ActiveChapter + int.Parse((string)((MenuItem)sender).Tag);
        if (target < 0 || target >= _book.Chapters.Count) return;
        CaptureEditor();
        var chapter = CurrentChapter;
        _book.Chapters.RemoveAt(_book.ActiveChapter);
        _book.Chapters.Insert(target, chapter);
        _book.ActiveChapter = target;
        RenderBook();
        QueueSave();
    }

    private record Destination(int Chapter, int Page, int Offset, int Length, string Label)
    {
        public override string ToString() => Label;
    }

    private IEnumerable<Destination> Destinations(int filter, string query)
    {
        var number = 0;
        for (int c = 0; c < _book.Chapters.Count; c++)
        {
            var chapter = _book.Chapters[c];
            for (int p = 0; p < chapter.Pages.Count; p++)
            {
                number++;
                var text = chapter.Pages[p];
                var prefix = $"P. {number:000}   ·   {chapter.Title}";
                if (filter == 0 && (query.Length == 0 || number.ToString() == query ||
                    chapter.Title.Contains(query, StringComparison.OrdinalIgnoreCase)))
                {
                    yield return new(c, p, 0, 0, $"{prefix}   ·   {CountWords(text):N0} words");
                    continue;
                }
                var pattern = filter switch
                {
                    1 => @"(?im)^[ \t]*(?:INT\./EXT\.|INT\.|EXT\.|I/E\.)[^\r\n]*",
                    2 => @"(?i)\b(?:TODO|FIXME|TBD)\b|\[[^\]\r\n]+\]",
                    3 => @"(?i)\b(\p{L}+)[ \t]+\1\b",
                    _ => "(?i)" + Regex.Escape(query)
                };
                foreach (Match hit in Regex.Matches(text, pattern))
                {
                    var start = Math.Max(0, hit.Index - 22);
                    var sample = text.Substring(start, Math.Min(72, text.Length - start)).Replace("\r", "").Replace('\n', ' ').Trim();
                    if (filter != 0 && !sample.Contains(query, StringComparison.OrdinalIgnoreCase)
                        && !hit.Value.Contains(query, StringComparison.OrdinalIgnoreCase)) continue;
                    yield return new(c, p, hit.Index, hit.Length, $"{prefix}\n{sample}");
                }
            }
        }
    }

    private void Navigator_Click(object sender, RoutedEventArgs e)
    {
        CaptureEditor();
        var panel = new StackPanel { Margin = new Thickness(18, 18, 18, 0) };
        var filter = new ComboBox { ItemsSource = new[] { "Pages & text", "Scene headings", "Draft flags   ·   TODO, FIXME, TBD, [placeholders]", "Repeated words" }, SelectedIndex = 0 };
        var search = new TextBox { Margin = new Thickness(0, 10, 0, 8) };
        var status = new TextBlock { Margin = new Thickness(0, 0, 0, 8), Foreground = (Brush)FindResource("MutedBrush") };
        var list = new ListBox { Height = 300 };
        panel.Children.Add(filter);
        panel.Children.Add(new TextBlock { Text = "Search by page number, chapter title or text", Margin = new Thickness(0, 12, 0, 0) });
        panel.Children.Add(search);
        panel.Children.Add(status);
        panel.Children.Add(list);
        var dialog = SmallDialog("Manuscript navigator", panel, "Go to selection");
        void Refresh()
        {
            var results = Destinations(filter.SelectedIndex, search.Text.Trim()).ToList();
            list.ItemsSource = results;
            list.SelectedIndex = results.Count > 0 ? 0 : -1;
            status.Text = results.Count == 0 ? "No matches" : results.Count == 1 ? "1 result across the manuscript" : $"{results.Count:N0} results across the manuscript";
        }
        filter.SelectionChanged += (_, _) => Refresh();
        search.TextChanged += (_, _) => Refresh();
        list.MouseDoubleClick += (_, e) =>
        {
            if (ItemsControl.ContainerFromElement(list, e.OriginalSource as DependencyObject) is ListBoxItem)
                dialog.DialogResult = true;
        };
        dialog.Loaded += (_, _) => search.Focus();
        dialog.PreviewKeyDown += (_, key) =>
        {
            if (key.Key == Key.Escape) dialog.Close();
        };
        Refresh();
        if (dialog.ShowDialog() != true || list.SelectedItem is not Destination dest) return;
        ChapterList.SelectedIndex = dest.Chapter;
        _activePage = dest.Page;
        var editor = Editor;
        editor.Focus();
        editor.Selection.Select(GetTextPosition(editor, dest.Offset), GetTextPosition(editor, dest.Offset + dest.Length));
        editor.UpdateLayout();
        editor.BringIntoView(editor.Selection.Start.GetCharacterRect(System.Windows.Documents.LogicalDirection.Forward));
    }
}

