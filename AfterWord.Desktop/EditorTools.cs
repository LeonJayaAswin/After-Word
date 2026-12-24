using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Threading;

namespace AfterWord;

public partial class MainWindow
{
    private readonly TextBlock _ghost = new()
    {
        Opacity = .55, IsHitTestVisible = false, Focusable = false,
        HorizontalAlignment = HorizontalAlignment.Left, VerticalAlignment = VerticalAlignment.Top,
        TextTrimming = TextTrimming.CharacterEllipsis
    };
    private RichTextBox? _completionEditor;
    private string[] _suffixes = [];
    private int _choice;
    private DispatcherOperation? _pendingCompletion;

    private void HideCompletion(RichTextBox? editor = null)
    {
        if (editor != null && editor != _completionEditor) return;
        _pendingCompletion?.Abort();
        _pendingCompletion = null;
        if (_ghost.Parent is Grid grid) grid.Children.Remove(_ghost);
        _completionEditor = null;
        _suffixes = [];
        _choice = 0;
    }

    private static string[] CompletionSuffixes(string line, string chapter)
    {
        if (line.Length > 160 || line.Contains('\n')) return [];
        var choices = new List<string>();
        var scene = Regex.Match(line, @"^(INT\./EXT|INT|EXT|EST|I/E)\.?(?:\s+(.*))?$", RegexOptions.IgnoreCase);
        if (scene.Success)
        {
            var prefix = scene.Groups[1].Value;
            var location = scene.Groups[2].Value;
            var divider = location.IndexOf(" -", StringComparison.Ordinal);
            if (divider >= 0) location = location[..divider];
            if (location.Length == 0) location = "[LOCATION]";
            var dot = line.Length > prefix.Length && line[prefix.Length] == ' ' ? "" : ".";
            foreach (var time in new[] { "DAY", "NIGHT", "CONTINUOUS", "MORNING", "EVENING" })
                choices.Add($"{prefix}{dot} {location} - {time}");
        }
        else
        {
            if (line.Length > 0)
                choices.AddRange(["INT. [LOCATION] - DAY", "EXT. [LOCATION] - DAY", "CUT TO:", "FADE IN:", "FADE OUT.", "DISSOLVE TO:"]);
            if (line.Length <= 35 && line == line.ToUpperInvariant())
            {
                foreach (Match cue in Regex.Matches(chapter, @"(?m)^[A-Z][A-Z0-9 '’\-]{0,34}(?=\r?\n[^\r\n])"))
                    choices.Add(cue.Value);
                choices.AddRange(["CHARACTER", "VOICE OVER", "OFFSCREEN"]);
            }
        }
        return choices.Where(s => s.Length > line.Length && s.StartsWith(line, StringComparison.OrdinalIgnoreCase))
            .Select(s => s[line.Length..]).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }

    private void UpdateScreenplaySuggestions(RichTextBox editor)
    {
        if (_loading || _book.Mode != "Screenplay" || !editor.IsKeyboardFocusWithin || !_pageEditors.Contains(editor)) return;
        HideCompletion();
        if (!editor.Selection.IsEmpty) return;
        _completionEditor = editor;
        _pendingCompletion = Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
        {
            _pendingCompletion = null;
            if (editor == _completionEditor && editor.IsKeyboardFocusWithin) ShowCompletion(editor);
        }));
    }

    private void ShowCompletion(RichTextBox editor)
    {
        if (!editor.Selection.IsEmpty ||
            editor.CaretPosition.Paragraph is not Paragraph paragraph || editor.Parent is not Grid grid) return;
        if (new TextRange(editor.CaretPosition, paragraph.ContentEnd).Text.Length != 0) return;
        _suffixes = CompletionSuffixes(ParagraphText(paragraph), CurrentChapter.Text);
        if (_suffixes.Length == 0) return;
        var caret = editor.CaretPosition;
        var rect = caret.GetCharacterRect(LogicalDirection.Forward);
        if (rect.IsEmpty || rect.X < 0 || rect.X > editor.ActualWidth - 20 || rect.Top < 0) { HideCompletion(); return; }
        _ghost.Text = _suffixes[0];
        _ghost.FontFamily = (FontFamily)editor.Selection.GetPropertyValue(TextElement.FontFamilyProperty);
        _ghost.FontSize = (double)editor.Selection.GetPropertyValue(TextElement.FontSizeProperty);
        _ghost.FontWeight = (FontWeight)editor.Selection.GetPropertyValue(TextElement.FontWeightProperty);
        _ghost.Foreground = editor.Foreground;
        _ghost.MaxWidth = editor.ActualWidth - rect.X - 3;
        _ghost.Measure(new Size(_ghost.MaxWidth, double.PositiveInfinity));
        _ghost.RenderTransform = new TranslateTransform(rect.X + 1, rect.Y + (rect.Height - _ghost.DesiredSize.Height) / 2);
        Grid.SetRow(_ghost, Grid.GetRow(editor));
        grid.Children.Add(_ghost);
    }

    private bool HandleCompletionKey(RichTextBox editor, KeyEventArgs e)
    {
        if (_book.Mode != "Screenplay") return false;
        var visible = editor == _completionEditor && _ghost.Parent != null;
        if (e.Key == Key.Space && Keyboard.Modifiers == ModifierKeys.Control)
        {
            if (!visible) UpdateScreenplaySuggestions(editor);
            else _ghost.Text = _suffixes[_choice = (_choice + 1) % _suffixes.Length];
            return true;
        }
        if (!visible || Keyboard.Modifiers != ModifierKeys.None) return false;
        if (e.Key == Key.Escape) { HideCompletion(); return true; }
        if (e.Key != Key.Tab || !editor.Selection.IsEmpty) return false;
        AcceptCompletion(editor);
        return true;
    }

    private void AcceptCompletion(RichTextBox editor)
    {
        var suffix = _ghost.Text;
        HideCompletion();
        editor.BeginChange();
        try
        {
            editor.Selection.Text = suffix;
            editor.CaretPosition = editor.Selection.End;
            FormatScreenplayPage(editor, editor.CaretPosition.Paragraph);
        }
        finally { editor.EndChange(); }
        HideCompletion();
    }

    private void PageColor_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_loading || PageColorBox.SelectedItem is not string theme || theme == _book.PageTheme) return;
        HideCompletion();
        _book.PageTheme = theme;
        _loading = true;
        try
        {
            foreach (var editor in _pageEditors)
            {
                if (editor.Parent is not Grid grid || grid.Parent is not Border page) continue;
                page.Background = GetPageBrush();
                page.BorderBrush = GetPageBorderBrush();
                editor.Foreground = editor.CaretBrush = GetInkBrush();
                EnsureReadableTextColors(editor, theme);
                foreach (var band in grid.Children.OfType<Grid>())
                    foreach (var label in band.Children.OfType<TextBlock>()) label.Foreground = GetPageBandBrush();
            }
            FontColorBox.SelectedIndex = 0;
        }
        finally { _loading = false; }
        CaptureEditor();
        QueueSave();
    }
}
