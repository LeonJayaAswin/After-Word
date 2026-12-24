using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;

namespace AfterWord;

public partial class MainWindow
{
    private readonly Dictionary<(ModifierKeys, Key), Control> _keys = new();
    private readonly List<(string Action, string Keys)> _guide = new();

    private void RegisterShortcuts()
    {
        const ModifierKeys ctrl = ModifierKeys.Control, shift = ctrl | ModifierKeys.Shift;
        void Bind(Control control, string action, Key key, ModifierKeys mods = ctrl, string? display = null)
        {
            var label = display ?? (mods == ctrl ? "Ctrl+" : mods == shift ? "Ctrl+Shift+" : "") + key;
            _keys.Add((mods, key), control);
            _guide.Add((action, label));
            AutomationProperties.SetAcceleratorKey(control, label);
            if (control is MenuItem item) item.InputGestureText = label;
            var description = control.ToolTip as string;
            if (description == null || description.Contains("(Ctrl+") || description.Contains("(F9)")) description = action;
            control.ToolTip = $"{description}   ({label})";
            ToolTipService.SetInitialShowDelay(control, 450);
            ToolTipService.SetShowDuration(control, 10000);
        }

        Bind(NewAction, "New manuscript", Key.N);
        Bind(OpenAction, "Open manuscript", Key.O);
        Bind(ImportPdfAction, "Import PDF", Key.I, shift);
        Bind(SaveAction, "Save manuscript", Key.S);
        Bind(ExportAction, "Export", Key.E, shift);
        Bind(PrintAction, "Print", Key.P);
        Bind(NavigatorAction, "Manuscript navigator", Key.G);
        Bind(FindAction, "Find", Key.F);
        Bind(ReplaceAction, "Find and replace", Key.H);
        Bind(UndoAction, "Undo", Key.Z);
        Bind(RedoAction, "Redo", Key.Y, ctrl, "Ctrl+Y / Ctrl+Shift+Z");
        _keys.Add((shift, Key.Z), RedoAction);
        Bind(AlignLeft, "Align left", Key.L);
        Bind(AlignCenter, "Center", Key.E);
        Bind(AlignRight, "Align right", Key.R);
        Bind(AlignJustify, "Justify", Key.J);
        Bind(FontFamilyBox, "Font family", Key.F, shift);
        Bind(FontSizeBox, "Font size", Key.P, shift);
        Bind(LineSpacingBox, "Line spacing", Key.L, shift);
        Bind(FontColorBox, "Text color", Key.C, shift);
        Bind(PageColorBox, "Page color", Key.B, shift);
        Bind(HeaderFooterAction, "Page setup", Key.U, shift);
        Bind(ModeBox, "Writing mode", Key.M, shift);
        Bind(ScreenplayTemplateAction, "Screenplay template", Key.T, shift);
        Bind(AddChapterAction, "Add chapter", Key.N, shift);
        Bind(RenameChapterAction, "Rename chapter", Key.F2, ModifierKeys.None);
        Bind(MoveUpAction, "Move chapter up", Key.PageUp, shift);
        Bind(MoveDownAction, "Move chapter down", Key.PageDown, shift);
        Bind(DuplicateChapterAction, "Duplicate chapter", Key.D, shift);
        Bind(DeleteChapterAction, "Delete chapter", Key.F7, shift);
        Bind(NotesAction, "Story notes", Key.K);
        Bind(HistoryAction, "Version history", Key.H, shift);
        Bind(SettingsAction, "Writing settings", Key.OemComma, ctrl, "Ctrl+,");
        Bind(GoalAction, "Daily word goal", Key.G, shift);
        Bind(TimerButton, "Start or pause timer", Key.F8, ModifierKeys.None);
        Bind(FocusButton, "Toggle focus mode", Key.F9, ModifierKeys.None);
        Bind(ZoomInAction, "Zoom in", Key.OemPlus, ctrl, "Ctrl++");
        _keys.Add((shift, Key.OemPlus), ZoomInAction);
        _keys.Add((ctrl, Key.Add), ZoomInAction);
        Bind(ZoomOutAction, "Zoom out", Key.OemMinus, ctrl, "Ctrl+-");
        _keys.Add((ctrl, Key.Subtract), ZoomOutAction);
        Bind(ZoomLabel, "Reset zoom", Key.D0, ctrl, "Ctrl+0");
        Bind(ShortcutHelp, "Keyboard shortcuts", Key.F1, ModifierKeys.None);
        _guide.AddRange([
            ("Select all on page", "Ctrl+A"), ("Cut / Copy / Paste", "Ctrl+X / Ctrl+C / Ctrl+V"),
            ("Bold / Italic / Underline", "Ctrl+B / Ctrl+I / Ctrl+U"),
            ("Page break", "Ctrl+Enter"), ("Delete active page", "Ctrl+Shift+F8"),
            ("Scene heading / Character", "Ctrl+1 / Ctrl+2"), ("Dialogue / Transition", "Ctrl+3 / Ctrl+4"),
            ("Accept suggestion", "Tab"), ("Cycle suggestions", "Ctrl+Space"), ("Dismiss suggestion or exit focus", "Esc")
        ]);
    }

    private void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        var mods = Keyboard.Modifiers;
        if (mods == (ModifierKeys.Control | ModifierKeys.Shift) && e.Key == Key.F8 && _pageEditors.Count > 0)
        {
            e.Handled = true;
            if (!e.IsRepeat) DeletePage_Click(new MenuItem { Tag = _activePage }, new RoutedEventArgs());
            return;
        }
        if (!_keys.TryGetValue((mods, e.Key), out var control) || !control.IsEnabled) return;
        if (control == ScreenplayTemplateAction && _book.Mode != "Screenplay") return;
        if ((control == UndoAction || control == RedoAction) && Keyboard.FocusedElement is TextBox) return;
        e.Handled = true;
        if (e.IsRepeat && control != ZoomInAction && control != ZoomOutAction && control != UndoAction && control != RedoAction) return;
        if (control is ComboBox combo)
        {
            combo.Focus();
            combo.IsDropDownOpen = true;
        }
        else if (control is MenuItem menu) menu.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent));
        else control.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
    }

    private void ShortcutHelp_Click(object sender, RoutedEventArgs e)
    {
        var rows = new StackPanel { Margin = new Thickness(16, 12, 16, 0) };
        foreach (var (action, keys) in _guide)
        {
            var row = new DockPanel { Margin = new Thickness(0, 4, 0, 4) };
            row.Children.Add(new TextBlock { Text = action });
            row.Children.Add(new TextBlock { Text = keys, HorizontalAlignment = HorizontalAlignment.Right,
                FontFamily = new FontFamily("Consolas"), Foreground = Brushes.LightGray });
            rows.Children.Add(row);
        }
        var scroll = new ScrollViewer { Content = rows, Height = Math.Min(460, ActualHeight * .65), VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        var dialog = SmallDialog("Keyboard shortcuts", scroll, "Close");
        dialog.Loaded += (_, _) => scroll.Focus();
        dialog.PreviewKeyDown += (_, key) => { if (key.Key == Key.Escape) dialog.Close(); };
        dialog.ShowDialog();
    }
}
