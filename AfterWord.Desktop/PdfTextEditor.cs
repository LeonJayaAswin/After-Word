using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace AfterWord;

public partial class PdfWorkspace
{
    internal record Segment(string Text, double X, double Y, double Width, double Height, double Size, string Font, int Color);
    internal record Layout(double Width, double Height, Segment[] Items);
    private readonly string _folder = Path.Combine(Path.GetTempPath(), $"AfterWordEdit-{Guid.NewGuid():N}");
    private int _page;
    private bool _edited;
    private TextBox? _field;
    private Button? _selected;
    private bool Pending => _field != null && _selected?.Tag is Segment item && item.Text != _field.Text;
    private bool Dirty => _edited || Pending || Notes.Text != _project.Notes;

    private void RefreshPreview() => _project.Export(_preview);

    private void EditText(object sender, RoutedEventArgs e)
    {
        if (!CommitLine() || !RenderSheet(_page)) return;
        Viewer.Visibility = Visibility.Collapsed;
        EditPane.Visibility = Visibility.Visible;
    }

    private void Reader(object sender, RoutedEventArgs e)
    {
        if (!CommitLine()) return;
        try
        {
            RefreshPreview();
            EditPane.Visibility = Visibility.Collapsed;
            Viewer.Visibility = Visibility.Visible;
            if (Viewer.CoreWebView2 == null) LoadViewer(this, e);
            else Viewer.Reload();
        }
        catch (Exception ex) { MessageBox.Show(this, ex.Message, "Preview failed"); }
    }

    private void Turn(object sender, RoutedEventArgs e)
    {
        var next = _page + int.Parse((string)((Button)sender).Tag);
        if (next >= 0 && next < _project.PageCount && CommitLine()) RenderSheet(next);
    }

    private bool RenderSheet(int index, int? edit = null)
    {
        Mouse.OverrideCursor = Cursors.Wait;
        try
        {
            Directory.CreateDirectory(_folder);
            string FileAt(string name) => Path.Combine(_folder, name);
            _project.Export(FileAt("source.pdf"));
            var start = new ProcessStartInfo(File.Exists(@"C:\Python314\python.exe") ? @"C:\Python314\python.exe" : "python.exe") { UseShellExecute = false, CreateNoWindow = true };
            start.ArgumentList.Add("-I");
            start.ArgumentList.Add(Path.Combine(AppContext.BaseDirectory, "PdfEdit.py"));
            start.ArgumentList.Add(_folder);
            start.ArgumentList.Add(index.ToString());
            if (edit.HasValue)
            {
                File.WriteAllText(FileAt("input.txt"), _field!.Text);
                start.ArgumentList.Add(edit.Value.ToString());
            }
            File.Delete(FileAt("error.txt"));
            using var process = Process.Start(start)!;
            if (!process.WaitForExit(30000))
            {
                process.Kill();
                throw new TimeoutException("PDF processing timed out.");
            }
            if (process.ExitCode != 0)
                throw new InvalidDataException(File.Exists(FileAt("error.txt")) ? File.ReadAllText(FileAt("error.txt")) : "Check Python and the PDF editing engine.");
            var layout = JsonSerializer.Deserialize<Layout>(File.ReadAllText(FileAt("page.json")))!;
            var bitmap = new BitmapImage();
            bitmap.BeginInit();
            bitmap.CacheOption = BitmapCacheOption.OnLoad;
            bitmap.CreateOptions = BitmapCreateOptions.IgnoreImageCache;
            bitmap.UriSource = new Uri(FileAt("page.png"));
            bitmap.EndInit();
            if (edit.HasValue)
            {
                var replacement = PdfProject.Import(FileAt("edited.pdf"));
                _project = replacement with { Title = _project.Title, Notes = _project.Notes };
                _edited = true;
            }
            _page = index;
            _field = null;
            _selected = null;
            Sheet.Children.Clear();
            const double scale = 1.35;
            Sheet.Width = layout.Width * scale;
            Sheet.Height = layout.Height * scale;
            Sheet.Background = new ImageBrush(bitmap);
            PageInfo.Text = $"Page {index + 1} of {_project.PageCount}    ·    Click text to edit";
            var surface = new FrameworkElementFactory(typeof(Grid));
            surface.SetValue(Panel.BackgroundProperty, Brushes.Transparent);
            var template = new ControlTemplate(typeof(Button)) { VisualTree = surface };
            for (int i = 0; i < layout.Items.Length; i++)
            {
                var item = layout.Items[i];
                var hit = new Button { Tag = item, Width = item.Width * scale, Height = item.Height * scale,
                    Background = Brushes.Transparent, BorderThickness = new Thickness(0), Padding = new Thickness(0),
                    Margin = new Thickness(0), Cursor = Cursors.IBeam, ToolTip = item.Text, TabIndex = i,
                    Template = template };

                Canvas.SetLeft(hit, item.X * scale);
                Canvas.SetTop(hit, item.Y * scale);
                hit.Click += SelectText;
                Sheet.Children.Add(hit);
            }
            UpdateStatus();
            return true;
        }
        catch (Exception ex)
        {
#if PDF_TESTS
            throw new InvalidOperationException("Page edit failed", ex);
#else
            MessageBox.Show(this, ex.Message, "PDF editor");
            return false;
#endif
        }
        finally { Mouse.OverrideCursor = null; }
    }

    private void SelectText(object sender, RoutedEventArgs e)
    {
        if (Pending) { _field!.Focus(); return; }
        CancelEdit(sender, e);
        _selected = (Button)sender;
        var item = (Segment)_selected.Tag;
        var color = item.Color;
        _field = new TextBox
        {
            Text = item.Text, Background = Brushes.White, Foreground = new SolidColorBrush(Color.FromRgb((byte)(color >> 16), (byte)(color >> 8), (byte)color)),
            FontFamily = new FontFamily(item.Font.StartsWith("Arial") ? "Arial" : item.Font.StartsWith("Courier") ? "Courier New" : "Times New Roman"),
            FontWeight = item.Font.Contains("Bold") ? FontWeights.Bold : FontWeights.Normal,
            FontStyle = item.Font.Contains("Italic") ? FontStyles.Italic : FontStyles.Normal,
            FontSize = item.Size * 1.35, Padding = new Thickness(0), Margin = new Thickness(0),
            MinWidth = _selected.Width, MaxWidth = Sheet.Width - Canvas.GetLeft(_selected), CaretBrush = Brushes.Black
        };
        Canvas.SetLeft(_field, Canvas.GetLeft(_selected));
        Canvas.SetTop(_field, Canvas.GetTop(_selected));
        Sheet.Children.Add(_field);
        _field.TextChanged += (_, _) => UpdateStatus();
        _field.PreviewKeyDown += (_, key) =>
        {
            if (key.Key == Key.Enter) { key.Handled = true; CommitLine(); }
            if (key.Key == Key.Escape) { key.Handled = true; CancelEdit(sender, e); }
        };
        _field.Focus();
        _field.SelectAll();
    }

    private void CancelEdit(object sender, RoutedEventArgs e)
    {
        if (_field != null) Sheet.Children.Remove(_field);
        _field = null;
        _selected = null;
        UpdateStatus();
    }

    private bool CommitLine()
    {
        if (Pending) return RenderSheet(_page, _selected!.TabIndex);
        CancelEdit(this, new RoutedEventArgs());
        return true;
    }

    private void ApplyEdit(object sender, RoutedEventArgs e) => CommitLine();
}
