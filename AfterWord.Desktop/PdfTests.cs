#if PDF_TESTS
using System.IO;
using System.Windows;
using System.Windows.Threading;
using Microsoft.Web.WebView2.Core;

namespace AfterWord;

internal static class PdfTests
{
    [STAThread]
    public static int Main(string[] args)
    {
        var source = PdfProject.Import(args[0]);
        if (!File.Exists(args[1])) source.Save(args[1]);
        var restored = PdfProject.Read(File.ReadAllText(args[1]));
        restored.Export("obj/roundtrip.pdf");
        if (restored.PageCount != source.PageCount || !File.ReadAllBytes(args[0]).SequenceEqual(File.ReadAllBytes("obj/roundtrip.pdf")))
            throw new Exception("PDF round trip mismatch.");
        Console.WriteLine($"Verified {restored.PageCount} pages and identical bytes");
        if (args.Length < 3) return 0;
        var app = new App();
        app.InitializeComponent();
        var frame = new DispatcherFrame();
        var result = 0;
        var window = new PdfWorkspace(restored, args[1]);
        window.Loaded += async (_, _) =>
        {
            try
            {
                for (int n = 0; n < 100 && window.Viewer.CoreWebView2?.Source?.StartsWith("file:") != true; n++)
                    await Task.Delay(200);
                await Task.Delay(3000);
                if (window.Viewer.Visibility != Visibility.Visible || window.Viewer.CoreWebView2 == null)
                    throw new Exception(window.Message.Text);
                if (args[2] == "edit")
                {
                    window.VerifyPdfEdit();
                    frame.Continue = false;
                    return;
                }
                using var output = File.Create("obj/pdf-preview.png");
                await window.Viewer.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, output);
                Console.WriteLine(window.Viewer.CoreWebView2.DocumentTitle);
                frame.Continue = false;
            }
            catch (Exception ex) { Console.Error.WriteLine(ex); result = 1; frame.Continue = false; }
        };
        window.Show();
        Dispatcher.PushFrame(frame);
        if (result == 0) window.Close();
        return result;
    }
}

public partial class PdfWorkspace
{
    internal void VerifyPdfEdit()
    {
        EditText(this, new RoutedEventArgs());
        Turn(new System.Windows.Controls.Button { Tag = "1" }, new RoutedEventArgs());
        Sheet.UpdateLayout();
        var hit = Sheet.Children.OfType<System.Windows.Controls.Button>().First();
        hit.RaiseEvent(new RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
        _field!.Text = "Chapter 2";
        ApplyEdit(this, new RoutedEventArgs());
        if (!_edited || _field != null) throw new Exception("Editing failed");
        _path = Path.GetFullPath("obj/edited-test.afterword");
        if (!Save()) throw new Exception("Save failed");
        PdfProject.Read(File.ReadAllText(_path)).Export("obj/edited-test.pdf");
        Console.WriteLine("Edited and reopened page 2");
    }
}
#endif
