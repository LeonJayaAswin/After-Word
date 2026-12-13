using System.Globalization;
using System.Windows;
using System.Windows.Documents;
using System.Windows.Media;

namespace Nighttype;

internal sealed class RunningHeaderPaginator : DocumentPaginator
{
    private readonly DocumentPaginator _inner;
    private readonly string _documentTitle;
    private readonly string _chapterTitle;
    private readonly string _header;
    private readonly string _footer;
    private readonly string _placement;

    public RunningHeaderPaginator(DocumentPaginator inner, string documentTitle, string chapterTitle, string header, string footer, string placement)
    {
        _inner = inner; _documentTitle = documentTitle; _chapterTitle = chapterTitle;
        _header = header; _footer = footer; _placement = placement;
    }

    public override bool IsPageCountValid => _inner.IsPageCountValid;
    public override int PageCount => _inner.PageCount;
    public override Size PageSize { get => _inner.PageSize; set => _inner.PageSize = value; }
    public override IDocumentPaginatorSource Source => _inner.Source;

    public override DocumentPage GetPage(int pageNumber)
    {
        var page = _inner.GetPage(pageNumber);
        if (page == DocumentPage.Missing) return page;
        var container = new ContainerVisual();
        container.Children.Add(page.Visual);
        var overlay = new DrawingVisual();
        using (var dc = overlay.RenderOpen())
        {
            var number = (pageNumber + 1).ToString(CultureInfo.InvariantCulture);
            var inHeader = _placement.StartsWith("Header", StringComparison.OrdinalIgnoreCase);
            var slot = _placement.EndsWith("left", StringComparison.OrdinalIgnoreCase) ? 0
                : _placement.EndsWith("center", StringComparison.OrdinalIgnoreCase) ? 1 : 2;
            var headerText = Resolve(_header, number);
            var footerText = Resolve(_footer, number);
            if (!string.IsNullOrWhiteSpace(headerText)) DrawBandText(dc, headerText, 32, page.Size.Width, slot == 0 && inHeader ? 2 : 0);
            if (!string.IsNullOrWhiteSpace(footerText)) DrawBandText(dc, footerText, page.Size.Height - 42, page.Size.Width, slot == 0 && !inHeader ? 2 : 0);
            DrawBandText(dc, number, inHeader ? 32 : page.Size.Height - 42, page.Size.Width, slot);
        }
        container.Children.Add(overlay);
        return new DocumentPage(container, page.Size, page.BleedBox, page.ContentBox);
    }

    private string Resolve(string template, string number) => template
        .Replace("{chapter}", _chapterTitle, StringComparison.OrdinalIgnoreCase)
        .Replace("{document}", _documentTitle, StringComparison.OrdinalIgnoreCase)
        .Replace("{page}", number, StringComparison.OrdinalIgnoreCase);

    private static void DrawBandText(DrawingContext dc, string text, double y, double width, int slot)
    {
        if (string.IsNullOrWhiteSpace(text)) return;
        var formatted = new FormattedText(text, CultureInfo.CurrentCulture, FlowDirection.LeftToRight,
            new Typeface("Consolas"), 9, Brushes.Black, 1.0);
        var x = slot switch { 1 => Math.Max(36, (width - formatted.Width) / 2), 2 => Math.Max(36, width - formatted.Width - 54), _ => 54 };
        dc.DrawText(formatted, new Point(x, y));
    }
}
