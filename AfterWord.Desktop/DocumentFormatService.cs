using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml;
using A = DocumentFormat.OpenXml.Drawing;
using PIC = DocumentFormat.OpenXml.Drawing.Pictures;
using WP = DocumentFormat.OpenXml.Drawing.Wordprocessing;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace AfterWord;

internal sealed record ImportedPages(List<string> Text, List<string> Markup);

internal static class DocumentFormatService
{
    private const string FixedPageTextPrefix = "NIGHTTYPE-PAGE-TEXT:";
    public const string FloatingMarkerPrefix = "\u2063";
    private const string LegacyFloatingMarkerPrefix = "\uE000NTFLOAT:";
    private const char FloatingMarkerSuffix = '\u2063';

    public static ImportedPages ImportDocx(string path)
    {
        using var word = WordprocessingDocument.Open(path, false);
        var body = word.MainDocumentPart?.Document?.Body ?? throw new InvalidDataException("This Word file does not contain a document body.");
        var pages = new List<FlowDocument> { new() };
        var fixedPageCount = 0;
        foreach (var element in body.ChildElements)
        {
            if (element is not W.Paragraph source) continue;
            var fixedPageText = source.Descendants<WP.DocProperties>()
                .Select(properties => properties.Description?.Value)
                .FirstOrDefault(description => description?.StartsWith(FixedPageTextPrefix, StringComparison.Ordinal) == true);
            if (fixedPageText is not null)
            {
                if (fixedPageCount > 0 || HasBlocks(pages[^1])) pages.Add(new FlowDocument());
                fixedPageCount++;
                var text = fixedPageText[FixedPageTextPrefix.Length..];
                if (text.Length > 0) pages[^1].Blocks.Add(new Paragraph(new Run(text)) { Margin = new Thickness(0) });
                continue;
            }
            if (source.ParagraphProperties?.PageBreakBefore is not null && HasBlocks(pages[^1])) pages.Add(new FlowDocument());
            var paragraph = new Paragraph { Margin = ReadParagraphMargin(source.ParagraphProperties), TextAlignment = ReadAlignment(source.ParagraphProperties) };
            var didSplit = false;
            foreach (var run in source.Elements<W.Run>())
            {
                var props = run.RunProperties;
                foreach (var child in run.ChildElements)
                {
                    switch (child)
                    {
                        case W.Text text:
                            paragraph.Inlines.Add(CreateRun(text.Text, props));
                            break;
                        case W.TabChar:
                            paragraph.Inlines.Add(new Run("\t"));
                            break;
                        case W.Break br when br.Type?.Value == W.BreakValues.Page:
                            AddParagraphIfVisible(pages[^1], paragraph);
                            pages.Add(new FlowDocument()); paragraph = new Paragraph { Margin = ReadParagraphMargin(source.ParagraphProperties), TextAlignment = ReadAlignment(source.ParagraphProperties) };
                            didSplit = true;
                            break;
                        case W.Break:
                        case W.CarriageReturn:
                            paragraph.Inlines.Add(new LineBreak());
                            break;
                    }
                }
            }
            if (!didSplit || paragraph.Inlines.Count > 0) AddParagraphIfVisible(pages[^1], paragraph);
            if (paragraph.Inlines.Count == 0 && !didSplit) AddParagraphIfVisible(pages[^1], paragraph);
        }
        if (pages.Count == 0) pages.Add(new FlowDocument());
        var markup = pages.Select(SaveDocument).ToList();
        var textPages = pages.Select(ReadDocumentText).ToList();
        for (var i = 0; i < textPages.Count; i++)
            if (textPages[i].Length == 0) { textPages[i] = ""; markup[i] = ""; }
        return new ImportedPages(textPages, markup);
    }

    public static void ExportDocx(string path, Manuscript book, bool keepPageAppearance)
    {
        using var package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var main = package.AddMainDocumentPart();
        var document = new W.Document();
        var body = new W.Body();
        document.Append(body);
        if (keepPageAppearance)
            document.PrependChild(new W.DocumentBackground { Color = ThemeColor(book.PageTheme) });
        if (book.Mode != "Screenplay")
            body.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines { After = "480" }, new W.Justification { Val = W.JustificationValues.Center }),
            new W.Run(new W.RunProperties(new W.Bold(), new W.FontSize { Val = "36" }), new W.Text(book.Title))));

        var chapterNumber = 0;
        foreach (var chapter in book.Chapters)
        {
            if (book.Mode != "Screenplay")
                body.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines { After = "300" }, new W.Justification { Val = W.JustificationValues.Center }),
                new W.Run(new W.RunProperties(new W.Bold(), new W.FontSize { Val = "28" }), new W.Text(chapter.Title))));
            var pages = chapter.Pages is { Count: > 0 } ? chapter.Pages : [chapter.Text ?? ""];
            for (var pageIndex = 0; pageIndex < pages.Count; pageIndex++)
            {
                var flow = MainWindow.ExportFlow(book, chapter.PageMarkup.ElementAtOrDefault(pageIndex) ?? "", pages[pageIndex], pageIndex);
                var paragraphs = flow.Blocks.OfType<Paragraph>().ToList();
                if (paragraphs.Count == 0) paragraphs.Add(new Paragraph());
                for (var p = 0; p < paragraphs.Count; p++)
                {
                    var output = ToOpenXml(paragraphs[p], keepPageAppearance, ThemeInk(book.PageTheme));
                    if (pageIndex > 0 && p == 0) output.ParagraphProperties ??= new W.ParagraphProperties();
                    if (pageIndex > 0 && p == 0) output.ParagraphProperties!.PageBreakBefore = new W.PageBreakBefore();
                    body.Append(output);
                }
            }
            var section = ChapterSection(main, book, chapter.Title, keepPageAppearance);
            if (++chapterNumber == book.Chapters.Count)
                body.Append(section);
            else
            {
                var last = body.Elements<W.Paragraph>().Last();
                last.ParagraphProperties ??= new W.ParagraphProperties();
                last.ParagraphProperties.SectionProperties = section;
            }
        }
        main.Document = document;
        main.Document.Save();
    }

    public static void ExportFixedLayoutDocx(
        string path,
        Manuscript book,
        double pageWidth,
        double pageHeight,
        Func<Chapter, int, int, bool, byte[]> renderPage,
        bool keepPageAppearance)
    {
        using var package = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var main = package.AddMainDocumentPart();
        var document = new W.Document();
        var body = new W.Body();
        document.Append(body);

        var pageNumber = 1;
        foreach (var chapter in book.Chapters)
        {
            var pages = chapter.Pages is { Count: > 0 } ? chapter.Pages : [chapter.Text ?? ""];
            for (var pageIndex = 0; pageIndex < pages.Count; pageIndex++, pageNumber++)
            {
                var imageBytes = renderPage(chapter, pageIndex, pageNumber, keepPageAppearance);
                body.Append(FixedPageParagraph(main, imageBytes, pages[pageIndex], pageNumber, pageWidth, pageHeight));
            }
        }

        body.Append(new W.SectionProperties(
            new W.PageSize { Width = (uint)Math.Round(pageWidth * 15), Height = (uint)Math.Round(pageHeight * 15) },
            new W.PageMargin { Top = 0, Bottom = 0, Left = 0, Right = 0, Header = 0, Footer = 0, Gutter = 0 }));
        main.Document = document;
        main.Document.Save();
    }

    private static W.Paragraph FixedPageParagraph(MainDocumentPart main, byte[] imageBytes, string pageText, int pageNumber, double pageWidth, double pageHeight)
    {
        var imagePart = main.AddImagePart(ImagePartType.Png);
        using (var stream = new MemoryStream(imageBytes)) imagePart.FeedData(stream);
        var relationshipId = main.GetIdOfPart(imagePart);
        var cx = (long)Math.Round(pageWidth * 9525);
        var cy = (long)Math.Round(pageHeight * 9525);
        var drawingName = $"AfterWord page {pageNumber}";
        var description = FixedPageTextPrefix + pageText;

        var picture = new PIC.Picture(
            new PIC.NonVisualPictureProperties(
                new PIC.NonVisualDrawingProperties { Id = (uint)pageNumber, Name = drawingName, Description = description },
                new PIC.NonVisualPictureDrawingProperties(new A.PictureLocks { NoChangeAspect = true })),
            new PIC.BlipFill(new A.Blip { Embed = relationshipId }, new A.Stretch(new A.FillRectangle())),
            new PIC.ShapeProperties(
                new A.Transform2D(new A.Offset { X = 0, Y = 0 }, new A.Extents { Cx = cx, Cy = cy }),
                new A.PresetGeometry(new A.AdjustValueList()) { Preset = A.ShapeTypeValues.Rectangle }));

        var anchor = new WP.Anchor(
            new WP.SimplePosition { X = 0, Y = 0 },
            new WP.HorizontalPosition(new WP.PositionOffset("0")) { RelativeFrom = WP.HorizontalRelativePositionValues.Page },
            new WP.VerticalPosition(new WP.PositionOffset("0")) { RelativeFrom = WP.VerticalRelativePositionValues.Page },
            new WP.Extent { Cx = cx, Cy = cy },
            new WP.EffectExtent { LeftEdge = 0, TopEdge = 0, RightEdge = 0, BottomEdge = 0 },
            new WP.WrapNone(),
            new WP.DocProperties { Id = (uint)pageNumber, Name = drawingName, Description = description },
            new WP.NonVisualGraphicFrameDrawingProperties(new A.GraphicFrameLocks { NoChangeAspect = true }),
            new A.Graphic(new A.GraphicData(picture) { Uri = "http://schemas.openxmlformats.org/drawingml/2006/picture" }))
        {
            DistanceFromTop = 0,
            DistanceFromBottom = 0,
            DistanceFromLeft = 0,
            DistanceFromRight = 0,
            SimplePos = false,
            RelativeHeight = (uint)pageNumber,
            BehindDoc = true,
            Locked = true,
            LayoutInCell = true,
            AllowOverlap = true
        };

        var properties = new W.ParagraphProperties();
        if (pageNumber > 1) properties.PageBreakBefore = new W.PageBreakBefore();
        properties.SpacingBetweenLines = new W.SpacingBetweenLines { Before = "0", After = "0", Line = "1", LineRule = W.LineSpacingRuleValues.Exact };
        properties.Indentation = new W.Indentation { Left = "0", Right = "0" };
        var paragraph = new W.Paragraph(properties);
        paragraph.Append(new W.Run(new W.Drawing(anchor)));
        return paragraph;
    }

    public static FlowDocument RestoreDocument(string markup, string expectedText)
    {
        if (string.IsNullOrWhiteSpace(markup)) return PlainDocument(expectedText);

        var document = PlainDocument(expectedText);
        var box = new RichTextBox { Document = document };
        var isValid = false;
        try
        {
            using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(markup));
            new TextRange(box.Document.ContentStart, box.Document.ContentEnd).Load(stream, DataFormats.Xaml);
            isValid = ReadDocumentText(box.Document).Equals(expectedText, StringComparison.Ordinal);
            document = box.Document;
        }
        catch { }

        // A FlowDocument can belong to only one RichTextBox. Detach it before
        // returning so callers can safely install it in their own editor.
        box.Document = new FlowDocument();
        return isValid ? document : PlainDocument(expectedText);
    }

    public static string SaveDocument(FlowDocument document)
    {
        using var stream = new MemoryStream();
        new TextRange(document.ContentStart, document.ContentEnd).Save(stream, DataFormats.Xaml);
        return System.Text.Encoding.UTF8.GetString(stream.ToArray());
    }

    public static string ReadDocumentText(FlowDocument document)
    {
        var text = new TextRange(document.ContentStart, document.ContentEnd).Text;
        foreach (var figure in FindFloatingFigures(document).Reverse())
        {
            var marker = FindFloatingMarker(figure);
            if (marker is null) continue;
            var figureText = ReadFigureText(figure, marker);
            var duplicateMarker = text.LastIndexOf(marker, StringComparison.Ordinal);
            var originalMarker = text.IndexOf(marker, StringComparison.Ordinal);
            if (duplicateMarker >= 0 && duplicateMarker != originalMarker)
            {
                text = text.Remove(duplicateMarker, marker.Length);
                if (figureText.Length > 0)
                {
                    var duplicateText = text.IndexOf(figureText, duplicateMarker, StringComparison.Ordinal);
                    if (duplicateText >= 0) text = text.Remove(duplicateText, figureText.Length);
                }
            }
            text = text.Replace(marker, figureText, StringComparison.Ordinal);
        }
        return text.TrimEnd('\r', '\n');
    }

    public static IReadOnlyList<Figure> FindFloatingFigures(FlowDocument document) => document.Blocks.OfType<Paragraph>()
        .SelectMany(paragraph => paragraph.Inlines.OfType<Figure>())
        .Where(figure => FindFloatingMarker(figure) is not null)
        .ToList();

    public static string? FindFloatingMarker(Figure figure) => figure.Blocks.OfType<Paragraph>()
        .SelectMany(paragraph => paragraph.Inlines.OfType<Run>())
        .Select(run => run.Text)
        .FirstOrDefault(value =>
            (value.StartsWith(FloatingMarkerPrefix, StringComparison.Ordinal) && value.EndsWith(FloatingMarkerSuffix) && value.Length == 130) ||
            (value.StartsWith(LegacyFloatingMarkerPrefix, StringComparison.Ordinal) && value.EndsWith('\uE001')));

    public static string ReadFigureText(Figure figure, string marker)
    {
        var first = figure.Blocks.FirstBlock;
        var last = figure.Blocks.LastBlock;
        if (first is null || last is null) return "";
        var text = new TextRange(first.ContentStart, last.ContentEnd).Text;
        return text.Replace(marker, "", StringComparison.Ordinal).TrimEnd('\r', '\n');
    }

    public static bool FlattenFloatingParagraphs(FlowDocument document)
    {
        var changed = false;
        foreach (var figure in FindFloatingFigures(document).ToArray())
        {
            var marker = FindFloatingMarker(figure);
            var paragraph = figure.Blocks.OfType<Paragraph>().FirstOrDefault();
            if (marker is null || paragraph is null) continue;

            var placeholder = FindMarkerPlaceholder(document.Blocks, marker);
            var anchor = figure.Parent as Paragraph;
            var targetBlocks = placeholder is null ? GetContainingBlocks(anchor) : GetContainingBlocks(placeholder);
            if (targetBlocks is null) targetBlocks = document.Blocks;
            var insertBefore = placeholder ?? anchor;

            var markerRun = paragraph.Inlines.OfType<Run>().FirstOrDefault(run => run.Text == marker);
            if (markerRun is not null) paragraph.Inlines.Remove(markerRun);
            figure.Blocks.Remove(paragraph);

            if (placeholder is not null)
            {
                var next = placeholder.NextBlock;
                targetBlocks.Remove(placeholder);
                if (next is not null) targetBlocks.InsertBefore(next, paragraph); else targetBlocks.Add(paragraph);
            }
            else if (insertBefore is not null && ReferenceEquals(insertBefore.Parent, targetBlocks))
            {
                targetBlocks.InsertBefore(insertBefore, paragraph);
            }
            else targetBlocks.Add(paragraph);

            if (anchor is not null)
            {
                anchor.Inlines.Remove(figure);
                if (anchor.Inlines.Count == 0 && GetContainingBlocks(anchor) is { } anchorBlocks)
                    anchorBlocks.Remove(anchor);
            }
            changed = true;
        }
        return changed;
    }

    private static Paragraph? FindMarkerPlaceholder(BlockCollection blocks, string marker)
    {
        foreach (var block in blocks)
        {
            if (block is Paragraph paragraph)
            {
                if (!paragraph.Inlines.OfType<Figure>().Any() && paragraph.Inlines.OfType<Run>().Any(run => run.Text == marker))
                    return paragraph;
            }
            else if (block is Section section)
            {
                var nested = FindMarkerPlaceholder(section.Blocks, marker);
                if (nested is not null) return nested;
            }
            else if (block is List list)
            {
                foreach (var item in list.ListItems)
                {
                    var nested = FindMarkerPlaceholder(item.Blocks, marker);
                    if (nested is not null) return nested;
                }
            }
            else if (block is Table table)
            {
                foreach (var row in table.RowGroups.SelectMany(group => group.Rows))
                    foreach (var cell in row.Cells)
                    {
                        var nested = FindMarkerPlaceholder(cell.Blocks, marker);
                        if (nested is not null) return nested;
                    }
            }
        }
        return null;
    }

    private static BlockCollection? GetContainingBlocks(Paragraph? paragraph) => paragraph?.Parent switch
    {
        FlowDocument document => document.Blocks,
        Section section => section.Blocks,
        ListItem listItem => listItem.Blocks,
        TableCell tableCell => tableCell.Blocks,
        _ => null
    };

    private static FlowDocument PlainDocument(string text) => new(new Paragraph(new Run(text)) { Margin = new Thickness(0) });

    private static bool HasBlocks(FlowDocument document) => document.Blocks.Any(block => block is Paragraph p && p.Inlines.Count > 0);

    private static void AddParagraphIfVisible(FlowDocument doc, Paragraph paragraph)
    {
        if (paragraph.Inlines.Count > 0 || !HasBlocks(doc)) doc.Blocks.Add(paragraph);
    }

    private static Run CreateRun(string text, W.RunProperties? properties)
    {
        var run = new Run(text);
        if (properties?.RunFonts?.Ascii?.Value is string family) run.FontFamily = new FontFamily(family);
        if (int.TryParse(properties?.FontSize?.Val?.Value, out var halfPoints)) run.FontSize = Math.Clamp(halfPoints / 2d, 8, 48);
        run.FontWeight = properties?.Bold is null ? FontWeights.Normal : FontWeights.Bold;
        run.FontStyle = properties?.Italic is null ? FontStyles.Normal : FontStyles.Italic;
        if (properties?.Color?.Val?.Value is string hex && hex.Length == 6)
        {
            try { run.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#" + hex)); } catch { }
        }
        if (properties?.Underline is not null) run.TextDecorations = TextDecorations.Underline;
        return run;
    }

    private static Thickness ReadParagraphMargin(W.ParagraphProperties? properties)
    {
        static double Convert(string? value) => double.TryParse(value, out var twips) ? twips / 15d : 0;
        var indent = properties?.Indentation;
        return new Thickness(Convert(indent?.Left?.Value), Convert(properties?.SpacingBetweenLines?.Before?.Value), Convert(indent?.Right?.Value), Convert(properties?.SpacingBetweenLines?.After?.Value));
    }

    private static TextAlignment ReadAlignment(W.ParagraphProperties? properties) => properties?.Justification?.Val?.InnerText switch
    {
        "center" => TextAlignment.Center,
        "right" or "end" => TextAlignment.Right,
        "both" => TextAlignment.Justify,
        _ => TextAlignment.Left
    };

    private static W.Paragraph ToOpenXml(Paragraph source, bool keepPageAppearance, string themeInk)
    {
        var output = new W.Paragraph();
        var props = new W.ParagraphProperties();
        if (source.Margin.Top != 0 || source.Margin.Bottom != 0)
            props.SpacingBetweenLines = new W.SpacingBetweenLines { Before = Twips(source.Margin.Top), After = Twips(source.Margin.Bottom) };
        if (source.Margin.Left != 0 || source.Margin.Right != 0)
            props.Indentation = new W.Indentation { Left = Twips(source.Margin.Left), Right = Twips(source.Margin.Right) };
        if (source.TextAlignment != TextAlignment.Left)
            props.Justification = new W.Justification { Val = source.TextAlignment switch { TextAlignment.Center => W.JustificationValues.Center, TextAlignment.Right => W.JustificationValues.Right, TextAlignment.Justify => W.JustificationValues.Both, _ => W.JustificationValues.Left } };
        output.Append(props);
        foreach (var inline in source.Inlines)
        {
            if (inline is LineBreak) { output.Append(new W.Run(new W.Break())); continue; }
            if (inline is not Run run) continue;
            var runProps = new W.RunProperties();
            runProps.RunFonts = new W.RunFonts { Ascii = run.FontFamily.Source, HighAnsi = run.FontFamily.Source };
            runProps.FontSize = new W.FontSize { Val = Math.Clamp((int)Math.Round(run.FontSize * 2), 16, 96).ToString() };
            if (run.FontWeight >= FontWeights.SemiBold) runProps.Bold = new W.Bold();
            if (run.FontStyle == FontStyles.Italic) runProps.Italic = new W.Italic();
            if (run.TextDecorations?.Count > 0) runProps.Underline = new W.Underline { Val = W.UnderlineValues.Single };
            if (keepPageAppearance) runProps.Color = new W.Color { Val = themeInk };
            var openRun = new W.Run(); openRun.Append(runProps);
            var lines = run.Text.Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0) openRun.Append(new W.Break());
                if (lines[i].Length > 0) openRun.Append(new W.Text(lines[i]) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve });
            }
            output.Append(openRun);
        }
        return output;
    }

    private static string Twips(double dip) => Math.Max(0, (int)Math.Round(dip * 15)).ToString();

    private static W.SectionProperties ChapterSection(MainDocumentPart main, Manuscript book, string chapterTitle, bool keepAppearance)
    {
        var headerPart = main.AddNewPart<HeaderPart>();
        var footerPart = main.AddNewPart<FooterPart>();
        var themeInk = ThemeInk(book.PageTheme);
        headerPart.Header = new W.Header(HeaderParagraph(book.HeaderText, book.PageNumberPlacement, "Header", book, chapterTitle, keepAppearance, themeInk));
        footerPart.Footer = new W.Footer(HeaderParagraph(book.FooterText, book.PageNumberPlacement, "Footer", book, chapterTitle, keepAppearance, themeInk));
        headerPart.Header.Save(); footerPart.Footer.Save();
        return new W.SectionProperties(
            new W.HeaderReference { Type = W.HeaderFooterValues.Default, Id = main.GetIdOfPart(headerPart) },
            new W.FooterReference { Type = W.HeaderFooterValues.Default, Id = main.GetIdOfPart(footerPart) },
            new W.PageSize { Width = (uint)(book.PaperSize == "Letter" ? 12240 : 11906), Height = (uint)(book.PaperSize == "Letter" ? 15840 : 16838) },
            new W.PageMargin { Top = 930, Bottom = 870, Left = 1260, Right = 1260, Header = 360, Footer = 360, Gutter = 0 });
    }

    private static W.Paragraph HeaderParagraph(string template, string placement, string band, Manuscript book, string chapter, bool keepAppearance, string themeInk)
    {
        var paragraph = new W.Paragraph();
        var sameBand = placement.StartsWith(band, StringComparison.OrdinalIgnoreCase);
        var slot = placement.EndsWith("left", StringComparison.OrdinalIgnoreCase) ? "left"
            : placement.EndsWith("center", StringComparison.OrdinalIgnoreCase) ? "center" : "right";
        var props = new W.ParagraphProperties();
        if (sameBand) props.Tabs = new W.Tabs(
            new W.TabStop { Val = W.TabStopValues.Center, Position = 4680 },
            new W.TabStop { Val = W.TabStopValues.Right, Position = 9360 });
        paragraph.Append(props);
        var containsPage = template.Contains("{page}", StringComparison.OrdinalIgnoreCase);
        if (sameBand && slot == "left" && !containsPage) AppendPageField(paragraph, keepAppearance, themeInk);
        AppendTemplate(paragraph, template, book, chapter, keepAppearance, themeInk);
        if (sameBand && slot != "left" && !containsPage)
        {
            paragraph.Append(new W.Run(new W.TabChar()));
            AppendPageField(paragraph, keepAppearance, themeInk);
        }
        return paragraph;
    }

    private static void AppendTemplate(W.Paragraph paragraph, string template, Manuscript book, string chapter, bool keepAppearance, string themeInk)
    {
        var expanded = template.Replace("{chapter}", chapter, StringComparison.OrdinalIgnoreCase)
            .Replace("{document}", book.Title, StringComparison.OrdinalIgnoreCase);
        var pieces = expanded.Split("{page}", StringSplitOptions.None);
        for (var i = 0; i < pieces.Length; i++)
        {
            if (pieces[i].Length > 0) paragraph.Append(HeaderRun(pieces[i], keepAppearance, themeInk));
            if (i < pieces.Length - 1) AppendPageField(paragraph, keepAppearance, themeInk);
        }
    }

    private static W.Run HeaderRun(string text, bool keepAppearance, string themeInk)
    {
        var run = new W.Run();
        var props = new W.RunProperties();
        props.FontSize = new W.FontSize { Val = "18" };
        if (keepAppearance) props.Color = new W.Color { Val = themeInk };
        run.Append(props); run.Append(new W.Text(text) { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve });
        return run;
    }

    private static void AppendPageField(W.Paragraph paragraph, bool keepAppearance, string themeInk)
    {
        var run = new W.Run(); var props = new W.RunProperties { FontSize = new W.FontSize { Val = "18" } };
        if (keepAppearance) props.Color = new W.Color { Val = themeInk };
        run.Append(props); run.Append(new W.FieldChar { FieldCharType = W.FieldCharValues.Begin });
        run.Append(new W.FieldCode(" PAGE ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve });
        run.Append(new W.FieldChar { FieldCharType = W.FieldCharValues.Separate });
        run.Append(new W.Text("1")); run.Append(new W.FieldChar { FieldCharType = W.FieldCharValues.End });
        paragraph.Append(run);
    }

    private static string ThemeColor(string theme) => theme switch { "White" => "FFFFFF", "Aged paper" => "E8D9BF", _ => "1A1B1D" };
    private static string ThemeInk(string theme) => theme switch { "White" => "222324", "Aged paper" => "372B1D", _ => "D1D3D5" };
}
