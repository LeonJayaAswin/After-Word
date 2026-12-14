using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace Nighttype;

internal sealed record ImportedPages(List<string> Text, List<string> Markup);

internal static class DocumentFormatService
{
    public static ImportedPages ImportDocx(string path)
    {
        using var word = WordprocessingDocument.Open(path, false);
        var body = word.MainDocumentPart?.Document?.Body ?? throw new InvalidDataException("This Word file does not contain a document body.");
        var pages = new List<FlowDocument> { new() };
        foreach (var element in body.ChildElements)
        {
            if (element is not W.Paragraph source) continue;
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
        body.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines { After = "480" }, new W.Justification { Val = W.JustificationValues.Center }),
            new W.Run(new W.RunProperties(new W.Bold(), new W.FontSize { Val = "36" }), new W.Text(book.Title))));

        var chapterNumber = 0;
        foreach (var chapter in book.Chapters)
        {
            if (chapterNumber > 0) body.Append(new W.Paragraph(new W.ParagraphProperties(new W.PageBreakBefore())));
            body.Append(new W.Paragraph(new W.ParagraphProperties(new W.SpacingBetweenLines { After = "300" }, new W.Justification { Val = W.JustificationValues.Center }),
                new W.Run(new W.RunProperties(new W.Bold(), new W.FontSize { Val = "28" }), new W.Text(chapter.Title))));
            var pages = chapter.Pages is { Count: > 0 } ? chapter.Pages : [chapter.Text ?? ""];
            for (var pageIndex = 0; pageIndex < pages.Count; pageIndex++)
            {
                var flow = pageIndex < chapter.PageMarkup.Count ? RestoreDocument(chapter.PageMarkup[pageIndex], pages[pageIndex]) : PlainDocument(pages[pageIndex]);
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
            body.Append(new W.Paragraph(new W.ParagraphProperties(ChapterSection(main, book, chapter.Title, keepPageAppearance))));
            chapterNumber++;
        }
        main.Document = document;
        main.Document.Save();
    }

    public static FlowDocument RestoreDocument(string markup, string expectedText)
    {
        var box = new RichTextBox { Document = PlainDocument(expectedText) };
        if (!string.IsNullOrWhiteSpace(markup))
        {
            try
            {
                using var stream = new MemoryStream(System.Text.Encoding.UTF8.GetBytes(markup));
                new TextRange(box.Document.ContentStart, box.Document.ContentEnd).Load(stream, DataFormats.Xaml);
                if (ReadDocumentText(box.Document).Equals(expectedText, StringComparison.Ordinal)) return box.Document;
            }
            catch { }
        }
        return PlainDocument(expectedText);
    }

    public static string SaveDocument(FlowDocument document)
    {
        using var stream = new MemoryStream();
        new TextRange(document.ContentStart, document.ContentEnd).Save(stream, DataFormats.Xaml);
        return System.Text.Encoding.UTF8.GetString(stream.ToArray());
    }

    public static string ReadDocumentText(FlowDocument document) => new TextRange(document.ContentStart, document.ContentEnd).Text.TrimEnd('\r', '\n');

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
