/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Provides extension methods for managing page layouts and page breaks using <see cref="HtmlConverter"/>.
/// </summary>
/// <example>
/// <code>
/// converter.AddPage(PageOrientation.Landscape);
/// </code>
/// </example>
public static class PageExtensions
{
    /// <summary>
    /// Starts a new page in the document using the specified paper size and orientation.
    ///
    /// <para>
    /// The new page is created as a separate Word section, allowing the
    /// page size and orientation to differ from the surrounding content.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="orientation">The orientation of the new page.</param>
    /// <param name="paperSize">The paper size of the new page.</param>
    public static void AddPage(this HtmlConverter converter, PageOrientation orientation, PaperSize paperSize = PaperSize.A4)
        => AddPage(converter, new PageSetup {
            Orientation = orientation, PaperSize = paperSize });

    /// <summary>
    /// Starts a new page in the document using the specified paper size and orientation.
    ///
    /// <para>
    /// The new page is created as a separate Word section, allowing the
    /// page size and orientation to differ from the surrounding content.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="pageSetup">The page size, orientation, and margins to apply to the new page.</param>
    public static void AddPage(this HtmlConverter converter, PageSetup pageSetup)
    {
        var body = WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart);
        var sectionProperties = body.GetLastChild<SectionProperties>();
        var pageSize = sectionProperties?.GetFirstChild<PageSize>();

        if (sectionProperties is null)
        {
            converter.AddPageBreak();
            body.AppendChild(WordDocumentFactory.CreateSectionProperties(pageSetup));
            return;
        }

        var (w, h) = GetPageDimensions(pageSetup.PaperSize);
        if (pageSetup.Orientation == PageOrientation.Landscape)
            (w, h) = (h, w);

        bool layoutChanged = pageSize?.Width?.Value != w || pageSize?.Height?.Value != h ||
            (pageSetup.Margins?.MarginEquals(sectionProperties.GetFirstChild<PageMargin>()) == false);
        if (layoutChanged)
        {
            // detach from parent
            sectionProperties!.Remove();

            body.AppendChild(new Paragraph(
                new ParagraphProperties(sectionProperties),
                new Run(
                   new LastRenderedPageBreak())));

            body.AppendChild(sectionProperties.CloneSectionProperties(pageSetup));
        }
        else
        {
            if (sectionProperties!.PreviousSibling() is Paragraph lastPara)
            {
                lastPara.AppendChild(new Run(
                    new Break { Type = BreakValues.Page }));
            }
            else
            {
                body.AppendChild(new Paragraph(
                    new Run(
                        new Break { Type = BreakValues.Page })));
            }
        }
    }

    /// <summary>
    /// Inserts a page break immediately before the specified element.
    ///
    /// <para>
    /// When <paramref name="element"/> is <see langword="null"/>, the page break
    /// is inserted at the beginning of the document.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="element">The element that should be preceded by a page break.</param>
    public static void AddPageBreakBefore(this HtmlConverter converter, OpenXmlElement? element)
    {
        var pageBreak = new Paragraph(
            new Run(
                new Break { Type = BreakValues.Page }),
            new Run(
                new LastRenderedPageBreak()
            )
        );
        var body = WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart);
        if (element is null)
            body.InsertOrMove(pageBreak, DocumentPosition.DocumentStart);
        else
            body.InsertBefore(pageBreak, element);
    }

    /// <summary>
    /// Inserts a page break immediately after the specified element.
    ///
    /// <para>
    /// When <paramref name="element"/> is <see langword="null"/>, the page break
    /// is inserted at the end of the document.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="element">
    /// The element that should be followed by a page break.
    /// </param>
    public static void AddPageBreakAfter(this HtmlConverter converter, OpenXmlElement? element)
    {
        var pageBreak = new Paragraph(
            new Run(
                new Break { Type = BreakValues.Page })
        );
        var body = WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart);
        if (element is null)
            body.InsertOrMove(pageBreak, DocumentPosition.DocumentEnd);
        else
            body.InsertAfter(pageBreak, element);
    }

    /// <summary>
    /// Inserts a page break immediately after the specified element.
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    public static void AddPageBreak(this HtmlConverter converter)
    {
        var pageBreak = new Paragraph(
            new Run(
                new Break { Type = BreakValues.Page })
        );

        var body = WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart);
        var sectionProperties = body.GetLastChild<SectionProperties>();
        body.InsertBefore(pageBreak, sectionProperties);
    }

    internal static (uint Width, uint Height) GetPageDimensions(PaperSize paperSize)
    {
        return paperSize switch {
            PaperSize.A6 => (5953, 8391),
            PaperSize.A5 => (8391, 11906),
            PaperSize.A4 => (11906, 16838),//1440 / 708 h/f
            PaperSize.A3 => (16838, 23811),

            PaperSize.B6 => (7087, 9978),
            PaperSize.B5 => (9978, 14173),
            PaperSize.B4 => (14173, 20013),
            PaperSize.B3 => (20013, 28346),

            PaperSize.Letter => (12240, 15840),
            PaperSize.Legal => (12240, 20160),

            _ => throw new ArgumentOutOfRangeException(nameof(paperSize))
        };
    }
}