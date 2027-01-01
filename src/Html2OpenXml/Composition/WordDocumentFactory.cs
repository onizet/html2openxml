/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Provides helper methods for creating Word documents configured for use with <see cref="HtmlConverter"/>.
///
/// <para>
/// This factory simplifies the creation of new DOCX documents by configuring the required
/// OpenXML package structure, document parts, and page settings.
/// The generated documents can be used directly with <see cref="HtmlConverter"/> to convert HTML content into WordProcessingML.
/// </para>
///
/// </summary>
/// <example>
/// Basic quick start:
///
/// <code>
/// await using var generatedDocument = new MemoryStream();
/// using var package = WordDocumentFactory.Create(generatedDocument, PageOrientation.Portrait);
/// HtmlConverter converter = new(package);
/// await converter.ParseBody(html);
/// </code>
/// </example>
public static class WordDocumentFactory
{
    const string SectionBoundaryMarker = nameof(SectionBoundaryMarker);

    /// <summary>
    /// Create a new Word document on the specified stream and configures its page settings.
    ///
    /// <para>
    ///The created document contains the minimum required OpenXML structure, including a main document part
    /// and an empty body. The returned document can be passed directly to <see cref="HtmlConverter"/> or
    /// further customised using the Open XML SDK.
    /// </para>
    /// </summary>
    /// <param name="stream">The destination stream that will receive the generated DOCX package
    /// The stream must be writable.</param>
    /// <param name="orientation">The page orientation to apply to the document.</param>
    /// <param name="paperSize">The paper size of the first page.</param>
    /// <exception cref="ArgumentNullException">Thrown when "stream" is null reference.</exception>
    /// <exception cref="IOException">Thrown when "stream" is not opened with Write access.</exception>
    public static WordprocessingDocument Create(Stream stream,
        PageOrientation orientation = PageOrientation.Portrait, PaperSize paperSize = PaperSize.A4)
        => Create(stream, new PageSetup { Orientation = orientation, PaperSize = paperSize });

    /// <summary>
    /// Create a new Word document on the specified stream and configures its page settings.
    ///
    /// <para>
    ///The created document contains the minimum required OpenXML structure, including a main document part
    /// and an empty body. The returned document can be passed directly to <see cref="HtmlConverter"/> or
    /// further customised using the Open XML SDK.
    /// </para>
    /// </summary>
    /// <param name="stream">The destination stream that will receive the generated DOCX package
    /// The stream must be writable.</param>
    /// <param name="pageSetup">The page size, orientation, and margins to apply to the initial document section.</param>
    /// <exception cref="ArgumentNullException">Thrown when "stream" is null reference.</exception>
    /// <exception cref="IOException">Thrown when "stream" is not opened with Write access.</exception>
    public static WordprocessingDocument Create(Stream stream, PageSetup pageSetup)
    {
        var package = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document);

        var mainPart = GetOrCreateMainDocumentPart(package);
        var sectionProperties = CreateSectionProperties(pageSetup);
        mainPart.Document!.Body!.AppendChild(sectionProperties);
        return package;
    }

    // Internal document infrastructure

    /// <summary>
    /// Gets the main document part associated with the document, creating it when it does not already exist.
    /// </summary>
    internal static MainDocumentPart GetOrCreateMainDocumentPart(WordprocessingDocument package)
    {
        var mainPart = package.MainDocumentPart;
        if (mainPart is null)
        {
            mainPart = package.AddMainDocumentPart();
            new Document(new Body()).Save(mainPart);
        }

        return mainPart;
    }

    /// <summary>
    /// Gets the document body part associated with the document, creating it when it does not already exist.
    /// </summary>
    internal static Body GetOrCreateDocumentBody(MainDocumentPart mainPart)
    {
        if (mainPart.Document == null)
            new Document(new Body()).Save(mainPart);
        else if (mainPart.Document.Body == null)
            mainPart.Document.Body = new Body();

        return mainPart.Document!.Body!;
    }

    // Internal section management

    internal static SectionProperties GetOrCreateSectionProperties(MainDocumentPart mainPart,
        PageOrientation orientation = PageOrientation.Portrait, PaperSize paperSize = PaperSize.A4)
    {
        var body = GetOrCreateDocumentBody(mainPart);
        var sectionProperties = body.GetLastChild<SectionProperties>();
        if (sectionProperties is null)
        {
            body.AppendChild(sectionProperties = CreateSectionProperties(new PageSetup {
                Orientation = orientation, PaperSize = paperSize }));
        }

        return sectionProperties;
    }

    /// <summary>
    /// Generate the required OpenXml element for handling page orientation.
    /// </summary>
    internal static SectionProperties CreateSectionProperties(PageSetup pageSetup)
    {
        var (width, height) = PageExtensions.GetPageDimensions(pageSetup.PaperSize);
        PageSize pageSize = new() { Width = width, Height = height };

        if (pageSetup.Orientation == PageOrientation.Landscape)
            pageSize.FlipPage();

        var margins = pageSetup.Margins is null?
            CreateDefaultMargins() : (PageMargin) pageSetup.Margins.CloneNode(true);

        return new SectionProperties (
            pageSize,
            margins,
            new Columns() { Space = "708" },
            new DocGrid() { LinePitch = 360 }
        );
    }

    private static PageMargin CreateDefaultMargins () => new() {
        Top = 1440, Right = (UInt32Value) 1440U, Bottom = 1440, Left = (UInt32Value) 1440U,
        Header = (UInt32Value) 708U, Footer = (UInt32Value) 708U, Gutter = (UInt32Value) 0U
    };

    /// <summary>
    /// Copy a SectionProperties (reuse margings, gutter etc) but change the page size and orientation.
    /// </summary>
    internal static SectionProperties CloneSectionProperties(this SectionProperties sectionProperties, PageSetup pageSetup)
    {
        var (width, height) = PageExtensions.GetPageDimensions(pageSetup.PaperSize);
        PageSize pageSize = new() { Width = width, Height = height };

        if (pageSetup.Orientation == PageOrientation.Landscape)
            pageSize.FlipPage();

        sectionProperties = (SectionProperties) sectionProperties.CloneNode(true);
        var existingPageSize = sectionProperties.GetFirstChild<PageSize>();
        if (existingPageSize is null)
            sectionProperties.AddChild(pageSize);
        else
            sectionProperties.ReplaceChild(pageSize, existingPageSize);

        if (pageSetup.Margins != null)
        {
            var margins = (PageMargin) pageSetup.Margins.CloneNode(true);
            var existingMargins = sectionProperties.GetFirstChild<PageMargin>();
            if (existingMargins is null)
                sectionProperties.AddChild(margins);
            else
                sectionProperties.ReplaceChild(margins, existingMargins);
        }

        return sectionProperties;
    }

    /// <summary>
    /// Creates a section configured for multi-column layout and marks the current document
    /// section as continuous so that the column layout automatically ends when the generated section finishes.
    /// </summary>
    internal static (Paragraph, SectionProperties) CreateMultiColumnSection(MainDocumentPart mainPart, short columnCount = 1, long? columnGap = null)
    {
        var currentSection = GetOrCreateSectionProperties(mainPart);

        // end the preceding section before entering the column layout
        var startBoundary = new Paragraph(
            new ParagraphProperties(
                currentSection.CloneNode(true),
                new DivId { Val = SectionBoundaryMarker }
            )
        );

        // ensure the following section starts continously
        var sectionType = currentSection.GetFirstChild<SectionType>();
        if (sectionType is null)
            currentSection.AddChild(sectionType = new SectionType());
        sectionType.Val = SectionMarkValues.Continuous;

        // configure the multi-column section
        var endSection = (SectionProperties) currentSection.CloneNode(true);
        var cols = endSection.GetOrAddFirstChild<Columns>();
        cols.ColumnCount = Min(columnCount, (short) 12);
        cols.EqualWidth = true;

        if (columnGap is >= 0)
        {
            cols.Space = columnGap.Value.ToString("d", CultureInfo.InvariantCulture);
        }

        return (startBoundary, endSection);
    }

    /// <summary>
    /// Merges synthetic section-boundary paragraphs into preceding paragraphs
    /// when possible, removing their temporary markers.
    /// </summary>
    internal static void NormalizeSectionBoundaries(IList<OpenXmlElement> elements)
    {
        for (int i = elements.Count - 1; i >= 0; i--)
        {
            if (elements[i] is not Paragraph paragraph ||
                paragraph.ParagraphProperties?.DivId?.Val != SectionBoundaryMarker)
                continue;

            // Remove the temporary marker.
            paragraph.ParagraphProperties.DivId.Remove();

            if (i == 0 ||
                elements[i - 1] is not Paragraph previous ||
                previous.ParagraphProperties?.SectionProperties is not null)
                continue;

            var section = paragraph.ParagraphProperties.SectionProperties;
            if (section is null)
                continue;

            previous.ParagraphProperties ??= new();
            section.Remove(); // detach from its parent
            previous.ParagraphProperties.SectionProperties = section;

            elements.RemoveAt(i);
        }
    }
}
