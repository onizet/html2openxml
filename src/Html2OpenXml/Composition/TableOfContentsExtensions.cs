/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Provides extension methods for managing Word document tables of contents using <see cref="HtmlConverter"/>.
///
/// <para>
/// Tables of contents are generated from document headings and can be refreshed in Microsoft Word to update
/// their page numbers.
/// </para>
/// </summary>
/// <example>
/// <code>
/// converter.SetTableOfContents(maxLevel: 3, caption: "Contents");
/// </code>
/// </example>
public static class TableOfContentsExtensions
{
    const string BuiltInGalleryTOCName = "Table of Contents";

    /// <summary>
    /// Returns the table of contents, if one exists.
    /// <para>
    /// The TOC is represented using a Word content control associated with
    /// the built-in TOC gallery.
    /// </para>
    /// </summary>
    /// <returns>
    /// The TOC content control, or <see langword="null"/> when the document
    /// does not contain a table of contents.
    /// </returns>
    public static SdtBlock? GetTableOfContents(this HtmlConverter converter)
        => WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart).FindNamedSdtBlock(BuiltInGalleryTOCName);

    /// <summary>
    /// Create or updates the document table of contents.
    /// <para>
    /// The table of contents is generated from paragraphs using Word heading styles 
    /// (<c>Heading 1</c> through <c>Heading 9</c>, see also <see cref="HtmlConverter.HtmlStyles"/>)
    /// and represented as a Word content control associated with the built-in TOC gallery.
    /// </para>
    ///
    /// If a table of contents already exists, its content is replaced.
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="maxLevel">The maximum heading level to include in the table of contents. Valid values
    /// are typically between 1 and 9.</param>
    /// <param name="caption">The optional caption displayed above the table of contents.
    /// Specify <see langword="null"/> or an empty string to omit the caption.</param>
    /// <param name="position">The position where the table of contents is inserted or moved.</param>
    /// <returns>The content control representing the table of contents.</returns>
    public static SdtBlock SetTableOfContents(
        this HtmlConverter converter, int maxLevel = 3,
        string caption = "Table Of Contents",
        DocumentPosition position = DocumentPosition.AfterCover)
    {
        var mainPart = converter.mainPart;
        var body = WordDocumentFactory.GetOrCreateDocumentBody(mainPart);
        SdtBlock? tocStdBlock = converter.GetTableOfContents() ?? new();
        body.InsertOrMove(tocStdBlock, position);

        tocStdBlock.SdtProperties ??= new();
        var partObject = tocStdBlock.SdtProperties.GetOrAddFirstChild<SdtContentDocPartObject>();
        partObject.DocPartGallery ??= new() { Val = BuiltInGalleryTOCName };
        partObject.DocPartUnique ??= new() { Val = true };
        tocStdBlock.SdtContentBlock?.Remove();

        // append main caption if provided
        var sdtContent = new SdtContentBlock();
        if (!string.IsNullOrEmpty(caption))
        {
            sdtContent.AppendChild(new Paragraph(
                new ParagraphProperties {
                    ParagraphStyleId = converter.HtmlStyles.GetParagraphStyle(converter.HtmlStyles.DefaultStyles.TOCHeading)
                },
                new Run(
                    new Text(caption))));
        }

        // compose list of headings. Look for styles.xml for any named heading.
        var headingStyleIds = converter.HtmlStyles.CollectHeadingStyles();

        maxLevel = Math.Max(1, Math.Min(9, maxLevel));
        var headings = body.Descendants<Paragraph>()
            .Where(p => p.ParagraphProperties?.ParagraphStyleId?.Val?.Value != null &&
                headingStyleIds.TryGetValue(p.ParagraphProperties.ParagraphStyleId.Val.Value, out var level)
                && level <= maxLevel).ToList();

        var parsingContext = new ParsingContext(converter, mainPart, imageLoader: null!);
        foreach (var heading in headings)
        {
            int level = headingStyleIds[heading.ParagraphProperties!.ParagraphStyleId!.Val!.Value!];

            // create bookmark around the heading as the landing target of the TOC heading links
            string bookmarkId = EncloseHeadingInBookmark(parsingContext, heading);

            var hyperlink = new Hyperlink(
                new Run(
                    new RunProperties(new NoProof()) {
                        RunStyle = converter.HtmlStyles.GetRunStyle(converter.HtmlStyles.DefaultStyles.HyperlinkStyle)
                    },
                    new Text(heading.InnerText)
                ),
                new Run(
                    new RunProperties(
                        new NoProof(),
                        new WebHidden()
                    ),
                    new TabChar(),
                    // we can't reliabily guess the page number where the heading stands.
                    // we will leave the text empty but ready for a manual refresh from Word
                    new FieldChar { FieldCharType = FieldCharValues.Begin },
                    new FieldCode($@" PAGEREF {bookmarkId} \h ") {
                        Space = SpaceProcessingModeValues.Preserve },
                    new FieldChar { FieldCharType = FieldCharValues.Separate },
                    new Text("") { Space = SpaceProcessingModeValues.Preserve },
                    new FieldChar { FieldCharType = FieldCharValues.End }
                )
            ) {
                Anchor = bookmarkId, History = true };

            sdtContent.AppendChild(new Paragraph(
                new ParagraphProperties(
                    new Tabs(
                        new TabStop { Val = TabStopValues.Right, Leader = TabStopLeaderCharValues.Dot, Position = 9016 }
                    )
                ) {
                    ParagraphStyleId = converter.HtmlStyles.GetParagraphStyle($"TOC{level}")
                },
                hyperlink
            ));
        }

        var paragraphs = sdtContent.Elements<Paragraph>();
        int minParagraphCount = string.IsNullOrEmpty(caption)? 0 : 1;
        if (paragraphs.Count() <= minParagraphCount)
            sdtContent.AppendChild(new Paragraph());

        Paragraph toc1 = paragraphs.ElementAt(minParagraphCount);

        // this fieldCode allows Word to auto-refresh the TOC
        toc1.InsertAfter(
            new Run(
                new FieldChar { FieldCharType = FieldCharValues.Begin },
                new FieldCode($@" TOC \o ""1-{maxLevel}"" \h \z \u ") {
                    Space = SpaceProcessingModeValues.Preserve },
                new FieldChar { FieldCharType = FieldCharValues.Separate }
            ),
            toc1.ParagraphProperties
        );
        sdtContent.AppendChild(new Paragraph(
            new Run(
                new FieldChar { FieldCharType = FieldCharValues.End })));

        tocStdBlock.SdtContentBlock = sdtContent;
        return tocStdBlock;
    }

    /// <summary>
    /// Ensures that the specified heading paragraph is enclosed within a bookmark.
    /// If the heading already contains a bookmark, the existing bookmark name is reused.
    /// Otherwise, a new bookmark is generated and inserted around the heading content.
    /// </summary>
    /// <returns>The bookmark name that can referenced by hyperlinks and PAGEREF fields.</returns>
    private static string EncloseHeadingInBookmark(ParsingContext parsingContext, Paragraph heading)
    {
        var bookmark = heading.GetFirstChild<BookmarkStart>();

        if (bookmark is not null)
        {
            if (bookmark.Name?.HasValue == false)
                bookmark.Name = parsingContext.IncrementBookmarkId().ToString(CultureInfo.InvariantCulture);
            return bookmark.Name!.Value!;
        }

        var bookmarkId = parsingContext.IncrementBookmarkId().ToString(CultureInfo.InvariantCulture);
        var bookmarkName = "_Toc" + bookmarkId;
        // need to be inserted after pPr to avoid schema warning
        heading.InsertAfter(new BookmarkStart() { Id = bookmarkId, Name = bookmarkName }, heading.GetFirstChild<ParagraphProperties>());
        heading.AppendChild(new BookmarkEnd() { Id = bookmarkId });

        return bookmarkName;
    }
}