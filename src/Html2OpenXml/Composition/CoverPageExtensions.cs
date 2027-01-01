/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Provides extension methods for managing Word document cover pages using <see cref="HtmlConverter"/>.
///
/// <para>
/// Cover pages are generated from HTML and stored as Word content controls.
/// Setting a cover page replaces its existing content, if present.
/// </para>
/// </summary>
/// <example>
/// <code>
/// converter.SetCoverPage("&lt;h1&gt;Annual Report&lt;/h1&gt;");
/// </code>
/// </example>
public static class CoverPageExtensions
{
    const string BuiltInGalleryCoverPageName = "Cover Pages";

    /// <summary>
    /// Returns the document cover page, if one exists.
    /// <para>
    /// The cover page is represented using a Word content control associated with
    /// the built-in Cover Page gallery.
    /// </para>
    /// </summary>
    /// <returns>
    /// The cover page content control, or <see langword="null"/> when the document
    /// does not contain a cover page.
    /// </returns>
    public static SdtBlock? GetCoverPage(this HtmlConverter converter)
        => WordDocumentFactory.GetOrCreateDocumentBody(converter.mainPart).FindNamedSdtBlock(BuiltInGalleryCoverPageName);

    /// <summary>
    /// Returns the document cover page, if one exists.
    /// <para>
    /// The cover page is represented using a Word content control associated with
    /// the built-in Cover Page gallery.
    /// </para>
    /// </summary>
    /// <returns>
    /// The cover page content control, or <see langword="null"/> when the document
    /// does not contain a cover page.
    /// </returns>
    internal static SdtBlock? GetCoverPage(this Body body)
        => body.FindNamedSdtBlock(BuiltInGalleryCoverPageName);

    /// <summary>
    /// Creates or replaces the document cover page.
    /// <para>
    /// The supplied HTML is converted using the current <see cref="HtmlConverter"/> configuration
    /// and stored inside a Word cover page content control.
    /// </para>
    /// <para>
    /// If a cover page already exists, its content is replaced while the existing content control is preserved.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="html">The HTML content to render into the cover page.</param>
    /// <param name="cancellationToken">The cancellation token.</param>
    public static async Task SetCoverPage(this HtmlConverter converter, string html,
        CancellationToken cancellationToken = default)
    {
        var fragment = await converter.LoadDocumentAsync(html, cancellationToken);
        await converter.SetCoverPage(fragment, cancellationToken);
    }

    /// <summary>
    /// Creates or replaces the document cover page.
    /// <para>
    /// The supplied HTML is converted using the current <see cref="HtmlConverter"/> configuration
    /// and stored inside a Word cover page content control.
    /// </para>
    /// <para>
    /// If a cover page already exists, its content is replaced while the existing content control is preserved.
    /// </para>
    /// </summary>
    /// <param name="converter">The converter owning the target document.</param>
    /// <param name="fragment">A parsed HTML fragment to render into the cover page.</param>
    /// <param name="cancellationToken">The cancellation token.</param>
    public static async Task SetCoverPage(this HtmlConverter converter, HtmlFragment fragment,
        CancellationToken cancellationToken = default)
    {
        SdtBlock? coverStdBlock = converter.GetCoverPage();
        if (coverStdBlock is null)
        {
            coverStdBlock = new();
            converter.mainPart.Document!.Body!.InsertAt(coverStdBlock, 0);
        }

        coverStdBlock.SdtProperties ??= new();
        var partObject = coverStdBlock.SdtProperties.GetOrAddFirstChild<SdtContentDocPartObject>();
        partObject.DocPartGallery ??= new() { Val = BuiltInGalleryCoverPageName };
        partObject.DocPartUnique ??= new() { Val = true };
        coverStdBlock.SdtContentBlock?.Remove();

        var elements = await converter.ParseAsync(fragment, cancellationToken);
        var content = new SdtContentBlock();
        content.Append(elements);
        content.Append(new Paragraph(
            new Run(
                new Break() { Type = BreakValues.Page })));

        coverStdBlock.SdtContentBlock = content;
    }
}