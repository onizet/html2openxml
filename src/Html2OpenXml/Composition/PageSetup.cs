/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Specifies the page size, orientation, and margins for a section of a Word document.
/// </summary>
public sealed class PageSetup
{
    /// <summary>
    /// Gets or sets the paper size.
    /// </summary>
    public PaperSize PaperSize { get; init; } = PaperSize.A4;

    /// <summary>
    /// Gets or sets the page orientation.
    /// </summary>
    public PageOrientation Orientation { get; init; } = PageOrientation.Portrait;

    /// <summary>
    /// Gets or sets the page margins, including header and footer distances.
    /// Values are expressed in twentieths of a point (twips).
    /// </summary>
    public PageMargin? Margins { get; init; }
}