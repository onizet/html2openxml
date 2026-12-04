/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace HtmlToOpenXml;

/// <summary>
/// Provides access to document-level services and state during the interpretation of an HTML node.
///
/// <para>
/// This interface intentionally exposes only the information required by custom node processors and
/// shoud not be considered a complete representation of the parser state.
/// </para>
/// </summary>
public interface IHtmlNodeContext
{
    /// <summary>
    /// Gets the main document part of the Word document being generated.
    /// </summary>
    MainDocumentPart MainPart { get; }

    /// <summary>
    /// Gets the document style services used for the current conversion.
    /// </summary>
    WordDocumentStyle DocumentStyle { get; }

    /// <summary>
    /// Applies all styles currently inherited from the surrounding HTML context to the specified OpenXml element.
    ///
    /// <para>
    /// Custom node processors can use this method to ensure that generated OpenXml elements participate
    /// in the same style inheritance rules as elements produced by the built-in HtmlToOpenXml processors.
    /// </para>
    /// </summary>
    /// <param name="element">The OpenXml element that should receive the inherited styles.</param>
    void CascadeStyles(OpenXmlElement element);

    /// <summary>
    /// Creates a new isolated child context by capturing the current global state.
    /// Styles encountered here are contained and will not propagate context changes upwards to parent nodes.
    /// </summary>
    IHtmlNodeContext CreateChild();

    /// <summary>
    /// Gets the maximum width for the content, expressed in EMUs unit.
    /// </summary>
    long GetAvailableContentWidthInEmus();

    /// <summary>
    /// Gets the maximum height for the content, expressed in EMUs unit.
    /// </summary>
    long GetAvailableContentHeightInEmus();
}
