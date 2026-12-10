/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml;

/// <summary>
/// Defines a mechanism to cascade style properties onto generated OpenXml elements.
/// </summary>
interface IStyleProvider
{
    /// <summary>
    /// Apply the style properties on the provided element.
    /// </summary>
    public abstract void CascadeStyles(OpenXmlElement element);
}
