/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Stylised expressions <c>mstyle</c>.
/// </summary>
sealed class MStyleExpression(IElement node) : MathNodeExpression
{
    private readonly MathStyleProvider styleProvider = new(node);


    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        foreach (var child in BuildChildren(context, node.Children).ToList())
        {
            styleProvider.CascadeStyles(child);
            yield return child;
        }
    }
}