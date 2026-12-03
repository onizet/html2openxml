/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Group of expressions <c>mrow</c> or <c>mphantom</c>.
/// </summary>
sealed class GroupExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        // proceed with enclosed content
        foreach (var child in BuildChildren(context, node.Children))
        {
            yield return child;
        }
    }
}