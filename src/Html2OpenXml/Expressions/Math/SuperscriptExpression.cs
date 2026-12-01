/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Superscript <c>msup</c>.
/// </summary>
sealed class SuperscriptExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        if (node.ChildElementCount < 2)
            return [];

        return [new mth.Superscript(
            new mth.Base(Build(context, node.Children[0])),
            new mth.SuperArgument(Build(context, node.Children[1]))
        )];
    }
}