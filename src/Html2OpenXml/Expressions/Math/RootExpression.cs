/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Root with base index <c>mroot</c>.
/// </summary>
sealed class RootExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        if (node.ChildElementCount < 2)
            return [];

        return [new mth.Radical(
            new mth.Degree(BuildChild(context, node.Children[1])),
            new mth.Base(BuildChild(context, node.Children[0]))
        )];
    }
}