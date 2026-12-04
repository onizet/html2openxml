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

        if (TryGetNaryOperator(node.Children[0], out var opChar))
            return [CreateNary(context, opChar, null, node.Children[1], isSubSupLocation: true)];

        return [new mth.Superscript(
            new mth.Base(BuildChild(context, node.Children[0])),
            new mth.SuperArgument(BuildChild(context, node.Children[1]))
        )];
    }
}