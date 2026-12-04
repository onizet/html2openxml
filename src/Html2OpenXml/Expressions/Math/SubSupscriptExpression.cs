/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Attaches both a subscript and a superscript, together, to an expression <c>msubsup</c>.
/// </summary>
sealed class SubSupscriptExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        if (node.ChildElementCount < 3)
            return [];

        var children = node.Children;
        if (children.Length >= 3 && TryGetNaryOperator(children[0], out var opChar))
        {
            return [CreateNary(context, opChar, children[1], children[2], isSubSupLocation: true)];
        }

        return [new mth.SubSuperscript(
            new mth.Base(BuildChild(context, node.Children[0])),
            new mth.SubArgument(BuildChild(context, node.Children[1])),
            new mth.SuperArgument(BuildChild(context, node.Children[2]))
        )];
    }
}