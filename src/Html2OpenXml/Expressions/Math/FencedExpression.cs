/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Shorthand for adding parenthesis or brackets <c>mfenced</c>.
/// Not official but popular.
/// </summary>
sealed class FencedExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        var open = node.GetAttribute("open") ?? "(";
        var close = node.GetAttribute("close") ?? ")";

        var delimiter = new mth.Delimiter(
            new mth.DelimiterProperties(
                new mth.BeginChar { Val = open },
                new mth.EndChar { Val = close }
            )
        );

        foreach (var child in node.Children)
        {
            delimiter.Append(new mth.Base(
                Build(context, child)));
        }

        yield return delimiter;
    }
}