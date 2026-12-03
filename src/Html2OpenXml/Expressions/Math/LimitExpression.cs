/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Upper or lower limit <c>munder</c>, <c>mover</c>, or <c>munderover</c>.
/// </summary>
sealed class LimitExpression(IElement node) : MathNodeExpression
{
    private static readonly HashSet<char> HorizontalGroupChars =
        ['⏞', '⏟', '⏠', '⏡', '⏜', '⏝'];


    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        if (node.ChildElementCount < 2)
            yield break;

        var tag = node.TagName;
        var isUnder = tag.Is("MUNDER");
        var isOver = tag.Is("MOVER");
        var isUnderOver = tag.Is("MUNDEROVER") && node.ChildElementCount >= 3;

        if (!isUnder && !isOver && !isUnderOver)
            yield break;

        // Basic operators (∑, ∏, ∫, etc.) -> m:nary
        if (TryGetNaryOperator(node.Children[0], out var opChar))
        {
            IElement? sub = isUnder || isUnderOver ? node.Children[1] : null;
            IElement? sup = isOver ? node.Children[1] : (isUnderOver ? node.Children[2] : null);

            yield return CreateNary(context, opChar, sub, sup, isSubSupLocation: false);
            yield break;
        }

        // Upper and lower limits (ex: lim_{x->0}, annoted arrows, accents)
        var baseElements = BuildChild(context, node.Children[0]);

        if (isOver || isUnder)
        {
            // use GroupChar to stretch the horizontal brackets/braces (overbrace, underbrace, etc.)
            var charText = node.Children[1].TextContent?.Trim();
            if (charText?.Length == 1 && HorizontalGroupChars.Contains(charText[0]))
            {
                yield return new mth.GroupChar(
                    new mth.GroupCharProperties(
                        new mth.AccentChar { Val = charText },
                        new mth.Position { Val = isOver ? mth.VerticalJustificationValues.Top : mth.VerticalJustificationValues.Bottom },
                        new mth.VerticalJustification { Val = isOver ? mth.VerticalJustificationValues.Bottom : mth.VerticalJustificationValues.Top }
                    ),
                    new mth.Base(baseElements)
                );
                yield break;
            }
        }

        if (isUnder)
        {
            yield return new mth.LimitLower(
                new mth.Base(baseElements),
                new mth.Limit(BuildChild(context, node.Children[1]))
            );
        }
        else if (isOver && node.GetAttribute("accent").Is("true"))
        {
            var accentChar = node.Children[1].TextContent?.Trim();
            if (!string.IsNullOrEmpty(accentChar))
            {
                yield return new mth.Accent(
                    new mth.AccentProperties(new mth.AccentChar { Val = accentChar }),
                    new mth.Base(baseElements)
                );
            }
        }
        else if (isOver)
        {
            yield return new mth.LimitUpper(
                new mth.Base(baseElements),
                new mth.Limit(BuildChild(context, node.Children[1]))
            );
        }
        else // isUnderOver : limit with both under and over expression
        {
            yield return new mth.LimitUpper(
                new mth.Base(new mth.LimitLower(
                    new mth.Base(baseElements),
                    new mth.Limit(BuildChild(context, node.Children[1]))
                )),
                new mth.Limit(BuildChild(context, node.Children[2]))
            );
        }
    }
}