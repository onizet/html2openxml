/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// References some extra padding of enclosed content <c>mpadded</c>.
/// </summary>
sealed class PaddedExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        var leftSpace = SpaceExpression.ConvertMathSpaceToUnicode(node.GetAttribute("lspace"));
        if (!string.IsNullOrEmpty(leftSpace))
        {
            yield return RunExpression.CreatePreservedSpaceRun(leftSpace);
        }

        // proceed with enclosed content
        foreach (var child in BuildChildren(context, node.Children))
        {
            yield return child;
        }

        // If 'width' starts with '+' (e.g., width="+0.5em"), we will add the difference to the right side
        var width = node.GetAttribute("width")?.Trim();
        if (!string.IsNullOrEmpty(width) && width[0] == '+')
        {
            var rightSpace = SpaceExpression.ConvertMathSpaceToUnicode(width);
            if (!string.IsNullOrEmpty(rightSpace))
            {
                yield return RunExpression.CreatePreservedSpaceRun(rightSpace);
            }
        }
    }
}