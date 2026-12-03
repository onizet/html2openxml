/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Squared roots <c>msqrt</c>.
/// </summary>
sealed class SqrtExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        var childElements = BuildChildren(context, node.Children);

        return [new mth.Radical(
            new mth.RadicalProperties(new mth.HideDegree { Val = mth.BooleanValues.On }),
            new mth.Degree(),
            new mth.Base(childElements)
        )];
    }
}