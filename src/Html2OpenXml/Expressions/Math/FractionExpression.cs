/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Fraction such as binomial coefficients and Legendre symbols <c>mfrac</c>.
/// </summary>
sealed class FractionExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        if (node.ChildElementCount < 2)
            return [];

        var fraction = new mth.Fraction(
            new mth.Numerator(Build(context, node.Children[0])),
            new mth.Denominator(Build(context, node.Children[1]))
        );

        // display oblique (e.g.  x/y)
        if (node.GetAttribute("bevelled").Is("true"))
        {
            fraction.FractionProperties = new mth.FractionProperties(
                new mth.FractionType { Val = mth.FractionTypeValues.Skewed }
            );
        }
        // linethickness="0" -> binomial coefficients
        else if (node.GetAttribute("linethickness") == "0")
        {
            fraction.FractionProperties = new mth.FractionProperties(
                new mth.FractionType { Val = mth.FractionTypeValues.NoBar }
            );
        }

        return [fraction];
    }
}