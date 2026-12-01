/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Represent some spacing <c>mspace</c>.
/// </summary>
sealed class SpaceExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        var spaceText = ConvertMathSpaceToUnicode(node.GetAttribute("width"));
        if (string.IsNullOrEmpty(spaceText))
            return [];

        return [RunExpression.CreatePreservedSpaceRun(spaceText)];
    }

    public static string ConvertMathSpaceToUnicode(ReadOnlySpan<char> span)
    {
        if (span.IsEmpty)
            return string.Empty;

        // legacy MathML keyword
        if (span.Equals("veryverythinmathspace", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("verythinmathspace", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("thinmathspace", StringComparison.OrdinalIgnoreCase))
        {
            return "\u2009"; // Thin space (~0.167em)
        }

        if (span.Equals("mediummathspace", StringComparison.OrdinalIgnoreCase))
            return "\u205F"; // Medium mathematical space (~0.222em)

        if (span.Equals("thickmathspace", StringComparison.OrdinalIgnoreCase))
            return "\u2004"; // Three-per-em space (~0.333em)

        if (span.Equals("verythickmathspace", StringComparison.OrdinalIgnoreCase) ||
            span.Equals("veryverythickmathspace", StringComparison.OrdinalIgnoreCase))
        {
            return "\u2002"; // En space (0.5em)
        }

        var unit = Unit.Parse(span);
        if (!unit.IsValid || !unit.IsFixed || unit.Value <= 0)
            return string.Empty;

        double emValue = unit.Metric == UnitMetric.EM?
            unit.Value : unit.ValueInPoint / 12.0;

        if (emValue < 0.2) return "\u2009";       // Thin space (\,)
        if (emValue < 0.35) return "\u205F";      // Medium math space (\:)
        if (emValue < 0.75) return "\u2002";      // En space (\enspace)

        // For >= 1em (\quad, \qquad), repeat the quadratin (\u2003)
        int emCount = Max(1, (int) Round(emValue));
        return new string('\u2003', emCount);
    }
}