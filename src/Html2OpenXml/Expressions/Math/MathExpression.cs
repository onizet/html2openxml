/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Represent the <c>math</c> tag element.
/// </summary>
sealed class MathExpression(IElement node) : HtmlDomExpression
{
    public override IEnumerable<OpenXmlElement> Interpret(ParsingContext context)
    {
        if (node is not IElement mathElement)
            return [];

        var oMath = new mth.OfficeMath();
        var mathScopedContext = new CustomNodeExpression.ParsingContextAdapter(
            context.CreateChild(null, isStyleScoped: true));

        foreach (var child in mathElement.Children)
        {
            var expression = MathNodeFactory.Create(child);
            if (expression == null) continue;

            oMath.Append(expression.Build(mathScopedContext));
        }

        var displayAttr = mathElement.GetAttribute("display");
        if (displayAttr.Is("block"))
        {
            // display:block will be inserted like a Paragraph
            return [new wp.Paragraph(new mth.Paragraph(oMath))];
        }

        // display:inline will be inserted in current paragraph as a run
        return [oMath];
    }
}
