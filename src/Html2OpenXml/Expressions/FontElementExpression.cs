/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using AngleSharp.Html.Dom;

namespace HtmlToOpenXml.Expressions;

/// <summary>
/// Process the parsing of a <c>font</c> element.
/// </summary>
sealed class FontElementExpression(IHtmlElement node) : PhrasingElementExpression(node)
{
    protected override void ComposeStyles(ParsingContext context)
    {
        base.ComposeStyles(context);

        string? attrValue = node.GetAttribute("size");
        if (!string.IsNullOrEmpty(attrValue))
        {
            if (Converter.TryParseFontSize(attrValue.AsSpan(), out var fontSize)
                && fontSize.IsFixed)
            {
                runProperties.FontSize = new() { 
                    Val = System.Math.Round(fontSize.ValueInPoint * 2).ToString(CultureInfo.InvariantCulture) };
            }
        }

        attrValue = node.GetAttribute("face");
        if (!string.IsNullOrEmpty(attrValue))
        {
            // Set HightAnsi. Bug fixed by xjpmauricio on github.com/onizet/html2openxml/discussions/285439
            // where characters with accents where always using fallback font
            runProperties.RunFonts = new() { Ascii = attrValue, HighAnsi = attrValue };
        }
    }
}