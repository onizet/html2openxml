/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using AngleSharp.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Centralise CSS style for math nodes.
/// </summary>
sealed class MathStyleProvider : IStyleProvider
{
    private readonly RunProperties runProperties = new();


    public MathStyleProvider(IElement node)
    {
        var styleAttributes = HtmlAttributeCollection.ParseStyle(node.GetAttribute("style"));

        var colorValue = styleAttributes.GetColor("color");
        if (colorValue.IsEmpty)
            colorValue = HtmlColor.Parse(node.GetAttribute("color") ?? node.GetAttribute("mathcolor"), supportHexaLegacy: true);
        if (!colorValue.IsEmpty)
            runProperties.Color = new Color { Val = colorValue.ToHexString() };

        var bgcolor = styleAttributes.GetColor("background-color");
        if (bgcolor.IsEmpty)
            bgcolor = HtmlColor.Parse(node.GetAttribute("background") ?? node.GetAttribute("mathbackground"), supportHexaLegacy: true);
        if (!bgcolor.IsEmpty)
        {
            runProperties.Shading = new Shading {
                Val = ShadingPatternValues.Clear,
                Fill = bgcolor.ToHexString()
            };
        }

        var font = styleAttributes.GetFont();
        Unit fontSize = font.Size;

        if (!fontSize.IsValid)
            fontSize = Unit.Parse(node.GetAttribute("mathsize").AsSpan());
        if (fontSize.IsFixed && fontSize.Value > 0)
            runProperties.FontSize = new FontSize() { Val = Round(fontSize.ValueInPoint * 2).ToString(CultureInfo.InvariantCulture) };

        var fontStyle = font.Style;
        var fontWeight = font.Weight;

        var mathVariant = node.GetAttribute("mathvariant");
        if (mathVariant.Is("bold"))
        {
            fontWeight = FontWeight.Bold;
        }
        else if (mathVariant.Is("italic"))
        {
            fontStyle = FontStyle.Italic;
        }
        if (mathVariant.Is("normal"))
        {
            fontStyle = FontStyle.Normal;
            fontWeight = FontWeight.Normal;
        }


        if (fontStyle == FontStyle.Italic)
            runProperties.Italic = new Italic();
        else if (fontStyle == FontStyle.Normal)
            runProperties.Italic = new Italic() { Val = false };

        if (fontWeight == FontWeight.Bold || fontWeight == FontWeight.Bolder)
            runProperties.Bold = new Bold();
        else if (fontWeight == FontWeight.Normal)
            runProperties.Bold = new Bold() { Val = false };
    }

    /// <inheritdoc />
    public void CascadeStyles(OpenXmlElement element)
    {
        // is there any style to apply?
        if (!runProperties.HasChildren)
            return;

        if (element is mth.Run run)
        {
            CascadeStylesOnRun (run);
        }
        else if (element is mth.Nary nary)
        {
            nary.NaryProperties ??= new();
            var ctrlPr = nary.NaryProperties.GetOrAddFirstChild<mth.ControlProperties>();
            var naryRunProperties = ctrlPr.GetOrAddFirstChild<RunProperties>();
            runProperties.MergeStyles(naryRunProperties);
        }

        foreach (var child in element.ChildElements)
        {
            CascadeStyles (child);
        }
    }

    private void CascadeStylesOnRun(mth.Run run)
    {
        run.RunProperties ??= new();
        runProperties.MergeStyles(run.RunProperties);

        // MS Word works better if both RunStyle and MathRunStyle are set and synchronised.
        run.MathRunProperties ??= new();

        bool isBold = run.RunProperties.Bold != null && (run.RunProperties.Bold.Val?.Value ?? true);

        // set the math style unless there is already one defined
        var style = run.MathRunProperties.GetOrAddFirstChild<mth.Style>();

        bool wasDefaultItalic = style.Val is null ||
            style.Val?.Value == mth.StyleValues.Italic ||
            style.Val?.Value == mth.StyleValues.BoldItalic;

        bool isItalic = run.RunProperties.Italic != null
            ? (run.RunProperties.Italic.Val?.Value ?? true)
            : wasDefaultItalic;

        style.Val = (isBold, isItalic) switch {
            (true, true)   => mth.StyleValues.BoldItalic,
            (true, false)  => mth.StyleValues.Bold,
            (false, true)  => mth.StyleValues.Italic,
            (false, false) => mth.StyleValues.Plain
        };
    }
}