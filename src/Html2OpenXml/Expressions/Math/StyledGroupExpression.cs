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
/// Stylised group of expressions <c>mstyle</c>.
/// </summary>
sealed class StyledGroupExpression(IElement node) : MathNodeExpression, IStyleProvider
{
    private readonly RunProperties runProperties = new();


    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        ComposeStyles();
        var mathStyleContext = context.CreateChild();

        var runs = new List<OpenXmlElement>();
        foreach (var child in node.ChildNodes)
        {
            var expression = MathNodeFactory.Create(child);
            if (expression == null) continue;

            foreach (var element in expression.Build(mathStyleContext))
            {
                mathStyleContext.CascadeStyles(element);
                runs.Add(element);
            }
        }

        return runs;
    }

    /// <summary>
    /// Prepare the conversion of style attributes of the current Math element to OpenXml equivalent.
    /// </summary>
    internal void ComposeStyles ()
    {
        var styleAttributes = HtmlAttributeCollection.ParseStyle(node.GetAttribute("style"));

        var colorValue = styleAttributes.GetColor("color");
        if (colorValue.IsEmpty)
            colorValue = HtmlColor.Parse(node.GetAttribute("color") ?? node.GetAttribute("mathcolor"));
        if (!colorValue.IsEmpty)
            runProperties.Color = new Color { Val = colorValue.ToHexString() };

        var bgcolor = styleAttributes.GetColor("background-color");
        if (bgcolor.IsEmpty)
            bgcolor = HtmlColor.Parse(node.GetAttribute("background") ?? node.GetAttribute("mathbackground"));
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

        if (fontWeight == FontWeight.Bold || font.Weight == FontWeight.Bolder)
            runProperties.Bold = new Bold();
        else if (fontWeight == FontWeight.Normal)
            runProperties.Bold = new Bold() { Val = false };
    }

    /// <inheritdoc />
    public void CascadeStyles(OpenXmlElement element)
    {
        if (!runProperties.HasChildren || element is not mth.Run run)
            return;

        run.RunProperties ??= new();

        var knownTags = new HashSet<string>();
        foreach (var prop in run.RunProperties)
        {
            knownTags.Add(prop.LocalName);
        }

        // inherit only properties that are not already defined
        foreach (var prop in runProperties)
        {
            if (!knownTags.Contains(prop.LocalName))
                run.RunProperties.AddChild(prop.CloneNode(true));
        }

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