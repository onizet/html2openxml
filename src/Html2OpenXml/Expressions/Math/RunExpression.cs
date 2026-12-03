/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Repreesents a textual expression.
/// </summary>
sealed class RunExpression(IElement node,
    bool isMathIdentifier = false, bool preserveWhitespace = false) : MathNodeExpression
{
    private const string MathFontName = "Cambria Math";


    public override IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context)
    {
        var text = node.TextContent ?? string.Empty;
        if (!preserveWhitespace) text = text.Trim();

        var run = new mth.Run(
            new wp.RunProperties (
                new wp.RunFonts { Ascii = MathFontName, HighAnsi = MathFontName, ComplexScript = MathFontName }
            )
        );

        // With OMML, single-character identifier are rendered using the default mathematical italic style.
        // Multi-character identifiers (e.g.: "sin") as well as numbers and operators should be marked
        // as Plain to avoid unintended italicization.
        if (!isMathIdentifier || text.Length > 1)
        {
            run.MathRunProperties = new(
                new mth.Style { Val = mth.StyleValues.Plain });
        }

        // defensive check to prevent output of an empty run
        run.AppendChild(new mth.Text(text.Length == 0? " " : text) {
            Space = preserveWhitespace? SpaceProcessingModeValues.Preserve : SpaceProcessingModeValues.Default
        });

        if (node.HasAttributes())
        {
            var localStyle = new StyledGroupExpression(node);
            localStyle.ComposeStyles();
            localStyle.CascadeStyles(run);
        }

        return [run];
    }

    /// <summary>
    /// Create a Run and preserve any whitespaces.
    /// </summary>
    public static mth.Run CreatePreservedSpaceRun(string spacedText)
    {
        return new mth.Run(
            new mth.RunProperties(
                new mth.Style { Val = mth.StyleValues.Plain }
            ),
            new wp.RunProperties(
                new wp.RunFonts { Ascii = MathFontName, HighAnsi = MathFontName, ComplexScript = MathFontName }),
            new mth.Text(spacedText) { Space = SpaceProcessingModeValues.Preserve }
        );
    }
}