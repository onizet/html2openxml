/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Expressions;

/// <summary>
/// Represents the base processor of an HTML node (text, element, comment, processing instruction).
/// </summary>
abstract class HtmlDomExpression
{
    static readonly Dictionary<string, Func<IElement, HtmlDomExpression>> knownTags = InitKnownTags();
    static readonly HashSet<string> ignoreTags = [with(StringComparer.OrdinalIgnoreCase),
        TagNames.Xml, TagNames.AnnotationXml, TagNames.Button, TagNames.Progress,
        TagNames.Select, TagNames.Input, TagNames.Textarea, TagNames.Meter, TagNames.Applet,
        TagNames.Style, TagNames.NoFrames, TagNames.NoEmbed, TagNames.NoScript,
        TagNames.Script, TagNames.Bgsound, TagNames.Menu, TagNames.MenuItem,
        TagNames.Object, TagNames.Embed, TagNames.Map, TagNames.Area];

    private static Dictionary<string, Func<IElement, HtmlDomExpression>> InitKnownTags()
    {
        // A complete list of HTML tags can be found here: http://www.w3schools.com/tags/default.asp

        return new Dictionary<string, Func<IElement, HtmlDomExpression>>(StringComparer.InvariantCultureIgnoreCase) {
            { TagNames.A, el => new HyperlinkExpression((IHtmlAnchorElement) el) },
            { TagNames.Abbr, el => new AbbreviationExpression((IHtmlElement) el) },
            { "acronym", el => new AbbreviationExpression((IHtmlElement) el) },
            { TagNames.B, el => new PhrasingElementExpression((IHtmlElement) el, new Bold()) },
            { TagNames.Big, el => new PhrasingElementExpression((IHtmlElement) el, new FontSize() {  Val = "36" }) },
            { TagNames.BlockQuote, el => new BlockQuoteExpression((IHtmlElement) el) },
            { TagNames.Br, _ => new LineBreakExpression() },
            { TagNames.Cite, el => new CiteElementExpression((IHtmlElement) el) },
            { TagNames.Code, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Dd, el => new BlockElementExpression((IHtmlElement) el, new Indentation() { FirstLine = "708" }, new SpacingBetweenLines() { After = "0" }) },
            { TagNames.Del, el => new PhrasingElementExpression((IHtmlElement) el, new Strike()) },
            { TagNames.Dfn, el => new AbbreviationExpression((IHtmlElement) el) },
            { TagNames.Em, el => new PhrasingElementExpression((IHtmlElement) el, new Italic()) },
            { TagNames.Figcaption, el => new FigureCaptionExpression((IHtmlElement) el) },
            { TagNames.Font, el => new FontElementExpression((IHtmlElement) el) },
            { TagNames.H1, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.H2, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.H3, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.H4, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.H5, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.H6, el => new HeadingElementExpression((IHtmlElement) el) },
            { TagNames.I, el => new PhrasingElementExpression((IHtmlElement) el, new Italic()) },
            { TagNames.Hr, el => new HorizontalLineExpression((IHtmlElement) el) },
            { TagNames.Img, el => new ImageExpression((IHtmlImageElement) el) },
            { TagNames.Ins, el => new PhrasingElementExpression((IHtmlElement) el, new Underline() { Val = UnderlineValues.Single }) },
            { TagNames.Kbd, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Mark, el => new PhrasingElementExpression((IHtmlElement) el, new Shading { Val = ShadingPatternValues.Clear, Fill = "FFFF00" /* yellow */ }) },
            { TagNames.Math, el => new Math.MathExpression(el) },
            { TagNames.NoBr, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Ol, el => new ListExpression((IHtmlElement) el) },
            { TagNames.Pre, el => new PreElementExpression((IHtmlElement) el) },
            { TagNames.Q, el => new QuoteElementExpression((IHtmlElement) el) },
            { TagNames.Quote, el => new QuoteElementExpression((IHtmlElement) el) },
            { TagNames.Rb, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Rt, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Ruby, el => new BlockElementExpression((IHtmlElement) el) },
            { TagNames.Samp, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Small, el => new PhrasingElementExpression((IHtmlElement) el, new FontSize() { Val = "20" }) },
            { TagNames.Span, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.S, el => new PhrasingElementExpression((IHtmlElement) el, new Strike()) },
            { TagNames.Strike, el => new PhrasingElementExpression((IHtmlElement) el, new Strike()) },
            { TagNames.Strong, el => new PhrasingElementExpression((IHtmlElement) el, new Bold()) },
            { TagNames.Sub, el => new PhrasingElementExpression((IHtmlElement) el, new VerticalTextAlignment() { Val = VerticalPositionValues.Subscript }) },
            { TagNames.Sup, el => new PhrasingElementExpression((IHtmlElement) el, new VerticalTextAlignment() { Val = VerticalPositionValues.Superscript }) },
            { TagNames.Svg, el => new SvgExpression((AngleSharp.Svg.Dom.ISvgSvgElement) el) },
            { TagNames.Table, el => new Table.TableExpression((IHtmlTableElement) el) },
            { TagNames.Time, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.Tt, el => new PhrasingElementExpression((IHtmlElement) el) },
            { TagNames.U, el => new PhrasingElementExpression((IHtmlElement) el, new Underline() { Val = UnderlineValues.Single }) },
            { TagNames.Ul, el => new ListExpression((IHtmlElement) el) },
            { TagNames.Var, el => new PhrasingElementExpression((IHtmlElement) el) }
        };
    }

    /// <summary>
    /// Process the interpretation of the Html node to its Word OpenXml equivalence.
    /// </summary>
    /// <param name="context">The parsing context.</param>
    public abstract IEnumerable<OpenXmlElement> Interpret (ParsingContext context);

    /// <summary>
    /// Create a new interpreter for the given html tag.
    /// </summary>
    public static HtmlDomExpression? CreateFromHtmlNode (HtmlConverter converter, INode node)
    {
        if (node.NodeType == NodeType.Text)
        {
            return new TextExpression(node);
        }

        foreach (var processor in converter.NodeProcessors)
        {
            if (processor.CanProcess(node))
                return new CustomNodeExpression(processor, node);
        }

        if (node.NodeType == NodeType.Element
            && !ignoreTags.Contains(node.NodeName))
        {
            if (knownTags.TryGetValue(node.NodeName, out Func<IElement, HtmlDomExpression>? handler))
                return handler((IElement) node);

            // fallback on the flow element which will cover all the semantic Html5 tags
            return new BlockElementExpression((IHtmlElement) node);
        }

        return null;
    }
}
