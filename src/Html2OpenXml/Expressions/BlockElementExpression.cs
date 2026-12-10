/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Expressions;

/// <summary>
/// Process the parsing of block contents (like <c>p</c>, <c>span</c>, <c>heading</c>).
/// A block-level element always starts on a new line, and the browsers automatically add some space (a margin) before and after the element.
/// </summary>
class BlockElementExpression: PhrasingElementExpression
{
    const string InColumnLayoutContextKey = "inside-column-layout";
    // 100% A4 page width expressed in Pct
    internal const string FullPageWidthPct = "5000";
    private readonly OpenXmlLeafElement[]? defaultStyleProperties;
    protected readonly ParagraphProperties paraProperties = new();
    protected TableProperties? tableProperties;
    // some style attributes, such as borders or bgcolor, will convert this node to a framed container
    protected bool mustRenderAsFrame;
    private HtmlBorder styleBorder;


    public BlockElementExpression(IHtmlElement node, OpenXmlLeafElement? styleProperty) : base(node)
    {
        if (styleProperty is not null)
            defaultStyleProperties = [styleProperty];
    }
    public BlockElementExpression(IHtmlElement node, params OpenXmlLeafElement[]? styleProperty) : base(node)
    {
        defaultStyleProperties = styleProperty;
    }

    /// <inheritdoc/>
    public override IEnumerable<OpenXmlElement> Interpret (ParsingContext context)
    {
        SectionProperties? multiColumnSection = null;
        var childElements = new List<OpenXmlElement>();

        // OpenXml do not support nested column-count. If this happen, we just ignore.
        // This property bag capture whether an active column count exists.
        // Feature restricted to body, not header/footer.
        if (context.HostingPart is MainDocumentPart &&
            context.Properties<bool?>(InColumnLayoutContextKey) != true &&
            styleAttributes["column-count"].TryParseByte(NumberStyles.Integer, out var columnCount) &&
            columnCount > 1)
        {
            var gap = styleAttributes.GetUnit("column-gap");

            var (startBoundary, endSection) = WordDocumentFactory.CreateMultiColumnSection(context.MainPart,
                columnCount, gap.IsFixed? gap.ValueInTwips : null);

            childElements.Add(startBoundary);
            multiColumnSection = endSection;

            context.Properties(InColumnLayoutContextKey, true);
        }

        childElements.AddRange(base.Interpret(context));

        if (multiColumnSection != null)
        {
            // ensure this section ends with a paragraph which will hold the multi-column section properties
            if (childElements.LastOrDefault() is not Paragraph paragraph)
                childElements.Add(paragraph = new Paragraph());

            paragraph.ParagraphProperties ??= new();
            paragraph.ParagraphProperties.SectionProperties = multiColumnSection;
            context.Properties(InColumnLayoutContextKey, false);
        }

        var bookmarkTarget = node.GetAttribute("data-bookmark");
        if (bookmarkTarget is not null)
        {
            var bookmarkId = IncrementBookmarkId(context).ToString(CultureInfo.InvariantCulture);
            var p = childElements.First();
            // need to be inserted after pPr to avoid schema warning
            p.InsertAfter(new BookmarkStart() { Id = bookmarkId, Name = bookmarkTarget }, p.GetFirstChild<ParagraphProperties>());
            p.AppendChild(new BookmarkEnd() { Id = bookmarkId });
        }

        if (!mustRenderAsFrame)
            return childElements;

        var paragraphs = childElements.OfType<Paragraph>().ToList();
        if (paragraphs.Count == 0) return childElements;

        // if we have only 1 paragraph, just inline the styles
        if (paragraphs.Count == 1)
        {
            var p = paragraphs[0];

            if (!styleBorder.IsEmpty && p.ParagraphProperties?.ParagraphBorders is null)
            {
                p.ParagraphProperties ??= new();
                p.ParagraphProperties!.ParagraphBorders = new ParagraphBorders {
                    LeftBorder = Converter.ToBorder<LeftBorder>(styleBorder.Left),
                    RightBorder = Converter.ToBorder<RightBorder>(styleBorder.Right),
                    TopBorder = Converter.ToBorder<TopBorder>(styleBorder.Top),
                    BottomBorder = Converter.ToBorder<BottomBorder>(styleBorder.Bottom)
                };
            }

            return childElements;
        }

        // if we have 2+ paragraphs, we will embed them inside a stylised table
        return [CreateFrame(childElements)];
    }

    protected override IEnumerable<OpenXmlElement> Interpret (
        ParsingContext context, IEnumerable<AngleSharp.Dom.INode> childNodes)
    {
        return ComposeChildren(context, childNodes, paraProperties,
            prefixRuns: CreateBreakBeforeRuns(context),
            suffixRuns: CreateBreakAfterRuns(context));
    }

    public override void CascadeStyles(OpenXmlElement element)
    {
        base.CascadeStyles(element);
        if (!paraProperties.HasChildren)
            return;

        if (element is Paragraph paragraph)
        {
            paragraph.ParagraphProperties ??= new ParagraphProperties();

            var knownTags = new HashSet<string>();
            foreach (var prop in paragraph.ParagraphProperties)
            {
                if (!knownTags.Contains(prop.LocalName))
                    knownTags.Add(prop.LocalName);
            }

            foreach (var prop in paraProperties)
            {
                if (!knownTags.Contains(prop.LocalName))
                    paragraph.ParagraphProperties.AddChild(prop.CloneNode(true));
            }
        }
        else if (tableProperties != null && element is wp.Table table)
        {
            var props = table.GetFirstChild<TableProperties>();
            if (props is null)
                return;

            var knownTags = new HashSet<string>();
            foreach (var prop in props)
            {
                knownTags.Add(prop.LocalName);
            }

            foreach (var prop in tableProperties)
            {
                if (!knownTags.Contains(prop.LocalName))
                    props.AddChild(prop.CloneNode(true));
            }
        }
    }

    /// <inheritdoc/>
    protected override void ComposeStyles (ParsingContext context)
    {
        base.ComposeStyles(context);

        if (defaultStyleProperties != null)
        {
            foreach (var prop in defaultStyleProperties)
                paraProperties.AddChild(prop.CloneNode(true));
        }

        if (node.Language != null && node.Language != node.Owner!.Body!.Language)
        {
            var ci = Converter.ToLanguage(node.Language);
            if (ci != null)
            {
                bool rtl = ci.TextInfo.IsRightToLeft;

                var lang = new Languages() { Val = ci.TwoLetterISOLanguageName };
                if (rtl) lang.Bidi = ci.Name;

                paraProperties.ParagraphMarkRunProperties = new ParagraphMarkRunProperties(lang);
                paraProperties.BiDi = new BiDi() { Val = OnOffValue.FromBoolean(rtl) };
            }
        }

        // according to w3c, dir should be used in conjunction with lang. But whatever happens, we'll apply the RTL layout
        var dir = node.GetTextDirection();
        if (dir.HasValue) {
            paraProperties.BiDi = new() {
                Val = OnOffValue.FromBoolean(dir == AngleSharp.Dom.DirectionMode.Rtl)
            };
        }

        if (Converter.TryParseHAlign(styleAttributes["text-align"], out var align)
            || Converter.TryParseHAlign(node.GetAttribute("align").AsSpan(), out align)
            || Converter.TryParseHAlign(styleAttributes["justify-content"], out align))
        {
            paraProperties.Justification = new() { Val = align };
            tableProperties ??= new();
            tableProperties.TableJustification = new() { Val = align.Value.ToTableRowAlignment() };
        }


        styleBorder = styleAttributes.GetBorders();
        if (!styleBorder.IsEmpty)
        {
            mustRenderAsFrame = true;
            runProperties.Border = null;
        }

        foreach (string className in node.ClassList)
        {
            var matchClassName = context.DocumentStyle.GetStyle(className, StyleValues.Paragraph, ignoreCase: true);
            if (matchClassName != null)
            {
                paraProperties.ParagraphStyleId = new ParagraphStyleId() { Val = matchClassName };
                break;
            }
        }

        var margin = styleAttributes.GetMargin();
        Indentation? indentation = null;
        if (!margin.IsEmpty)
        {
            if (margin.Top.IsFixed || margin.Bottom.IsFixed)
            {
                var spacing = new SpacingBetweenLines();
                if (margin.Top.IsFixed) spacing.Before = margin.Top.ValueInDxa.ToString(CultureInfo.InvariantCulture);
                if (margin.Bottom.IsFixed) spacing.After = margin.Bottom.ValueInDxa.ToString(CultureInfo.InvariantCulture);
                paraProperties.SpacingBetweenLines = spacing;
            }
            if (margin.Left.IsFixed || margin.Right.IsFixed)
            {
                indentation = new Indentation();
                if (margin.Left.IsFixed) indentation.Left = margin.Left.ValueInDxa.ToString(CultureInfo.InvariantCulture);
                if (margin.Right.IsFixed) indentation.Right = margin.Right.ValueInDxa.ToString(CultureInfo.InvariantCulture);
                paraProperties.Indentation = indentation;
            }
        }

        // implemented by giorand (feature #13787)
        Unit textIndent = styleAttributes.GetUnit("text-indent");
        if (textIndent.IsValid)
        {
            indentation ??= new Indentation();
            indentation.FirstLine = System.Math.Max(0, textIndent.ValueInDxa).ToString(CultureInfo.InvariantCulture);
            paraProperties.Indentation = indentation;
        }

        // support left and right padding
        var padding = styleAttributes.GetPadding();
        if (!padding.IsEmpty && (padding.Left.IsFixed || padding.Right.IsFixed))
        {
            indentation ??= new Indentation();
            if (padding.Left.Value > 0) indentation.Left = padding.Left.ValueInDxa.ToString(CultureInfo.InvariantCulture);
            if (padding.Right.Value > 0) indentation.Right = padding.Right.ValueInDxa.ToString(CultureInfo.InvariantCulture);

            paraProperties.Indentation = indentation;
        }

        var lineHeight = styleAttributes.GetUnit("line-height");
        if (!lineHeight.IsValid
            && styleAttributes["line-height"].Is("normal"))
        {
            // if `normal` is specified, reset any values
            lineHeight = new Unit(UnitMetric.Unitless, 1);
        }

        if (lineHeight.IsValid)
        {
            if (lineHeight.Metric == UnitMetric.Unitless)
            {
                // auto should be considered as 240ths of a line
                // https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.spacingbetweenlines.line?view=openxml-3.0.1
                paraProperties.SpacingBetweenLines = new() {
                    LineRule = LineSpacingRuleValues.Auto,
                    Line = System.Math.Round(lineHeight.Value * 240).ToString(CultureInfo.InvariantCulture)
                };
            }
            else if (lineHeight.Metric == UnitMetric.Percent)
            {
                // percentage depends on the font size which is hard to determine here
                // let's rely this to "auto" behaviour
                paraProperties.SpacingBetweenLines = new() {
                    LineRule = LineSpacingRuleValues.Auto,
                    Line = System.Math.Round(lineHeight.Value / 100 * 240).ToString(CultureInfo.InvariantCulture)
                };
            }
            else
            {
                // twentieths of a point
                paraProperties.SpacingBetweenLines = new() {
                    LineRule = LineSpacingRuleValues.Exact,
                    Line = System.Math.Round(lineHeight.ValueInPoint * 20).ToString(CultureInfo.InvariantCulture)
                };
            }
        }

        if (runProperties.Shading != null)
            mustRenderAsFrame = true;
    }

    /// <summary>
    /// Interpret all the child nodes and combine them.
    /// </summary>
    /// <param name="context">The child parsing context.</param>
    /// <param name="childNodes">The list of child nodes.</param>
    /// <param name="paragraphProperties">The parent paragraph properties to apply.</param>
    /// <param name="prefixRuns">Prepend runs at the beginning of the processing (optional).</param>
    /// <param name="suffixRuns">Append runs at the end of the processing (optional).</param>
    internal static IEnumerable<OpenXmlElement> ComposeChildren(ParsingContext context, 
        IEnumerable<AngleSharp.Dom.INode> childNodes,
        ParagraphProperties paragraphProperties,
        IEnumerable<OpenXmlElement>? prefixRuns = null,
        IEnumerable<OpenXmlElement>? suffixRuns = null)
    {
        var runs = new List<OpenXmlElement>();
        var flowElements = new List<OpenXmlElement>();

        if (prefixRuns != null)
            runs.AddRange(prefixRuns);

        OpenXmlElement? previousElement = null;
        foreach (var child in childNodes)
        {
            var expression = CreateFromHtmlNode (context.Converter, child);
            if (expression == null) continue;

            foreach (var element in expression.Interpret(context))
            {
                context.CascadeStyles(element);
                if (element is Run || element is Hyperlink || element is mth.OfficeMath)
                {
                    runs.Add(element);
                    continue;
                }
                else if (element is wp.Table && previousElement is wp.Table)
                {
                    // Word merges adjacent tables if no pargraph separates them
                    flowElements.Add(new Paragraph());
                }

                if (runs.Count > 0)
                {
                    flowElements.Add(CreateParagraph(context, runs, paragraphProperties));
                    runs.Clear();
                }

                previousElement = element;
                flowElements.Add(element);
            }
        }

        if (suffixRuns != null)
            runs.AddRange(suffixRuns);

        if (runs.Count > 0)
            flowElements.Add(CreateParagraph(context, runs, paragraphProperties));

        return flowElements;
    }

    /// <summary>
    /// Create a new Paragraph and combine all the runs.
    /// </summary>
    private static Paragraph CreateParagraph(ParsingContext context, List<OpenXmlElement> runs, ParagraphProperties paraProperties)
    {
        Paragraph p = new();
        if (paraProperties.HasChildren)
            p.ParagraphProperties = (ParagraphProperties) paraProperties.CloneNode(true);

        context.CascadeStyles(p);

        p.Append(runs);

        // in Html, if a paragraph is ending with a line break, it is ignored
        if (p.LastChild is Run run && run.LastChild is Break lineBreak && lineBreak.Type == null)
        {
            // is this a standalone <br> inside the block? If so, replace the lineBreak with an empty paragraph
            if (runs.Count == 1) run.Append(new Text());
            if (run.ChildElements.Count == 1) run.Remove();
            else lineBreak.Remove();
        }

        return p;
    }

    /// <summary>
    /// Group all the paragraph inside a framed table.
    /// </summary>
    protected wp.Table CreateFrame(IEnumerable<OpenXmlElement> childElements)
    {
        List<OpenXmlElement> childrens = childElements.ToList();
        if (childrens.LastOrDefault() is not Paragraph)
            childrens.Add(new Paragraph());

        TableCell cell;
        TableProperties tableProperties;
        wp.Table framedTable = new(
            tableProperties = new TableProperties {
                TableWidth = new() {
                    Type = TableWidthUnitValues.Pct,
                    Width = FullPageWidthPct
                }
            },
            new TableGrid(
                new GridColumn() { Width = "9442" }),
            new TableRow(
                cell = new TableCell([.. childrens])
                )
            );

        if (!styleBorder.IsEmpty)
        {
            tableProperties.TableBorders = new TableBorders {
                LeftBorder = Converter.ToBorder<LeftBorder>(styleBorder.Left),
                RightBorder = Converter.ToBorder<RightBorder>(styleBorder.Right),
                TopBorder = Converter.ToBorder<TopBorder>(styleBorder.Top),
                BottomBorder = Converter.ToBorder<BottomBorder>(styleBorder.Bottom)
            };
        }

        if (runProperties.Shading != null)
        {
            cell.TableCellProperties = new() { Shading = (Shading?) runProperties.Shading.Clone() };
        }

        return framedTable;
    }

    /// <summary>
    /// Resolve the next available <see cref="BookmarkStart.Id"/> (they must be unique).
    /// </summary>
    protected static int IncrementBookmarkId(ParsingContext context)
    {
        var bookmarkRef = context.Properties<int?>("bookmarkRef");

        if (!bookmarkRef.HasValue)
        {
            bookmarkRef = 0;
            foreach (var b in context.MainPart.Document!.Body!.Descendants<BookmarkStart>())
            {
                // OpenXml SDK expose the ID as a string value but this is really an integer
                if (b.Id != null && int.TryParse(b.Id.Value, out int id) && id > bookmarkRef)
                    bookmarkRef = id;
            }
        }

        bookmarkRef++;
        context.Properties("bookmarkRef", bookmarkRef);
        return bookmarkRef.Value;
    }

    private IEnumerable<OpenXmlElement> CreateBreakBeforeRuns(ParsingContext context)
    {
        if (styleAttributes.RequiresPageBreakBefore())
        {
            yield return new Run(
                new Break() { Type = BreakValues.Page });

            yield return new Run(
                new LastRenderedPageBreak());
        }
        else if (context.Properties<bool?>(InColumnLayoutContextKey) == true
            && styleAttributes.RequiresColumnBreakBefore())
        {
            yield return new Run(
                new Break() { Type = BreakValues.Column });
        }
    }

    private IEnumerable<OpenXmlElement> CreateBreakAfterRuns(ParsingContext _)
    {
        if (styleAttributes.RequiresPageBreakAfter())
        {
            yield return new Run(
                new Break() { Type = BreakValues.Page });
        }
    }
}
