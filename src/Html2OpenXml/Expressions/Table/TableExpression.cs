/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Globalization;

namespace HtmlToOpenXml.Expressions.Table;

/// <summary>
/// Process the parsing of <c>table</c> element.
/// </summary>
sealed class TableExpression(IHtmlTableElement node)
    : PhrasingElementExpression(node), IStyleProvider
{
    /// <summary>MS Word has this hard-limit.</summary>
    internal const int MaxColumns = short.MaxValue;
    private readonly IHtmlTableElement tableNode = node;
    private readonly wp.Table table = new();
    private readonly TableProperties tableProperties = new();
    private TableColumnWidthResolver? widthResolver;
    private IStyleProvider[] colStyleExpressions = [];
    private int colIndex, columnCount;
    private long tableWidth;
    private bool isFixedLayout;


    /// <inheritdoc/>
    public override IEnumerable<OpenXmlElement> Interpret(ParsingContext context)
    {
        ComposeStyles(context);
        TableGrid grid;
        table.AddChild(tableProperties);
        table.AddChild(grid = new TableGrid());

        columnCount = GuessColumnsCount(tableNode);
        if (columnCount == 0)
            return [];

        grid.Append(InterpretGridColumns(context));

        var tableContext = context.CreateChild(this, true);
        foreach (var part in tableNode.AsTablePartEnumerable())
        {
            var expression = new TablePartExpression(part, columnCount);

            foreach (var element in expression.Interpret(tableContext))
            {
                context.CascadeStyles(element);
                table.AppendChild(element);
            }
        }

        var results = new List<OpenXmlElement> { table };

        // Prepend or append the table caption if present
        if (tableNode.Caption != null)
        {
            var captionElements = new TableCaptionExpression(table, tableNode.Caption)
                .Interpret(context);

            if (context.Converter.TableCaptionPosition == CaptionPositionValues.Above)
                results.InsertRange(0, captionElements);
            else
                results.AddRange(captionElements);
        }

        return results;
    }

    /// <summary>
    /// Parse the <c>col</c> tags, defining some column styles.
    /// </summary>
    private List<GridColumn> InterpretGridColumns(ParsingContext context)
    {
        var columns = new List<GridColumn>(columnCount);
        var colStyleExpressions = new List<IStyleProvider>(columnCount);

        var colgroup = tableNode.Children.FirstOrDefault(n => n.LocalName == TagNames.Colgroup);
        // if colgroup tag is not found, maybe the table was misformed and they stand below the root level
        colgroup ??= tableNode;

        // Prefer the <col> if they are specified
        foreach (var col in colgroup.Children
            .Where(n => n.LocalName == TagNames.Col).Cast<IHtmlTableColumnElement>())
        {
            var expression = new TableColExpression(col, tableWidth);
            foreach (var child in expression.Interpret(context).Cast<GridColumn>())
            {
                // columnCount is reliable but <col> could have specified a bigger colSpan
                if (columns.Count >= columnCount)
                    break;

                columns.Add(child);
                colStyleExpressions.Add(expression);
            }
        }

        bool isIncompleteColDefinition = columns.Count < columnCount;
        if (isIncompleteColDefinition)
        {
            // create missing column definition to fill the total expected count
            while (columns.Count < columnCount)
                columns.Add(new GridColumn());
        }

        // missing <col> or any column without an explicit width
        if (isIncompleteColDefinition || columns.Any(c => c.Width is null))
        {
            widthResolver = new TableColumnWidthResolver(columns, tableWidth);

            if (isFixedLayout)
            {
                if (tableNode.Rows.Length > 0)
                    widthResolver.InferFixedWidths(tableNode.Rows[0]);
            }
            else
            {
                widthResolver.InferAutoWidths(tableNode.Rows);
            }

            widthResolver.DistributeRemainingWidths();
            widthResolver.ApplyTo(columns);
        }

        if (colStyleExpressions.Count > 0)
        {
            this.colStyleExpressions = [.. colStyleExpressions];
        }

        return columns;
    }

    public override void CascadeStyles(OpenXmlElement element)
    {
        base.CascadeStyles(element);

        if (element is TableRow)
        {
            colIndex = 0;
            return;
        }

        // cells are processed left-to-right. The current column style is applied
        // before advancing the column index
        if (colIndex < colStyleExpressions.Length)
            colStyleExpressions[colIndex].CascadeStyles(element);

        if (element is TableCell cell)
        {
            int span = cell.TableCellProperties?.GridSpan?.Val?.Value ?? 1;

            if (isFixedLayout)
            {
                cell.TableCellProperties?.TableCellWidth = null;
            }
            else if (widthResolver?.NormalizeCellWidths == true)
            {
                var width = widthResolver.GetCellWidth(colIndex, span);

                if (width.HasValue)
                {
                    cell.TableCellProperties ??= new();
                    cell.TableCellProperties.TableCellWidth = new()
                    {
                        Width = width.Value.ToString(CultureInfo.InvariantCulture),
                        Type = TableWidthUnitValues.Dxa
                    };
                }
            }

            colIndex += span;
        }
    }

    /// <summary>
    /// OpenXml is less tolerant than HTML and expect the precise total number of columns.
    /// </summary>
    private static int GuessColumnsCount(IHtmlTableElement tableNode)
    {
        int columnCount = 0;
        foreach(var part in tableNode.AsTablePartEnumerable())
        {
            var rowNodes = part.Rows;
            var rows = new int[rowNodes.Length];

            for(int i = 0; i < rows.Length; i++)
            {
                foreach (var cell in rowNodes[i].Cells)
                {
                    var colSpan = Max(1, cell.ColumnSpan);
                    var rowSpan = Min(rows.Length - i, cell.RowSpan);
                    for (int r = i; r < i + rowSpan; r++)
                    {
                        rows[r] += colSpan;
                    }
                }
            }

            if (rows.Length > 0)
                columnCount = Max(rows.Max(), columnCount);
        }

        return Min(columnCount, MaxColumns);
    }

    protected override void ComposeStyles (ParsingContext context)
    {
        isFixedLayout = styleAttributes["table-layout"].Is("fixed");
        if (isFixedLayout)
            tableProperties.TableLayout = new TableLayout() { Type = TableLayoutValues.Fixed };

        var width = styleAttributes.GetUnit("width", UnitMetric.Pixel);
        if (!width.IsValid) width = Unit.Parse(tableNode.GetAttribute("width").AsSpan(), UnitMetric.Pixel);
        if (!width.IsValid) width = new Unit(UnitMetric.Percent, 100);

        switch (width.Metric)
        {
            case UnitMetric.Percent:
                tableProperties.TableWidth = new TableWidth
                {
                    Type = TableWidthUnitValues.Pct,
                    Width = (width.Value * 50).ToString(CultureInfo.InvariantCulture)
                };
                tableWidth = context.GetAvailableContentWidth().ValueInDxa;
                break;
            case UnitMetric.Point:
            case UnitMetric.Pixel:
                tableProperties.TableWidth = new() { Type = TableWidthUnitValues.Dxa, 
                    Width = width.ValueInDxa.ToString(CultureInfo.InvariantCulture) };
                tableWidth = width.ValueInDxa;
                break;
            case UnitMetric.Auto:
                tableWidth = context.GetAvailableContentWidth().ValueInDxa;
                tableProperties.TableWidth = new() { Width = "0", Type = TableWidthUnitValues.Auto };
                break;
        }

        // use default Word table style only when the HTML table has no class.
        if (tableNode.ClassList.Length == 0)
        {
            tableProperties.TableStyle = context.DocumentStyle.GetTableStyle(
                context.DocumentStyle.DefaultStyles.TableStyle);
        }
        else
        {
            foreach (string className in tableNode.ClassList)
            {
                var matchClassName = context.DocumentStyle.GetStyle(className, StyleValues.Table, ignoreCase: true);
                if (matchClassName != null)
                {
                    tableProperties.TableStyle = new() { Val = matchClassName };
                    break;
                }
            }
        }

        var dir = tableNode.GetTextDirection();
        if (dir.HasValue)
        {
            tableProperties.BiDiVisual = new() {
                Val = dir == DirectionMode.Rtl? OnOffOnlyValues.On : OnOffOnlyValues.Off
            };
        }

        var isBorderCollapse = styleAttributes["border-collapse"].Is("collapse");
        if (isBorderCollapse)
        {
            tableProperties.TableCellSpacing = new() {
                Type = TableWidthUnitValues.Dxa,
                Width = "0"
            };
        }
        else if (short.TryParse(tableNode.GetAttribute("cellspacing"), out var spacing) && spacing > 0)
        {
            tableProperties.TableCellSpacing = new() {
                Type = TableWidthUnitValues.Dxa,
                Width = new Unit(UnitMetric.Pixel, spacing).ValueInDxa.ToString(CultureInfo.InvariantCulture)
            };
        }

        if (short.TryParse(tableNode.GetAttribute("cellpadding"), out var padding) && padding > 0)
        {
            int paddingDxa = (int) new Unit(UnitMetric.Pixel, padding).ValueInDxa;

            tableProperties.TableCellMarginDefault = new() {
                TableCellLeftMargin = new() { Type = TableWidthValues.Dxa, Width = (short) paddingDxa },
                TableCellRightMargin = new() { Type = TableWidthValues.Dxa, Width = (short) paddingDxa },
                TopMargin = new() { Type = TableWidthUnitValues.Dxa, Width = paddingDxa.ToString(CultureInfo.InvariantCulture) },
                BottomMargin = new() { Type = TableWidthUnitValues.Dxa, Width = paddingDxa.ToString(CultureInfo.InvariantCulture) }
            };
        }

        if (!Converter.TryParseHAlign(tableNode.GetAttribute("align").AsSpan(), out var align)
            && !Converter.TryParseHAlign(styleAttributes["justify-self"], out align))
        {
            var margin = styleAttributes.GetMargin();
            if (margin.Left.Metric == UnitMetric.Auto)
            {
                align = margin.Right.Metric == UnitMetric.Auto?
                    JustificationValues.Center : JustificationValues.Right;
            }
        }

        if (align.HasValue)
            tableProperties.TableJustification = new() { Val = align.Value.ToTableRowAlignment() };

        ComposeBorders(context);
    }

    private void ComposeBorders(ParsingContext context)
    {
        var styleBorder = styleAttributes.GetBorders();
        var tableBorders = new TableBorders();

        if (!styleBorder.IsEmpty)
        {
            tableBorders = new TableBorders {
                TopBorder = Converter.ToBorder<TopBorder>(styleBorder.Top),
                LeftBorder = Converter.ToBorder<LeftBorder>(styleBorder.Left),
                RightBorder = Converter.ToBorder<RightBorder>(styleBorder.Right),
                BottomBorder = Converter.ToBorder<BottomBorder>(styleBorder.Bottom)
            };
        }

        // If the border was explicitly set to 0, we remove the border regardless the Word style in use
        // IHtmlTableElement.Border don't deal with `undefined` value, that's why we use HasAttribute
        if (tableNode.HasAttribute("border") && tableNode.Border == 0)
        {
            tableBorders.TopBorder ??= new TopBorder { Val = BorderValues.None };
            tableBorders.LeftBorder ??= new LeftBorder { Val = BorderValues.None };
            tableBorders.RightBorder ??= new RightBorder { Val = BorderValues.None };
            tableBorders.BottomBorder ??= new BottomBorder { Val = BorderValues.None };
            tableBorders.InsideHorizontalBorder = new() { Val = BorderValues.None };
            tableBorders.InsideVerticalBorder = new() { Val = BorderValues.None };
        }
        else if (tableNode.Border >= 1)
        {
            bool handleBorders = true;
            if (tableProperties.TableStyle != null)
            {
                // check whether the style in use have borders
                var s = context.MainPart.StyleDefinitionsPart?
                    .Styles?.Elements<Style>().FirstOrDefault(e => e.StyleId == tableProperties.TableStyle.Val);
                if (s?.StyleTableProperties?.TableBorders != null) handleBorders = false;
            }

            // If the border has been specified, we display the Table Grid style which display
            // its grid lines. Otherwise the default table style hides the grid lines.
            if (handleBorders)
            {
                uint borderSize = (uint) Round(new Unit(UnitMetric.Pixel, tableNode.Border).ValueInPoint * 8);
                tableBorders.TopBorder ??= new TopBorder { Val = BorderValues.None };
                tableBorders.LeftBorder ??= new LeftBorder { Val = BorderValues.None };
                tableBorders.RightBorder ??= new RightBorder { Val = BorderValues.None };
                tableBorders.BottomBorder ??= new BottomBorder { Val = BorderValues.None };
                tableBorders.InsideHorizontalBorder = new() { Val = BorderValues.Single, Size = borderSize };
                tableBorders.InsideVerticalBorder = new() { Val = BorderValues.Single, Size = borderSize };
            }
        }

        if (tableBorders.ChildElements.Count > 0)
            tableProperties.TableBorders = tableBorders;
    }
}