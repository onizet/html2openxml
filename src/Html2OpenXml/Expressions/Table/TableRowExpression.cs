/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Expressions.Table;

/// <summary>
/// Process the parsing of a <c>tr</c> element which represent a row in a table.
/// </summary>
sealed class TableRowExpression : TableElementExpressionBase
{
    private readonly IHtmlTableRowElement rowNode;
    private readonly TableRowProperties rowProperties = new();
    private readonly int columnCount;
    private readonly RowSpanCollection carriedRowSpans;


    public TableRowExpression(IHtmlTableRowElement node, int columnCount, RowSpanCollection carriedRowSpans)
        : base (node)
    {
        rowNode = node;
        this.columnCount = columnCount;
        this.carriedRowSpans = carriedRowSpans;
    }

    /// <inheritdoc/>
    public override IEnumerable<OpenXmlElement> Interpret (ParsingContext context)
    {
        // skip rows without cells and which don't carry row spans
        if (rowNode.Cells.Length == 0 && !carriedRowSpans.Columns.Any())
            return [];

        ComposeStyles(context);

        var rowContext = context.CreateChild(this);
        var tableRow = new TableRow(rowProperties);
        int colIndex = 0, cellIndex = 0;

        while (colIndex < columnCount)
        {
            // is this column occupied by a carried row span?
            if (carriedRowSpans.Contains(colIndex))
            {
                int colSpan = carriedRowSpans.Decrement(colIndex);

                // RowSpan in html requires to skip the cell declaration on the next row,
                // whilst in OpenXml, the cell must exists with the VerticalMerge=Continue property
                var mergedCell = TableCellExpression.CreateEmpty(
                    new VerticalMerge() { Val = MergedCellValues.Continue }
                );
                if (colSpan > 1)
                    mergedCell.TableCellProperties!.GridSpan = new() { Val = colSpan };

                tableRow.AppendChild(mergedCell);
                colIndex += colSpan;
                continue;
            }

            // if the row is not complete, create empty cells
            if (cellIndex >= rowNode.Cells.Length)
            {
                tableRow.AppendChild(TableCellExpression.CreateEmpty());
                colIndex++;
                continue;
            }

            var cell = rowNode.Cells[cellIndex++];
            var expression = new TableCellExpression(cell);
            foreach (var element in expression.Interpret(rowContext))
            {
                rowContext.CascadeStyles(element);
                tableRow.AppendChild(element);
            }

            if (TableCellExpression.IsValidRowSpan(cell.RowSpan))
            {
                RowSpans.Add(colIndex, cell.RowSpan, cell.ColumnSpan);
            }

            // The space effectively occupied by this cell.
            // AngleSharp normalise the ColSpan (negative or zero become 1)
            colIndex += Min(cell.ColumnSpan, columnCount);
        }

        RowSpans.CarryForward(carriedRowSpans);
        return [tableRow];
    }

    protected override void ComposeStyles(ParsingContext context)
    {
        base.ComposeStyles(context);

        Unit unit = styleAttributes.GetUnit("height", UnitMetric.Pixel);
        if (!unit.IsValid) unit = Unit.Parse(rowNode.GetAttribute("height").AsSpan(), UnitMetric.Pixel);

        switch (unit.Metric)
        {
            case UnitMetric.Point:
                rowProperties.AddChild(new TableRowHeight() { HeightType = HeightRuleValues.AtLeast, Val = (uint) (unit.Value * 20) });
                break;
            case UnitMetric.Pixel:
                rowProperties.AddChild(new TableRowHeight() { HeightType = HeightRuleValues.AtLeast, Val = (uint) unit.ValueInDxa });
                break;
        }
    }

    /// <summary>
    /// The carried row spans.
    /// </summary>
    public RowSpanCollection RowSpans { get; } = [];
}