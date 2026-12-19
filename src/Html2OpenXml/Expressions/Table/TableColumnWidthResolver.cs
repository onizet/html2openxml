/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Globalization;
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Expressions.Table;

/// <summary>
/// Resolves table column widths from explicit column definitions and cell widths.
/// </summary>
sealed class TableColumnWidthResolver
{
    private readonly long?[] widths;
    private readonly bool[] explicitColumns;
    private readonly long tableWidth;


    public TableColumnWidthResolver(IReadOnlyList<GridColumn> columns, long tableWidth)
    {
        this.tableWidth = tableWidth;

        widths = new long?[columns.Count];
        explicitColumns = new bool[columns.Count];

        for (int i = 0; i < columns.Count; i++)
        {
            if (long.TryParse(columns[i].Width?.Value, out long width))
            {
                widths[i] = width;
                explicitColumns[i] = true;
            }
        }
    }

    public int ColumnCount => widths.Length;

    /// <summary>
    /// Indicates whether cell widths should be aligned with the resolved column widths.
    /// </summary>
    public bool NormalizeCellWidths { get; private set; }

    /// <summary>
    /// Infers column widths from the first row for fixed layout.
    /// </summary>
    public void InferFixedWidths(IHtmlTableRowElement row)
    {
        int columnIndex = 0;

        foreach (var cell in row.Cells)
        {
            if (columnIndex >= ColumnCount)
                break;

            int span = Min(cell.ColumnSpan, ColumnCount - columnIndex);
            var cellWidth = cell.GetStyles().GetUnit("width");
            var cellWidthDxa = TableColExpression.CreateGridColumnWidthInDxa(cellWidth, tableWidth);

            // is this cell width not valid or empty?
            if (!cellWidthDxa.HasValue)
            {
                columnIndex += span;
                continue;
            }

            if (span == 1)
            {
                widths[columnIndex] ??= cellWidthDxa.Value;
            }
            else
            {
                // distribute an explicit defined spanning-cell width across its covered columns
                DistributeWidths(columnIndex, span, cellWidthDxa.Value, out var _);
            }

            columnIndex += span;
        }
    }

    /// <summary>
    /// Infers the largest declared cell width for each column.
    /// </summary>
    public void InferAutoWidths(IEnumerable<IHtmlTableRowElement> rows)
    {
        var carriedRowSpans = new RowSpanCollection();
        foreach (var row in rows)
        {
            int columnIndex = 0;
            var currentRowSpans = new RowSpanCollection();

            foreach (var cell in row.Cells)
            {
                // Skip columns occupied by rowspans from previous rows.
                while (carriedRowSpans.Columns.Contains(columnIndex))
                {
                    var cellSpan = carriedRowSpans.First(s => s.Key == columnIndex).Value;
                    columnIndex += cellSpan.Colspan;
                }

                if (columnIndex >= ColumnCount)
                    break;

                int span = Min(cell.ColumnSpan, ColumnCount - columnIndex);
                if (TableCellExpression.IsValidRowSpan(cell.RowSpan))
                {
                    currentRowSpans.Add(columnIndex, cell.RowSpan, span);
                }

                // Ignore spanning cells when inferring individual column widths.
                // preserve explicit <col> width
                if (span == 1 && !explicitColumns[columnIndex])
                {
                    var cellWidth = cell.GetStyles().GetUnit("width");
                    var cellWidthDxa = TableColExpression.CreateGridColumnWidthInDxa(cellWidth, tableWidth);

                    if (cellWidthDxa.HasValue)
                    {
                        widths[columnIndex] = Max(widths[columnIndex] ?? 0, cellWidthDxa.Value);
                    }
                }

                columnIndex += span;
            }

            // Decrement carried spans even if no cell encountered them.
            foreach (int index in carriedRowSpans.Columns.ToArray())
            {
                carriedRowSpans.Decrement(index);
            }

            currentRowSpans.CarryForward(carriedRowSpans);
            carriedRowSpans = currentRowSpans;
        }
    }

    /// <summary>
    /// Distributes unused table width among unspecified columns.
    /// </summary>
    public void DistributeRemainingWidths()
    {
        // Only normalize when at least one width was already defined.
        NormalizeCellWidths = DistributeWidths(0, widths.Length, tableWidth, out var hasExplicitWidth) && hasExplicitWidth;
    }

    /// <summary>
    /// Distributes the remaining width among unspecified columns, preserving existing widths.
    /// </summary>
    /// <returns>Returns <see langword="false"/> when no distribution is possible.</returns>
    private bool DistributeWidths(int start, int count, long targetWidth, out bool hasExplicitWidth)
    {
        long definedWidth = 0;
        int unspecifiedCount = 0;

        for (int i = start; i < start + count; i++)
        {
            if (widths[i].HasValue)
                definedWidth += widths[i]!.Value;
            else
                unspecifiedCount++;
        }

        hasExplicitWidth = definedWidth > 0;

        // all columns have an explicit width, nothing more to do
        if (unspecifiedCount == 0)
            return false;

        long widthPerColumn = (targetWidth - definedWidth) / unspecifiedCount;

        // specified widths already consume all the available widths.
        // the strategy is to let Word resolve unspecified columns
        if (widthPerColumn <= 0)
            return false;

        for (int i = start; i < start + count; i++)
            widths[i] ??= widthPerColumn;

        return true;
    }

    /// <summary>
    /// Gets the combined width of consecutive columns.
    /// </summary>
    public long? GetCellWidth(int columnIndex, int span)
    {
        if (columnIndex < 0 || span <= 0 || columnIndex + span > ColumnCount)
            return null;

        long width = 0;
        for (int i = columnIndex; i < columnIndex + span; i++)
        {
            if (!widths[i].HasValue)
                return null;

            width += widths[i]!.Value;
        }

        return width;
    }

    /// <summary>
    /// Applies resolved widths to the table grid.
    /// </summary>
    public void ApplyTo(IReadOnlyList<GridColumn> columns)
    {
        for (int i = 0; i < widths.Length; i++)
        {
            if (widths[i].HasValue)
            {
                columns[i].Width = widths[i]!.Value.ToString(CultureInfo.InvariantCulture);
            }
        }
    }
}