/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Collections;

namespace HtmlToOpenXml;

/// <summary>
/// Collection which contains the remaining row span per column.
/// </summary>
sealed class RowSpanCollection : IEnumerable<KeyValuePair<int, RowSpanCollection.CellSpan>>
{
    public readonly record struct CellSpan(int RowSpan, int Colspan);


    /// <summary>Hold the remaining row span value per column index</summary>
    private readonly SortedDictionary<int, CellSpan> spans = [];

    /// <summary>
    /// Register a new row span.
    /// </summary>
    /// <param name="index">The index of the column</param>
    /// <param name="rowSpan">Indicates for how many rows the data cell spans or extends</param>
    /// <param name="columnSpan">Whether the row span must be carried on the next columns</param>
    public void Add(int index, int rowSpan, int columnSpan = 1)
    {
        if (rowSpan == 0) rowSpan = int.MaxValue;
        else rowSpan--;

        spans.Add(index, new CellSpan(rowSpan, Math.Max(1, columnSpan)));
    }

    /// <summary>
    /// Carry the rown span to the next row.
    /// </summary>
    public int Decrement(int columnIndex)
    {
        if (!spans.TryGetValue(columnIndex, out var val))
            return 1;

        if (val.RowSpan <= 1) spans.Remove(columnIndex);
        else spans[columnIndex] = new CellSpan(val.RowSpan - 1, val.Colspan);
        return val.Colspan;
    }

    /// <summary>
    /// Reconciliate the carried row span from previous rows with the current spans.
    /// </summary>
    public void CarryForward(IEnumerable<KeyValuePair<int, CellSpan>> other)
    {
        foreach (var span in other)
            spans.Add(span.Key, span.Value);
    }

    /// <summary>
    /// Checks whether a column is occupied by a row span carried from a previous row.
    /// </summary>
    public bool Contains(int columnIndex) => spans.ContainsKey(columnIndex);

    public IEnumerator<KeyValuePair<int, CellSpan>> GetEnumerator()
    {
        return spans.GetEnumerator();
    }

    IEnumerator IEnumerable.GetEnumerator()
    {
        return this.GetEnumerator();
    }

    /// <summary>
    /// Iterate through the column indexes of carried row span.
    /// </summary>
    public IReadOnlyCollection<int> Columns => spans.Keys;
}