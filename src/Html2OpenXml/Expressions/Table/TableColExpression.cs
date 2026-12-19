/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Html.Dom;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using System.Globalization;

namespace HtmlToOpenXml.Expressions.Table;

/// <summary>
/// Process the parsing of a <c>col</c> element.
/// </summary>
sealed class TableColExpression(IHtmlTableColumnElement node, long tableWidth) : TableElementExpressionBase(node)
{
    private readonly IHtmlTableColumnElement colNode = node;
    private double? columnWidthPercent;


    /// <inheritdoc/>
    public override IEnumerable<OpenXmlElement> Interpret(ParsingContext context)
    {
        ComposeStyles(context);

        var column = new GridColumn();
        var width = styleAttributes.GetUnit("width");
        if (!width.IsValid) width = Unit.Parse(colNode.GetAttribute("width"), UnitMetric.Pixel);

        if (width.IsValid)
        {
            column.Width = CreateGridColumnWidthInDxa(width, tableWidth)?.ToString(CultureInfo.InvariantCulture);

            if (width.Metric == UnitMetric.Percent)
            {
                columnWidthPercent = Max(0, Min(100, width.Value));
            }
        }

        if (colNode.Span == 0)
            return [column];

        var elements = new OpenXmlElement[Min(colNode.Span, TableExpression.MaxColumns)];
        elements[0] = column;

        for (int i = 1; i < elements.Length; i++)
            elements[i] = column.CloneNode(true);

        return elements;
    }

    public static long? CreateGridColumnWidthInDxa(Unit width, long tableWidth)
    {
        if (width.IsFixed)
        {
            // This value is specified in twentieths of a point.
            // If this attribute is omitted, then the last saved width of the grid column is assumed to be zero.
            return (long) Round(width.ValueInPoint* 20);
        }
        else if (width.Metric == UnitMetric.Percent)
        {
            var columnWidthPercent = Max(0, Min(100, width.Value));
            return (long) Ceiling(tableWidth / 100d * columnWidthPercent);
        }

        return null;
    }

    public override void CascadeStyles(OpenXmlElement element)
    {
        base.CascadeStyles(element);

        if (element is not TableCell cell)
            return;

        if (columnWidthPercent.HasValue &&
            cell.TableCellProperties?.TableCellWidth is null)
        {
            cell.TableCellProperties!.TableCellWidth = new()
            {
                Type = TableWidthUnitValues.Pct,
                // OpenXml stores percentage widths in fiftieths of a percent
                Width = ((int) (columnWidthPercent.Value * 50)).ToString(CultureInfo.InvariantCulture)
            };
        }
    }
}