using DocumentFormat.OpenXml.Wordprocessing;
using NUnit.Framework;

namespace HtmlToOpenXml.Tests.Expressions;

/// <summary>
/// Tests for <c>table</c> with <c>auto</c> layout (default layout behaviour)
/// to assert correct inferrence of column widths.
/// </summary>
[TestFixture]
public class TableAutoTests : HtmlConverterTestBase
{
    [Test(Description = "Infer column widths from cells across all rows")]
    public void AutoLayout_WithCellWidths_ReturnsInferredWidths()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <tr>
                <td>Cell 1</td>
                <td>Cell 2</td>
                <td>Cell 3</td>
            </tr>
            <tr>
                <td style='width:100px'>Cell 1</td>
                <td style='width:200px'>Cell 2</td>
                <td>Cell 3</td>
            </tr>
        </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var table = (Table) elements[0];

        Assert.That(table.TableProperties?.TableLayout?.Type?.Value, Is.Not.EqualTo(TableLayoutValues.Fixed));

        var columns = table.TableGrid!.Elements<GridColumn>();
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["1500", "3000", "7500"]));

        var cells = table.Elements<TableRow>().SelectMany(r => r.Elements<TableCell>());
        Assert.That(cells.Select(c => c.TableCellProperties?.TableCellWidth?.Width?.Value),
            Is.EqualTo(["1500", "3000", "7500", "1500", "3000", "7500"]));
    }

    [Test(Description = "Keep the largest declared width across rows")]
    public void AutoLayout_WithConflictingCellWidths_ReturnsLargestWidth()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <tr>
                <td style='width:100px'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
            <tr>
                <td style='width:200px'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
        </table>");

        var table = (Table) elements[0];
        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["3000", "9000"]));
    }

    [Test(Description = "Preserve explicitly defined col widths")]
    public void AutoLayout_WithColWidth_PreservesExplicitWidth()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <colgroup>
                <col style='width:100px'>
                <col>
            </colgroup>
            <tr>
                <td style='width:200px'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["1500", "10500"]));
    }

    [Test(Description = "Normalize widths when a spanning header precedes explicit cell widths")]
    public void AutoLayout_WithSpanningHeader_NormalizesCellWidths()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <tr>
                <th colspan='2'>
                    LANGUAGES SKILLS<br/>
                    A lot of text repeated many times
                </th>
            </tr>
            <tr>
                <td style='width:150px'>Text</td>
                <td>Text</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["2250", "9750"]));

        var rows = table.Elements<TableRow>().ToArray();

        using (Assert.EnterMultipleScope())
        {
            Assert.That(rows[0].Elements<TableCell>().Single() .TableCellProperties?.TableCellWidth?.Width?.Value, Is.EqualTo("12000"));
            Assert.That(rows[1].Elements<TableCell>().Select(c => c.TableCellProperties?.TableCellWidth?.Width?.Value), Is.EqualTo(["2250", "9750"]));
        }
    }

    [Test(Description = "Leave cell widths to Word when no widths are specified")]
    public void AutoLayout_WithoutExplicitWidths_DoesNotNormalizeCells()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <tr>
                <td>Short</td>
                <td>Some longer content</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        var cells = table.Elements<TableRow>().SelectMany(r => r.Elements<TableCell>());
        Assert.That(cells.Select(c => c.TableCellProperties?.TableCellWidth), Has.All.Null);
    }

    [Test(Description = "Preserve cell widths when explicit widths exceed the available table width")]
    public void AutoLayout_WithWidthsExceedingTable_DoesNotNormalizeCells()
    {
        var elements = converter.Parse(@"<table style='width:200px'>
            <tr>
                <td style='width:150px'>Cell 1</td>
                <td style='width:150px'>Cell 2</td>
                <td>Cell 3</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["2250", "2250", null]));

        var cells = table.Elements<TableRow>().Single().Elements<TableCell>().ToArray();

        using (Assert.EnterMultipleScope())
        {
            Assert.That(cells[0].TableCellProperties?.TableCellWidth?.Width?.Value, Is.EqualTo("2250"));
            Assert.That(cells[1].TableCellProperties?.TableCellWidth?.Width?.Value, Is.EqualTo("2250"));
            Assert.That(cells[2].TableCellProperties?.TableCellWidth, Is.Null);
        }
    }

    [Test(Description = "Fully specified col widths do not trigger cell normalization")]
    public void AutoLayout_WithCompleteColgroup_DoesNotNormalizeCells()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <colgroup>
                <col style='width:100px'>
                <col style='width:200px'>
            </colgroup>
            <tr>
                <td>Cell 1</td>
                <td>Cell 2</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["1500", "3000"]));

        var cells = table.Elements<TableRow>().Single().Elements<TableCell>();
        Assert.That(cells.Select(c => c.TableCellProperties?.TableCellWidth), Has.All.Null);
    }

    [Test(Description = "Infer widths at the correct column positions when rowspans are carried")]
    public void AutoLayout_WithRowspan_InfersCorrectColumnWidths()
    {
        var elements = converter.Parse(@"<table style='width:800px'>
            <tr>
                <td>Cell 1</td>
                <td rowspan='2'>Cell 2</td>
                <td>Cell 3</td>
            </tr>
            <tr>
                <td style='width:100px'>Cell 1</td>
                <td style='width:200px'>Cell 3</td>
            </tr>
        </table>");

        var table = (Table) elements[0];

        Assert.That(table.TableGrid!.Elements<GridColumn>().Select(c => c.Width?.Value), Is.EqualTo(["1500", "7500", "3000"]));
    }
}
