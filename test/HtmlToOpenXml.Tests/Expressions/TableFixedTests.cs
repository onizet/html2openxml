using DocumentFormat.OpenXml.Wordprocessing;
using NUnit.Framework;

namespace HtmlToOpenXml.Tests.Expressions;

/// <summary>
/// Tests for <c>table</c> with <c>fixed</c> layout.
/// </summary>
[TestFixture]
public class TableFixedTests : HtmlConverterTestBase
{
    [Test(Description = "Respect the colgroup widths")]
    public void FixedLayout_WithCol_ReturnsFixedWidth()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
            <colgroup><col width='15%'><col width='85%'></colgroup>
            <tr>
                <td style='width:120px;'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
            </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var table = (Table) elements[0];
        Assert.That(table.TableProperties, Is.Not.Null);

        Assert.That(table.TableProperties.TableLayout?.Type?.Value, Is.EqualTo(TableLayoutValues.Fixed));
        Assert.That(table.TableProperties.TableWidth?.Width?.Value, Is.EqualTo("12000"), "800px = 12000 dxa");

        var columns = table.TableGrid?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["1800", "10200"]), "resp. 15% and 85% of 12,000 dxa");

        var cells = elements[0].GetFirstChild<TableRow>()?.Elements<TableCell>();
        Assert.That(cells, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(cells.Count(), Is.EqualTo(2));
            Assert.That(cells.First().TableCellProperties?.TableCellWidth, Is.Null, "Inline cell style is ignored");
        }
    }

    [Test(Description = "Colgroup doesn't contain the correct number of columns")]
    public void FixedLayout_WithIncompleteCol_ReturnsInferredWidthFromFirstRow()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed'>
            <colgroup><col width='30px'><col width='120px'></colgroup>
            <tr>
                <td style='width:120px;'>Cell 1</td>
                <td>Cell 2</td>
                <td style='width:60px;'>Cell 3</td>
            </tr>
            </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["450", "1800", "900"]));
    }

    [Test(Description = "When no colgroup, consider the first row cells widths")]
    public void FixedLayout_WithNoColstyle_ReturnsWidthFromFirstRow()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed'>
                <tr>
                    <td style='width:120px;'>Cell 1.1</td>
                    <td>Cell 1.2</td>
                </tr>
                <tr>
                    <td style='width:220px;'>Cell 2.1</td>
                    <td>Cell 2.2</td>
                </tr>
            </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["1800", "7226"]));
    }

    [Test]
    public void FixedLayout_WithColumnSpan_ReturnsExpandedColumnWidth()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
            <colgroup>
                <col span='2' style='width:100px'>
                <col>
            </colgroup>
            <tr>
                <td>Cell 1</td>
                <td>Cell 2</td>
                <td>Cell 3</td>
            </tr>
            </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["1500", "1500", "9000"]));
    }

    [Test(Description = "Same logic as FixedLayout_WithColumnSpan_ReturnsExpandedColumnWidth with no <col>")]
    public void FixedLayout_WithCellColspan_ReturnsDistributedWidth()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
                <tr>
                    <td colspan='2' style='width:100px'>Cell 1</td>
                    <td>Cell 2</td>
                </tr>
            </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["750", "750", "10500"]));
    }

    [Test]
    public void FixedLayout_WithCellColspanNoWidth_ReturnsEqualWidths()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
            <tr>
                <td colspan='2'>Header</td>
            </tr>
            <tr>
                <td style='width:150px'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
        </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(columns.Count(), Is.EqualTo(2));
            Assert.That(columns.Select(c => c.Width?.Value), Has.All.EqualTo("6000"), "The 800px is divided equally");
        }
    }

    [Test]
    public void FixedLayout_WithExplicitAndUnspecifiedWidth_ReturnsDistributedWidth()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
            <tr>
                <td style='width:150px'>Cell 1</td>
                <td>Cell 2</td>
            </tr>
        </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(columns.Count(), Is.EqualTo(2));
            Assert.That(columns.ElementAt(0).Width?.Value, Is.EqualTo("2250"));
            Assert.That(columns.ElementAt(1).Width?.Value, Is.EqualTo("9750"), "Will consume all the remaining available width");
        }
    }

    [Test]
    public void FixedLayout_WithExplicitWidth_ExceedTableWidth_ReturnsUnspecifiedColumn()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:200px'>
            <colgroup>
                <col style='width:150px'>
                <col style='width:150px'>
                <col>
            </colgroup>
            <tr>
                <td>Cell 1</td>
                <td>Cell 2</td>
                <td>Cell 3</td>
            </tr>
        </table>");

        Assert.That(elements, Has.Count.EqualTo(1));
        var columns = elements[0].GetFirstChild<TableGrid>()?.Elements<GridColumn>();
        Assert.That(columns, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(columns.Count(), Is.EqualTo(3));
            Assert.That(columns.ElementAt(0).Width?.Value, Is.EqualTo("2250"));
            Assert.That(columns.ElementAt(1).Width?.Value, Is.EqualTo("2250"));
            Assert.That(columns.ElementAt(2).Width?.Value, Is.Null, "Unspecified, let Word manages the autofit");
        }
    }

    [Test]
    public void FixedLayout_WithPartiallyDefinedColspan_ReturnsRemainingWidth()
    {
        var elements = converter.Parse(@"<table style='table-layout:fixed;width:800px'>
            <colgroup>
                <col style='width:100px'>
                <col>
            </colgroup>
            <tr>
                <td colspan='2' style='width:300px'>Header</td>
            </tr>
            </table>");

        var columns = elements[0].GetFirstChild<TableGrid>()!.Elements<GridColumn>();
        Assert.That(columns.Select(c => c.Width?.Value), Is.EqualTo(["1500", "3000"]));
    }
}