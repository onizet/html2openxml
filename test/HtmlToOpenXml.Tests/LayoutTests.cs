using NUnit.Framework;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;

namespace HtmlToOpenXml.Tests;

/// <summary>
/// Tests parser with the document layout helpers.
/// </summary>
[TestFixture]
public class LayoutTests : HtmlConverterTestBase
{
    [Test]
    public async Task AddPageBreak_ShouldCreateBreakAfterTOC()
    {
        converter.AddPageBreak();

        AssertThatOpenXmlDocumentIsValid();
        var run = mainPart.Document!.Body!.GetFirstChild<Paragraph>()?.GetFirstChild<Run>();
        Assert.That(run, Is.Not.Null);
        Assert.That(run?.HasChild<Break>(), Is.True);
        Assert.That(run?.GetFirstChild<Break>()?.Type?.Value, Is.EqualTo(BreakValues.Page));

        var sectionProperties = mainPart.Document!.Body!.GetLastChild<SectionProperties>();
        Assert.That(sectionProperties, Is.Not.Null);
        Assert.That(sectionProperties.IsAfter(run), Is.True, "SectionProperties must remains the last child");
    }

    [Test]
    public async Task AddPageBreakAfter_ShouldCreateBreakAfterTOC()
    {
        var toc = converter.SetTableOfContents();
        converter.AddPageBreakAfter(toc);

        AssertThatOpenXmlDocumentIsValid();
        var run = mainPart.Document!.Body!.GetFirstChild<Paragraph>()?.GetFirstChild<Run>();
        Assert.That(run, Is.Not.Null);
        Assert.That(toc.IsBefore(run), Is.True);
        Assert.That(run?.HasChild<Break>(), Is.True);
        Assert.That(run?.GetFirstChild<Break>()?.Type?.Value, Is.EqualTo(BreakValues.Page));
    }

    [Test]
    public async Task AddPageBreakBefore_ShouldCreateBreakBeforeTOC()
    {
        var toc = converter.SetTableOfContents();
        converter.AddPageBreakBefore(toc);

        AssertThatOpenXmlDocumentIsValid();
        var run = mainPart.Document!.Body!.GetFirstChild<Paragraph>()?.GetFirstChild<Run>();
        Assert.That(run, Is.Not.Null);
        Assert.That(toc.IsAfter(run), Is.True);
        Assert.That(run?.HasChild<Break>(), Is.True);
        Assert.That(run?.GetFirstChild<Break>()?.Type?.Value, Is.EqualTo(BreakValues.Page));
    }

    [Test]
    public async Task AddPageWithDifferentOrientation_ShouldCreateSectionBreak()
    {
        await converter.ParseBody("Page Portrait");

        converter.AddPage(PageOrientation.Landscape);
        await converter.ParseBody("Page Landscape");

        AssertThatOpenXmlDocumentIsValid();

        var firstPage = mainPart.Document!.Body!.GetFirstChild<Paragraph>();
        Assert.That(firstPage?.InnerText, Is.EqualTo("Page Portrait"));
        var paraBreakSection = firstPage.NextSibling();
        Assert.That((paraBreakSection as Paragraph)?.GetFirstChild<ParagraphProperties>()?.SectionProperties, Is.Not.Null,
            "The next paragraph must enclose a SectionProperties");
        var pageSize = paraBreakSection!.GetFirstChild<ParagraphProperties>()?.SectionProperties!.GetFirstChild<PageSize>();
        Assert.That(pageSize, Is.Not.Null);
        Assert.That(pageSize?.IsLandscape(), Is.False,
            "The first page layout is ending with this Portrait section properties");
        Assert.That(paraBreakSection.GetFirstChild<Run>()?.HasChild<LastRenderedPageBreak>(), Is.True);

        var secondPage = paraBreakSection.NextSibling();
        Assert.That((secondPage as Paragraph)?.InnerText, Is.EqualTo("Page Landscape"));

        var lastChild = mainPart.Document!.Body!.LastChild;
        Assert.That(lastChild, Is.TypeOf<SectionProperties>());
        pageSize = lastChild.GetFirstChild<PageSize>();
        Assert.That(pageSize, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(pageSize.IsLandscape(), Is.True);
            Assert.That(pageSize.Width?.Value, Is.EqualTo(16838));
            Assert.That(pageSize.Height?.Value, Is.EqualTo(11906));
            Assert.That(pageSize.Orient?.Value, Is.EqualTo(PageOrientationValues.Landscape));
        }
    }

    [Test]
    public async Task AddPageWithDifferentMargins_ShouldCreateSectionBreak()
    {
        await converter.ParseBody("First page");

        converter.AddPage(new PageSetup {
            Margins = new PageMargin {
                Top = 720, Bottom = 720, Left = 1080, Right = 1080,
                Header = 360, Footer = 360
            }
        });

        AssertThatOpenXmlDocumentIsValid();

        var body = mainPart.Document!.Body!;
        var sections = body.Descendants<SectionProperties>().ToList();

        Assert.That(sections, Has.Count.EqualTo(2));
        using (Assert.EnterMultipleScope())
        {
            Assert.That(sections[0].GetFirstChild<PageMargin>()?.Top?.Value, Is.EqualTo(1440));
            Assert.That(sections[1].GetFirstChild<PageMargin>()?.Top?.Value, Is.EqualTo(720));
            Assert.That(sections[1].GetFirstChild<PageMargin>()?.Header?.Value, Is.EqualTo(360U));
        }
    }

    [Test]
    public async Task AddPageWithNullMargins_ShouldPreserveExistingMargins()
    {
        var margins = new PageMargin {
            Top = 720, Bottom = 720, Left = 1080, Right = 1080,
            Header = 360, Footer = 360
        };

        var body = mainPart.Document!.Body!;
        var currentSection = body.GetLastChild<SectionProperties>()!;

        currentSection.ReplaceChild((PageMargin)margins.CloneNode(true),
            currentSection.GetFirstChild<PageMargin>());

        await converter.ParseBody("First page");
        converter.AddPage(PageOrientation.Landscape);

        AssertThatOpenXmlDocumentIsValid();

        var finalMargins = body.GetLastChild<SectionProperties>()!.GetFirstChild<PageMargin>();
        Assert.That(finalMargins, Is.Not.Null);
        Assert.That(finalMargins!.OuterXml, Is.EqualTo(margins.OuterXml));
    }

    [Test]
    public async Task AddPageWithSameLayout_ShouldInsertPageBreak()
    {
        await converter.ParseBody("First page");
        converter.AddPage(new PageSetup());

        AssertThatOpenXmlDocumentIsValid();

        var body = mainPart.Document!.Body!;
        Assert.That(body.Descendants<SectionProperties>(), Has.Exactly(1).Items);
        Assert.That(body.Descendants<Break>().Count(b => b.Type?.Value == BreakValues.Page), Is.EqualTo(1));
    }

    [Test]
    public async Task AddPageWithMissingPageSize_ShouldCreateSectionBreak()
    {
        await converter.ParseBody("First page");

        var body = mainPart.Document!.Body!;
        var currentSection = body.GetLastChild<SectionProperties>()!;
        currentSection.GetFirstChild<PageSize>()!.Remove();

        converter.AddPage(PageOrientation.Landscape);

        AssertThatOpenXmlDocumentIsValid();

        var sections = body.Descendants<SectionProperties>().ToList();
        Assert.That(sections, Has.Count.EqualTo(2));

        var finalPageSize = body.GetLastChild<SectionProperties>()!.GetFirstChild<PageSize>();
        Assert.That(finalPageSize, Is.Not.Null);
        Assert.That(finalPageSize!.IsLandscape(), Is.True);
    }

    [Test]
    public void AddPageBreakBeforeNull_ShouldInsertAtDocumentStart()
    {
        converter.AddPageBreakBefore(null);

        AssertThatOpenXmlDocumentIsValid();

        var firstElement = mainPart.Document!.Body!.FirstChild;
        Assert.That(firstElement, Is.TypeOf<Paragraph>());
        Assert.That(firstElement!.Descendants<Break>().Any(b => b.Type?.Value == BreakValues.Page), Is.True);
    }

    [Test]
    public void AddPageBreakAfterNull_ShouldInsertAtDocumentEnd()
    {
        converter.AddPageBreakAfter(null);

        AssertThatOpenXmlDocumentIsValid();

        var body = mainPart.Document!.Body!;
        var sectionProperties = body.GetLastChild<SectionProperties>();

        var lastParagraph = sectionProperties?.PreviousSibling<Paragraph>();
        Assert.That(lastParagraph, Is.Not.Null);
        Assert.That(lastParagraph!.Descendants<Break>().Any(b => b.Type?.Value == BreakValues.Page), Is.True);
    }

    [Test]
    public void AddPageOrientation_ToExistingLandscapeTemplate_ShouldAddSectionBreak()
    {
        using var generatedDocument = new MemoryStream();
        using (var buffer = ResourceHelper.GetStream("Resources.DocWithLandscape.docx"))
            buffer.CopyTo(generatedDocument);

        generatedDocument.Position = 0L;
        using WordprocessingDocument package = WordprocessingDocument.Open(generatedDocument, true);
        HtmlConverter converter = new(package);

        converter.AddPage(PageOrientation.Portrait);
        AssertThatOpenXmlDocumentIsValid();

        var body = package.MainDocumentPart!.Document!.Body!;
        var paraBreakSection = body.Elements<Paragraph>().FirstOrDefault(p => p.ParagraphProperties?.SectionProperties != null);
        Assert.That(paraBreakSection, Is.Not.Null, "The paragraph must enclose a SectionProperties");
        var pageSize = paraBreakSection!.GetFirstChild<ParagraphProperties>()?.SectionProperties!.GetFirstChild<PageSize>();
        Assert.That(pageSize, Is.Not.Null);
        Assert.That(pageSize?.IsLandscape(), Is.True,
            "The first page layout remains Landscape");

        var sectionProperties = body.GetLastChild<SectionProperties>();
        Assert.That(sectionProperties, Is.Not.Null);
        pageSize = sectionProperties.GetFirstChild<PageSize>();
        Assert.That(pageSize, Is.Not.Null);
        Assert.That(pageSize.IsLandscape(), Is.False);
    }

    [Test]
    public void AddPageLandscape_ToExistingLandscapeTemplate_ShouldPreserveOrientation_But_AddPageBreak()
    {
        using var generatedDocument = new MemoryStream();
        using (var buffer = ResourceHelper.GetStream("Resources.DocWithLandscape.docx"))
            buffer.CopyTo(generatedDocument);

        generatedDocument.Position = 0L;
        using WordprocessingDocument package = WordprocessingDocument.Open(generatedDocument, true);
        HtmlConverter converter = new(package);

        converter.AddPage(PageOrientation.Landscape);
        AssertThatOpenXmlDocumentIsValid();

        var body = package.MainDocumentPart!.Document!.Body!;
        var paraBreakSection = body.Elements<Paragraph>().FirstOrDefault(p => p.ParagraphProperties?.SectionProperties != null);
        Assert.That(paraBreakSection, Is.Null, "No paragraph must enclose a SectionProperties as this is the same page size");

        var paraBreakPage = body.GetFirstChild<Paragraph>()?.GetLastChild<Run>()?.GetFirstChild<Break>();
        Assert.That(paraBreakPage?.Type?.Value, Is.EqualTo(BreakValues.Page));

        var sectionProperties = body.GetLastChild<SectionProperties>();
        Assert.That(sectionProperties, Is.Not.Null);
        var pageSize = sectionProperties.GetFirstChild<PageSize>();
        Assert.That(pageSize, Is.Not.Null);
        Assert.That(pageSize.IsLandscape(), Is.True);
    }

    [Test]
    public async Task ColumnCount_ShouldCreateParagraphSectionProps()
    {
        await converter.ParseBody("""
            <section style='column-count:2;column-gap:32px'>
            Lorem ipsum dolor sit amet, consectetur adipiscing elit. Aliquam a erat nulla. Proin mattis suscipit lorem, et consectetur sem ornare vel. Pellentesque nec nibh neque. Morbi consectetur gravida mi, sed sollicitudin magna pretium in. Nulla id arcu a massa efficitur cursus vitae vitae tellus. Morbi vehicula mattis quam vel euismod. Vivamus eros lacus, tincidunt a nisi vel, elementum iaculis libero. Vestibulum volutpat quam nec sapien fermentum, eget vestibulum est placerat. In eu diam vitae justo varius vehicula eget in mauris. Integer scelerisque placerat justo in consectetur.
        </section>
        """);

        AssertThatOpenXmlDocumentIsValid();
        var firstParagraph = mainPart.Document!.Body!.GetFirstChild<Paragraph>();
        Assert.That(firstParagraph, Is.Not.Null);
        var paragraphProperties = firstParagraph?.ParagraphProperties;
        Assert.That(paragraphProperties, Is.Not.Null);
        var sectionProperties = paragraphProperties.SectionProperties;
        Assert.That(sectionProperties, Is.Not.Null);
        Assert.That(sectionProperties?.GetFirstChild<Columns>()?.ColumnCount, Is.Null);

        paragraphProperties =  firstParagraph.NextSibling<Paragraph>()?.ParagraphProperties;
        Assert.That(paragraphProperties, Is.Not.Null);
        sectionProperties = paragraphProperties.SectionProperties;
        Assert.That(sectionProperties, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(sectionProperties?.GetFirstChild<SectionType>()?.Val?.Value, Is.EqualTo(SectionMarkValues.Continuous));
            Assert.That(sectionProperties?.GetFirstChild<Columns>()?.ColumnCount?.Value, Is.EqualTo(2));
            Assert.That(sectionProperties?.GetFirstChild<Columns>()?.Space?.Value, Is.EqualTo("480"));
        }

        sectionProperties = mainPart.Document!.Body!.GetLastChild<SectionProperties>();
        Assert.That(sectionProperties, Is.Not.Null);
        Assert.That(sectionProperties.GetFirstChild<SectionType>()?.Val?.Value, Is.EqualTo(SectionMarkValues.Continuous));
    }

    [Test(Description = "Limitation of OpenXml which do not support nested columns section")]
    public async Task NestedColumnCount_ShouldIgnoreNested()
    {
        await converter.ParseBody("""
            <section style='column-count:2'>
            Lorem ipsum dolor sit amet, consectetur adipiscing elit. 
                <div style='column-count:3'>
                Aliquam a erat nulla. Proin mattis suscipit lorem, et consectetur sem ornare vel. Pellentesque nec nibh neque. Morbi consectetur gravida mi, sed sollicitudin magna pretium in. Nulla id arcu a massa efficitur cursus vitae vitae tellus. Morbi vehicula mattis quam vel euismod. Vivamus eros lacus, tincidunt a nisi vel, elementum iaculis libero. Vestibulum volutpat quam nec sapien fermentum, eget vestibulum est placerat. In eu diam vitae justo varius vehicula eget in mauris. Integer scelerisque placerat justo in consectetur.
                </div>
        </section>
        """);

        AssertThatOpenXmlDocumentIsValid();
        var paragraphs = mainPart.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.That(paragraphs, Has.Count.EqualTo(3));

        var sectionProperties = paragraphs[0].ParagraphProperties?.SectionProperties;
        Assert.That(sectionProperties, Is.Not.Null);
        Assert.That(sectionProperties.HasChild<SectionType>(), Is.False);

        sectionProperties = paragraphs[1].ParagraphProperties?.SectionProperties;
        Assert.That(sectionProperties, Is.Null);

        sectionProperties = paragraphs[2].ParagraphProperties?.SectionProperties;
        Assert.That(sectionProperties, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(sectionProperties?.GetFirstChild<SectionType>()?.Val?.Value, Is.EqualTo(SectionMarkValues.Continuous));
            Assert.That(sectionProperties?.GetFirstChild<Columns>()?.ColumnCount?.Value, Is.EqualTo(2));
        }
    }

    [Test]
    public async Task ColumnCount_BreakColumn_ShouldCreateBreak()
    {
        await converter.ParseBody("""
            <section style='column-count:2;'>
                <p>Column 1</p>
                <p style="break-before: column">
                    Column 2
                </p>
            </section>
        """);

        AssertThatOpenXmlDocumentIsValid();
        var paragraphs = mainPart.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.That(paragraphs, Has.Count.EqualTo(3));

        Assert.That(paragraphs[0].InnerText, Is.Empty);

        Assert.That(paragraphs[1].GetFirstChild<Run>()?.InnerText, Is.EqualTo("Column 1"));

        var sectionProperties = paragraphs[2].ParagraphProperties?.SectionProperties;
        Assert.That(sectionProperties, Is.Not.Null);
        using (Assert.EnterMultipleScope())
        {
            Assert.That(sectionProperties?.GetFirstChild<SectionType>()?.Val?.Value, Is.EqualTo(SectionMarkValues.Continuous));
            Assert.That(sectionProperties?.GetFirstChild<Columns>()?.ColumnCount?.Value, Is.EqualTo(2));
        }

        var runs = paragraphs[2].Elements<Run>().ToList();
        Assert.That(runs, Has.Count.EqualTo(2));
        Assert.That(runs[0].GetFirstChild<Break>()?.Type?.Value, Is.EqualTo(BreakValues.Column));
        Assert.That(runs[1].InnerText, Is.EqualTo("Column 2"));
    }

    [Test(Description = "Verifies that normalization actually removes unnecessary structural paragraphs.")]
    public async Task ColumnCount_ShouldNormalizeSectionBoundaryParagraphs()
    {
        await converter.ParseBody("""
            <p>Introduction</p>
            <section style="column-count:2; column-gap:32px">
                <p>Column 1</p>
                <p>Column 2</p>
            </section>
            <p>Conclusion</p>
            """);

        AssertThatOpenXmlDocumentIsValid();

        var paragraphs = mainPart.Document!.Body!.Elements<Paragraph>().ToList();

        // No additional paragraph should remain after normalization.
        Assert.That(paragraphs, Has.Count.EqualTo(4));

        using (Assert.EnterMultipleScope())
        {
            Assert.That(paragraphs[0].InnerText, Is.EqualTo("Introduction"));
            Assert.That(paragraphs[1].InnerText, Is.EqualTo("Column 1"));
            Assert.That(paragraphs[2].InnerText, Is.EqualTo("Column 2"));
            Assert.That(paragraphs[3].InnerText, Is.EqualTo("Conclusion"));
        }

        // The preceding paragraph terminates the original section.
        var startSection = paragraphs[0].ParagraphProperties?.SectionProperties;
        Assert.That(startSection, Is.Not.Null);

        // The final paragraph inside the column layout terminates
        // the two-column section.
        var columnSection = paragraphs[2].ParagraphProperties?.SectionProperties;

        Assert.That(columnSection, Is.Not.Null);

        using (Assert.EnterMultipleScope())
        {
            Assert.That(columnSection.GetFirstChild<SectionType>()?.Val?.Value, Is.EqualTo(SectionMarkValues.Continuous));
            Assert.That(columnSection.GetFirstChild<Columns>()?.ColumnCount?.Value, Is.EqualTo(2));
            Assert.That(columnSection.GetFirstChild<Columns>()?.Space?.Value, Is.EqualTo("480"));
            Assert.That(paragraphs[1].ParagraphProperties?.SectionProperties, Is.Null);
            Assert.That(paragraphs[3].ParagraphProperties?.SectionProperties, Is.Null);
        }

        // Temporary structural markers must not survive normalization.
        Assert.That(paragraphs.SelectMany(p => p.Descendants<DivId>()), Is.Empty);
    }

    [Test(Description = "Verifies that normalization preserves necessary boundaries when the preceding element cannot accommodate SectionProperties.")]
    public async Task ColumnCount_AfterTable_ShouldPreserveSectionBoundary()
    {
        await converter.ParseBody("""
            <table>
                <tr><td>Table content</td></tr>
            </table>
            <section style="column-count:2">
                <p>Column content</p>
            </section>
            """);

        AssertThatOpenXmlDocumentIsValid();

        var elements = mainPart.Document!.Body!.ChildElements
            .Where(e => e is not SectionProperties).ToList();

        // The boundary cannot be merged into the preceding table.
        Assert.That(elements, Has.Count.EqualTo(3));

        using (Assert.EnterMultipleScope())
        {
            Assert.That(elements[0], Is.TypeOf<Table>());
            Assert.That(elements[1], Is.TypeOf<Paragraph>());
            Assert.That(elements[2], Is.TypeOf<Paragraph>());
        }

        var boundary = (Paragraph) elements[1];

        Assert.That(boundary.ParagraphProperties?.SectionProperties, Is.Not.Null);
        Assert.That(boundary.ParagraphProperties?.DivId, Is.Null);
    }
}