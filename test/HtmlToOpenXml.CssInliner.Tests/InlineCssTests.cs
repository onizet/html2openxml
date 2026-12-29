using NUnit.Framework;
using DocumentFormat.OpenXml.Wordprocessing;
using DocumentFormat.OpenXml.Packaging;

namespace HtmlToOpenXml.CssInliner.Tests;

/// <summary>
/// Tests parser with various complex Html <c>&lt;style&gt;</c> tags.
/// </summary>
[TestFixture]
public class InlineCssTests
{
    private MemoryStream generatedDocument = default!;
    private WordprocessingDocument package = default!;
    private HtmlConverter converter;


    [SetUp]
    public void Init ()
    {
        generatedDocument = new MemoryStream();
        package = WordDocumentFactory.Create(generatedDocument);

        converter = new HtmlConverter(package)
            .UseCssInliner(CssProcessingMode.InternalOnly);
    }

    [TearDown]
    public void Close ()
    {
        package?.Dispose();
        generatedDocument?.Dispose();
    }

    [Test]
    public void ParseStyleTag_ShouldBeInlined()
    {
        var elements = converter.Parse("""
            <style>p#para2 { color: red }</style>
            <p>Black text</p>
            <p id="para2">Colored text</p>
        """);

        Assert.That(elements, Has.Count.EqualTo(2));
        Assert.That(elements, Has.All.TypeOf<Paragraph>());
        using (Assert.EnterMultipleScope())
        {
            Assert.That(elements[0].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.Null);
            Assert.That(elements[1].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.EqualTo("FF0000"));
        }
    }

    [Test]
    public void ParsePriorityStyleTag_ShouldBeOverriden()
    {
        var elements = converter.Parse("""
            <style>p#para2 { color: red !important; }</style>
            <p>Black text</p>
            <p id="para2" style="color:green">Colored text</p>
        """);

        Assert.That(elements, Has.Count.EqualTo(2));
        Assert.That(elements, Has.All.TypeOf<Paragraph>());
        using (Assert.EnterMultipleScope())
        {
            Assert.That(elements[0].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.Null);
            Assert.That(elements[1].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.EqualTo("FF0000"));
        }
    }

    [Test]
    public void ParseLowerPriorityStyleTag_ShouldBeIgnored()
    {
        var elements = converter.Parse("""
            <style>p#para2 { color: red; }</style>
            <p>Black text</p>
            <p id="para2" style="color:green !important">Colored text</p>
        """);

        Assert.That(elements, Has.Count.EqualTo(2));
        Assert.That(elements, Has.All.TypeOf<Paragraph>());
        using (Assert.EnterMultipleScope())
        {
            Assert.That(elements[0].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.Null);
            Assert.That(elements[1].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value, Is.EqualTo("008000"));
        }
    }

    [Test]
    public void ParseVendorRule_ShouldBeIgnored()
    {
        var elements = converter.Parse("""
            <style>p#para2::-moz-selection { color: red; }</style>
            <p>Black text</p>
            <p id="para2" style="color:green !important">Colored text</p>
        """);

        Assert.That(elements, Has.Count.EqualTo(2));
        Assert.That(elements, Has.All.TypeOf<Paragraph>());
        Assert.That(elements.Select(e => e.GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value), Has.All.Null);
    }

    [TestCase("!important", "", ExpectedResult = "FF0000")]
    [TestCase("", "", ExpectedResult = "0000FF")]
    [TestCase("", "!important", ExpectedResult = "0000FF")]
    [TestCase("!important", "!important", ExpectedResult = "0000FF")]
    public string? ParseRule_InOrder_ShouldRespecOrderAndPriority(string important1, string important2)
    {
         var elements = converter.Parse($$"""
            <style>p { color: #ff0000 {{important1}}; }</style>
            <style>p { color: #0000ff {{important2}}; }</style>
            <p>Colored text</p>
        """);

        Assert.That(elements, Has.Count.EqualTo(1));
        Assert.That(elements, Has.All.TypeOf<Paragraph>());
        return elements[0].GetFirstChild<Run>()?.RunProperties?.Color?.Val?.Value;
    }
}