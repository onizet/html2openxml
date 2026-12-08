using DocumentFormat.OpenXml.Wordprocessing;
using NUnit.Framework;
using mth = DocumentFormat.OpenXml.Math;

namespace HtmlToOpenXml.Tests.Expressions;

/// <summary>
/// Tests on <c>math</c> elements.
/// </summary>
[TestFixture]
public class MathTests : HtmlConverterTestBase
{
    [Test]
    public async Task NestedNaryOperators_CapturesOperandAndFillsEmptyTrailingBase()
    {
        const string html = """
            <math display="block">
              <mstyle displaystyle="false" mathcolor="red">
                <munder>
                  <mo>∑</mo>
                  <mi>I</mi>
                </munder>
                <munderover>
                  <mo>∏</mo>
                  <mrow>
                    <mi>i</mi>
                    <mo>=</mo>
                    <mn>1</mn>
                  </mrow>
                  <mi>N</mi>
                </munderover>
              </mstyle>
            </math>
            """;

        await converter.ParseBody(html);

        // assert the 2 nary operators
        var naryElements = mainPart.Document!.Body!.Descendants<mth.Nary>().ToList();
        Assert.That(naryElements, Has.Count.EqualTo(2));

        var sumNary = naryElements[0];
        var prodNary = naryElements[1];

        Assert.That(sumNary.NaryProperties?.AccentChar?.Val?.Value, Is.EqualTo("∑"));
        Assert.That(prodNary.NaryProperties?.AccentChar?.Val?.Value, Is.EqualTo("∏"));

        Assert.That(sumNary.Base?.GetFirstChild<mth.Nary>(), Is.EqualTo(prodNary),
            "Product ∏ must has been captured as an operand (<m:e>) of the sum ∑");

        Assert.That(prodNary.Base?.InnerText, Is.EqualTo(" "),
            "The product with no operand must not be an empty run");
        AssertThatOpenXmlDocumentIsValid();
    }

    [Test]
    public async Task OverbraceAccent_GeneratesStretchedGroupChar()
    {
        const string html = """
            <math display="block">
              <mover accent="true">
                <mrow>
                  <mi>x</mi>
                  <mo>+</mo>
                  <mi>y</mi>
                  <mo>+</mo>
                  <mi>z</mi>
                </mrow>
                <mo>&#x23DE;</mo>
              </mover>
            </math>
            """;

        await converter.ParseBody(html);

        var groupChar = mainPart.Document!.Body!.Descendants<mth.GroupChar>().SingleOrDefault();
        Assert.That(groupChar, Is.Not.Null);
        Assert.That(groupChar!.GroupCharProperties?.AccentChar?.Val?.Value, Is.EqualTo("⏞"));
        Assert.That(groupChar.GroupCharProperties?.Position?.Val?.Value, Is.EqualTo(mth.VerticalJustificationValues.Top));
        Assert.That(groupChar.Base?.InnerText, Is.EqualTo("x+y+z"));
        AssertThatOpenXmlDocumentIsValid();
    }

    [Test]
    public async Task MStyle_Color_IsPropagatedToNaryAndChildRuns()
    {
        const string html = """
          <math display="block">
            <mstyle mathcolor="FF0000">
              <munderover>
                <mo>∑</mo>
                <mi>i</mi>
                <mi>n</mi>
              </munderover>
            </mstyle>
          </math>
        """;

        await converter.ParseBody(html);

        var nary = mainPart.Document!.Body!.Descendants<mth.Nary>().Single();

        Assert.That(nary.Descendants<Run>().All(r => r.RunProperties?.Color?.Val?.Value == "FF0000"),
            "Every nested run must have the colour");

        Assert.That(nary.NaryProperties?.GetFirstChild<mth.ControlProperties>()?.GetFirstChild<RunProperties>()?.Color?.Val?.Value,
            Is.EqualTo("FF0000"), "The Nary must have also the colour");

        AssertThatOpenXmlDocumentIsValid();
    }

    [Test]
    public async Task NestedMStyle_OverridesParentColor()
    {
        const string html = """
          <math>
            <mstyle mathcolor="red">
              <mi>A</mi>
              <mstyle mathcolor="blue">
                <mi>B</mi>
              </mstyle>
            </mstyle>
          </math>
        """;

        await converter.ParseBody(html);

        var runs = mainPart.Document!.Body!.Descendants<mth.Run>().ToList();

        Assert.That(runs[0].RunProperties?.Color?.Val?.Value, Is.EqualTo("FF0000"));
        Assert.That(runs[1].RunProperties?.Color?.Val?.Value, Is.EqualTo("0000FF"));

        AssertThatOpenXmlDocumentIsValid();
    }

    [Test(Description = "This protects a very Word-specific rule to avoid italicized operator.")]
    public async Task IdentifierLongerThanOneCharacter_IsRenderedAsPlain()
    {
        const string html = """
          <math>
            <mi>sin</mi>
          </math>
        """;

        await converter.ParseBody(html);

        var run = mainPart.Document!.Body!.Descendants<mth.Run>().Single();

        Assert.That(run.MathRunProperties?.GetFirstChild<mth.Style>()?.Val?.Value, Is.EqualTo(mth.StyleValues.Plain));

        AssertThatOpenXmlDocumentIsValid();
    }
    [Test]
    public async Task SingleLetterIdentifier_RetainsDefaultMathStyle()
    {
        const string html = """
          <math>
            <mi>x</mi>
          </math>
        """;

        await converter.ParseBody(html);

        var run = mainPart.Document!.Body!
            .Descendants<mth.Run>()
            .Single();

        Assert.That(run.MathRunProperties?.GetFirstChild<mth.Style>(), Is.Null);

        AssertThatOpenXmlDocumentIsValid();
    }

    [Test]
    public async Task LoneNaryOperator_GeneratesPlaceholderBase()
    {
        const string html = """
          <math>
            <munder>
              <mo>∑</mo>
              <mi>i</mi>
            </munder>
          </math>
          """;

        await converter.ParseBody(html);

        var nary = mainPart.Document!.Body!.Descendants<mth.Nary>().Single();

        Assert.That(nary.Base?.InnerText, Is.EqualTo(" "));

        AssertThatOpenXmlDocumentIsValid();
    }

    [Test]
    public async Task MathVariantBold_UpdatesMathStyle()
    {
        const string html = """
          <math>
            <mstyle mathvariant="bold">
              <mi>x</mi>
            </mstyle>
          </math>
        """;

        await converter.ParseBody(html);

        var run = mainPart.Document!.Body!.Descendants<mth.Run>().Single();

        Assert.That(run.MathRunProperties?.GetFirstChild<mth.Style>()?.Val?.Value, Is.EqualTo(mth.StyleValues.BoldItalic));
        AssertThatOpenXmlDocumentIsValid();
    }

    [Test(Description = "Display:block will create a standalone paragraph with the math expression")]
    public async Task DisplayBlock_CreatesMathParagraph()
    {
        const string html = """
          <math display="block">
            <mi>x</mi>
          </math>
        """;

        await converter.ParseBody(html);

        Assert.That(mainPart.Document!.Body!.Descendants<mth.Paragraph>().Count(), Is.EqualTo(1));
        AssertThatOpenXmlDocumentIsValid();
    }

    [Test(Description = "Inline math expression separated from the preceding run by a whitespace")]
    public async Task DisplayInline_CreatesMathRun()
    {
        const string html = """
            Einstein says: <math>
                <mi>E</mi>
                <mo>=</mo>
                <mi>m</mi>
                <msup>
                    <mi>c</mi>
                    <mn>2</mn>
                </msup>
            </math>
            """;

        await converter.ParseBody(html);

        Assert.That(mainPart.Document!.Body!.Descendants<Paragraph>().Count(), Is.EqualTo(1));
        Assert.That(mainPart.Document!.Body!.Descendants<mth.Paragraph>().Count(), Is.Zero);
        var paragraph = mainPart.Document!.Body!.GetFirstChild<Paragraph>()!;
        var run = paragraph.GetFirstChild<Run>();
        Assert.That(run, Is.Not.Null);
        Assert.That(run.InnerText, Is.EqualTo("Einstein says: "));
        Assert.That(run.NextSibling(), Is.TypeOf<mth.OfficeMath>());

        AssertThatOpenXmlDocumentIsValid();
    }
}
