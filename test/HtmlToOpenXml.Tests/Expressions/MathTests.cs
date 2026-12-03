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
}
