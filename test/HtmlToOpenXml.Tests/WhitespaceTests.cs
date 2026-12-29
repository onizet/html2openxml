using NUnit.Framework;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml.Tests
{
    /// <summary>
    /// Tests parser to control the various whitespacing handling.
    /// </summary>
    /// <sealso cref="https://developer.mozilla.org/en-US/docs/Web/API/Document_Object_Model/Whitespace" />
    [TestFixture]
    public class WhitespaceTests : HtmlConverterTestBase
    {
        [Test]
        public void ConsecutivePhrasing_ReturnsOneParagraphWithMulitpleRuns ()
        {
            // the new line should generate a space between "bold" and "text"
            var elements = converter.Parse("<span>This is a <u>bold\n</u>text</span>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].ChildElements, Is.All.TypeOf<Run>());
            Assert.That(elements[0].Elements<Run>().Count(), Is.GreaterThan(1));
            Assert.That(elements[0].InnerText, Is.EqualTo("This is a bold text"));
        }

        [Test]
        public void ConsecutiveDivs_ReturnsMultipleParagraphs ()
        {
            var elements = converter.Parse("<div>Hello</div><div>World</div>");
            Assert.That(elements, Has.Count.EqualTo(2));
            Assert.That(elements, Is.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("Hello"));
            Assert.That(elements[1].InnerText, Is.EqualTo("World"));
        }

        [TestCase("<h1>   Hello \n        <span> World!</span>   </h1>")]
        [TestCase(" <h1>      Hello      World!     </h1>")]
        [TestCase("<u>Hello  </u>  <span>World!</span>")]
        [TestCase("<h1>   Hello\r\n<span> World!</span>   </h1>")]
        [TestCase("<span>   Hello \r\n World!   </span>")]
        [TestCase("<span>   Hello\r\n\r\nWorld!   </span>")]
        [TestCase("<div><u>Hello World! </u></div>")]
        [TestCase("<hr>\n <span>Hello World!</span>")]
        [TestCase("<p><span></span> Hello World!</p>")]
        [TestCase(@"<span>
							<strong>Hello World!</strong></span>")]
        public void Multiline_ReturnsCollapsedText (string html)
        {
            var elements = converter.Parse(html);
            Assert.That(elements, Has.Count.GreaterThanOrEqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements.Last().InnerText, Is.EqualTo("Hello World!"));
        }

        [TestCase("h1")]
        [TestCase("span")]
        [TestCase("p")]
        [TestCase("a")]
        public void HtmlTag_ReturnsTrimmedSpaces(string tagName)
        {
            var elements = converter.Parse($"<{tagName}>      Hello      World!     </{tagName}>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("Hello World!"));
        }

        [Test]
        public void PreTag_ReturnsPreservedSpaces()
        {
            var elements = converter.Parse($"<pre>      Hello      World!     </pre>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("      Hello      World!     "));
        }

        [TestCase("<pre>one\ntwo</pre>", "one\ntwo")]
        [TestCase("<pre>one\n\n\ntwo\n</pre>", "one\n\n\ntwo")]
        [TestCase("<pre>\n\none</pre>", "\none", Description = "Only the line break right after the opening tag is ignored")]
        [TestCase("<pre><span>one</span>\n<span>two</span></pre>", "one\ntwo")]
        [TestCase("<pre><code><span>one</span>\n\n  <b>two</b>\n</code></pre>", "one\n\n  two")]
        public void PreTag_ReturnsPreservedLineBreaks(string html, string expectedText)
        {
            var elements = converter.Parse(html);
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            var text = string.Concat(elements[0].Descendants()
                .Where(e => e is Text || e is Break)
                .Select(e => e is Break ? "\n" : e.InnerText));
            Assert.That(text, Is.EqualTo(expectedText));
        }

        [Test(Description = "When the anchor is prefixed by an image, the initial whitespace is collapsed")]
        public void AnchorWithImgThenText_ReturnsCollapsedStartingWhitespace()
        {
            var elements = converter.Parse(@"<a><img src=""data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAUAAAAFCAYAAACNbyblAAAAHElEQVQI12P4//8/w38GIAXDIBKE0DHxgljNBAAO9TXL0Y4OHwAAAABJRU5ErkJggg==""/>     Hello      World!     </a>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo(" Hello World!"));
        }

        [Test(Description = "`nbsp` entities should not be collapsed")]
        public void NonBreakingSpaceEntities_ReturnsPreservedWhitespace()
        {
            var elements = converter.Parse("<h1>&nbsp;&nbsp; Hello      World!     </h1>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("   Hello World!"));
        }

        [TestCase("<span>Hello<br><span>World</span></span>", Description = "Consecutive runs separated by a break should not prefix the 2nd line with a space")]
        [TestCase("Hello<br>\nWorld")]
        [TestCase("Hello<br>\n<span>World</span>")]
        public void ConsecutivePhrasingWithBreak_ReturnsSecondLineWithNoSpaces(string html)
        {
            var elements = converter.Parse(html);
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Has.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("HelloWorld"));
            var runs = elements[0].Elements<Run>();
            Assert.That(runs.Count(), Is.EqualTo(3));
            using (Assert.EnterMultipleScope())
            {
                Assert.That(runs.ElementAt(1).LastChild, Is.TypeOf<Break>());
                Assert.That(runs.ElementAt(2).FirstChild, Is.TypeOf<Text>());
            }
            Assert.That(((Text)runs.ElementAt(2).FirstChild).Text, Is.EqualTo("World"));
        }

        [Test]
        public void NoTextPhrasing_ShouldBeIgnored()
        {
            var elements = converter.Parse("<span>  <div>   <br />   <div id='div2'>    <span>Texte</span>   </div>  </div> </span>");
            Assert.That(elements, Has.Count.GreaterThanOrEqualTo(2));
            using (Assert.EnterMultipleScope())
            {
                Assert.That(elements[0].GetFirstChild<Run>()?.HasChild<Break>(), Is.False, "Standalone line break is replaced with an empty paragraph");
                Assert.That(elements.Last().InnerText, Is.EqualTo("Texte"));
                Assert.That(elements.Select(e => e.Elements<Run>().Count()), Has.All.EqualTo(1));
            }
        }

        [Test]
        public void ConsecutiveSpans_WithNoSpace_ReturnsOneParagraphWithNoSpace ()
        {
            var elements = converter.Parse("<span>Hello</span><span>World</span>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Is.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("HelloWorld"));
        }

        [TestCase("<span>Hello</span>  <span>World</span>")]
        [TestCase("Hello<b> </b>World")]
        [TestCase("<span> Hello</span> <span> World</span>")]
        [TestCase("<span>Hello </span> <b></b> <i> World</i>")]
        [TestCase("Hello <span> World</span>")]
        [TestCase("<b>Hello</b>\nWorld")]
        [TestCase("<b>Hello</b>\r\nWorld")]
        [TestCase("<b>Hello</b>\n<i>World</i>")]
        [TestCase("Hello<b>\n</b>World")]
        [TestCase("<b>Hello</b>\n<i>\nWorld</i>")]
        public void ConsecutiveSpans_WithSpaces_ReturnsOneParagraphWithOneSpace (string html)
        {
            var elements = converter.Parse(html);
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Is.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("Hello World"));
        }

        [TestCase("Read <a>this</a>.\nNext sentence", ExpectedResult = "Read this. Next sentence")]
        [TestCase("A\nB", ExpectedResult = "A B")]
        [TestCase("I\n<b>agree</b>", ExpectedResult = "I agree")]
        public string LineBreakAfterSingleCharacter_ReturnsSpace (string html)
        {
            var elements = converter.Parse(html);
            Assert.That(elements, Has.Count.EqualTo(1));
            return elements[0].InnerText;
        }

        [Test]
        public void Preserve_TrailingWhitespace_After_PhrasingContent()
        {
            var elements = converter.Parse("<strong><u><span>Hello</span></u></strong><span> World</span>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Is.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("Hello World"));
        }

        [Test]
        public void Preserve_TrailingWhitespace_Before_PhrasingContent()
        {
            var elements = converter.Parse("<strong><u><span>Hello </span></u></strong><span>World</span>");
            Assert.That(elements, Has.Count.EqualTo(1));
            Assert.That(elements, Is.All.TypeOf<Paragraph>());
            Assert.That(elements[0].InnerText, Is.EqualTo("Hello World"));
        }
    }
}