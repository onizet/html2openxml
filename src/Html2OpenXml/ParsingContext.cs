/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Contains information that is global to the parsing.
/// </summary>
sealed class ParsingContext(HtmlConverter converter, OpenXmlPartContainer hostingPart, IO.IImageLoader imageLoader)
{
    /// <summary>Shorthand for <see cref="Converter"/>.HtmlStyles</summary>
    public WordDocumentStyle DocumentStyle { get => Converter.HtmlStyles; }

    public HtmlConverter Converter { get; } = converter;

    public MainDocumentPart MainPart { get; } = converter.mainPart;

    public OpenXmlPartContainer HostingPart { get; } = hostingPart;

    public IO.IImageLoader ImageLoader { get; } = imageLoader;

    private IStyleProvider? parentStyleProvider;
    private ParsingContext? parentContext;
    private Dictionary<string, object?> propertyBag = [];

    /// <summary>Whether the text content should preserve the line breaks.</summary>
    public bool PreserveLinebreaks { get; set; }

    /// <summary>Whether the text content should collapse the whitespaces.</summary>
    public bool CollapseWhitespaces { get; set; } = true;

    public void CascadeStyles(OpenXmlElement element)
    {
        parentStyleProvider?.CascadeStyles(element);
        parentContext?.CascadeStyles(element);
    }

    /// <summary>
    /// Creates a new, nested parsing context (a child scope) by capturing the current global state.
    /// This allows the parser to process the contained expression while maintaining a clear path for subsequent state restoration.
    /// </summary>
    /// <param name="styleProvider">An optional provider that applies styles to the elements generated within this child context.
    /// This is typically the expression that owns the child context.</param>
    /// <param name="isStyleScoped">
    /// If <see langword="true"/>, this element begins a style boundary. Styles encountered here
    /// are contained and will not propagate context changes upwards to parent nodes.
    /// This is typically used when parsing complex blocks like tables or figures.
    /// </param>
    public ParsingContext CreateChild(IStyleProvider? styleProvider, bool isStyleScoped = false)
    {
        return new ParsingContext(Converter, HostingPart, ImageLoader) {
            propertyBag = propertyBag,
            parentStyleProvider = styleProvider,
            parentContext = isStyleScoped ? null :this,
            PreserveLinebreaks = PreserveLinebreaks,
            CollapseWhitespaces = CollapseWhitespaces
        };
    }

    /// <summary>
    /// Gets the maximum width for the content, expressed in Twips unit.
    /// </summary>
    public Unit GetAvailableContentWidth()
    {
        var sectionProperties = WordDocumentFactory.GetOrCreateSectionProperties(MainPart);
        var pageSize = sectionProperties.GetFirstChild<PageSize>()!;
        var pageMargin = sectionProperties.GetFirstChild<PageMargin>()!;

        var contentWidth = pageSize.Width!.Value
            - pageMargin.Left!.Value - pageMargin.Right!.Value
            - (pageMargin.Gutter ?? 0U);
        return new Unit(UnitMetric.Twips, contentWidth);
    }

    /// <summary>
    /// Gets the maximum height for the content, expressed in Twips unit.
    /// </summary>
    public Unit GetAvailableContentHeight()
    {
        var sectionProperties = WordDocumentFactory.GetOrCreateSectionProperties(MainPart);
        var pageSize = sectionProperties.GetFirstChild<PageSize>()!;
        var pageMargin = sectionProperties.GetFirstChild<PageMargin>()!;

        // Top and Bottom are int while other margin are uint.
        // We will prevent underflow by defining the lower boundary to 0
        var contentHeight = Math.Max(0, pageSize.Height!.Value
            - pageMargin.Top!.Value - pageMargin.Bottom!.Value);
        return new Unit(UnitMetric.Twips, contentHeight);
    }

    /// <summary>Retrieves a variable tied to the context of the parsing.</summary>
    public T? Properties<T>(string name)
        => propertyBag.TryGetValue(name, out var value)? (T?) value : default;

    /// <summary>Store a variable in the global context of the parsing.</summary>
    public void Properties(string name, object? value) => propertyBag[name] = value;

    /// <summary>
    /// Resolve the next available <see cref="BookmarkStart.Id"/> (they must be unique).
    /// </summary>
    public int IncrementBookmarkId()
    {
        var bookmarkRef = Properties<int?>("bookmarkRef");

        if (!bookmarkRef.HasValue)
        {
            bookmarkRef = 0;
            foreach (var b in MainPart.Document!.Body!.Descendants<BookmarkStart>())
            {
                // OpenXml SDK expose the ID as a string value but this is really an integer
                if (b.Id != null && int.TryParse(b.Id.Value, out int id) && id > bookmarkRef)
                    bookmarkRef = id;
            }
        }

        bookmarkRef++;
        Properties("bookmarkRef", bookmarkRef);
        return bookmarkRef.Value;
    }

    /// <summary>
    /// Resolve the next available <see cref="AbstractNum.AbstractNumberId"/> (they must be unique and ordered).
    /// </summary>
    public int IncrementAbstractNumId()
    {
        var absNumIdRef = Properties<int?>("absNumIdRef");
        if (!absNumIdRef.HasValue)
        {
            absNumIdRef = 0;
            // The absNumIdRef Id is a required field and should be unique. We will loop through the existing Numbering definition
            // to retrieve the highest Id and reconstruct our own list definition template.
            var numberingPart = MainPart.NumberingDefinitionsPart!.Numbering!;
            foreach (var abs in numberingPart.Elements<AbstractNum>())
            {
                if (abs.AbstractNumberId != null && abs.AbstractNumberId > absNumIdRef)
                    absNumIdRef = abs.AbstractNumberId;
            }
        }

        // compute the next list instance ID seed. We start at 1 because 0 has a special meaning: 
        // The w:numId can contain a value of 0, which is a special value that indicates that numbering was removed
        // at this level of the style hierarchy. While processing this markup, if the w:val='0',
        // the paragraph does not have a list item (http://msdn.microsoft.com/en-us/library/ee922775(office.14).aspx)
        absNumIdRef++;
        Properties("absNumIdRef", absNumIdRef);
        return absNumIdRef.Value;
    }
}
