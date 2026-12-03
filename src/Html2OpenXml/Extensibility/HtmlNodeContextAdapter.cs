/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace HtmlToOpenXml.Expressions;

/// <summary>
/// Bridges the internal <see cref="ParsingContext"/> implementation and
/// the public <see cref="IHtmlNodeContext"/> extension API.
/// </summary>
sealed class HtmlNodeContextAdapter(ParsingContext parsingContext) : IHtmlNodeContext
{
    public MainDocumentPart MainPart => parsingContext.MainPart;

    public WordDocumentStyle DocumentStyle => parsingContext.DocumentStyle;

    void IHtmlNodeContext.CascadeStyles(OpenXmlElement element)
        => parsingContext.CascadeStyles(element);

    IHtmlNodeContext IHtmlNodeContext.CreateChild()
        => new HtmlNodeContextAdapter(parsingContext.CreateChild(null, isStyleScoped: true));

    internal IHtmlNodeContext CreateChild(IStyleProvider styleProvider)
        => new HtmlNodeContextAdapter(parsingContext.CreateChild(styleProvider));

    long IHtmlNodeContext.GetAvailableContentWidthInEmus()
        => parsingContext.GetAvailableContentWidth().ValueInEmus;

    long IHtmlNodeContext.GetAvailableContentHeightInEmus()
        => parsingContext.GetAvailableContentHeight().ValueInEmus;
}