/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Provides style-related services used during HTML conversion.
///
/// <para>
/// HTML class names may be mapped directly to Word styles with the same name (case insensitive).
/// When a referenced style cannot be found, the <see cref="StyleMissing"/> event
/// allows it to be provisioned dynamically.
/// </para>
/// </summary>
public sealed class WordDocumentStyle
{
    /// <summary>
    /// Occurs when the converter references a style that is not present in the Word document
    /// and is not one of the buil-in styles known by HtmlToOpenXml.
    ///
    /// Handle this event to create and register the missing OpenXml style
    /// before conversion continues.
    /// </summary>
    public event EventHandler<StyleEventArgs>? StyleMissing;

    private readonly MainDocumentPart mainPart;
    private readonly OpenXmlDocumentStyleCollection knownStyles = [];
    private readonly HashSet<string> lazyPredefinedStyles;

    private DefaultStyles? defaultStyles;


    internal WordDocumentStyle(MainDocumentPart mainPart)
    {
        PrepareStyles(mainPart);
        lazyPredefinedStyles = [
            PredefinedStyles.Caption,
            PredefinedStyles.EndnoteReference,
            PredefinedStyles.EndnoteText,
            PredefinedStyles.FootnoteReference,
            PredefinedStyles.FootnoteText,
            PredefinedStyles.Heading + "1",
            PredefinedStyles.Heading + "2",
            PredefinedStyles.Heading + "3",
            PredefinedStyles.Heading + "4",
            PredefinedStyles.Heading + "5",
            PredefinedStyles.Heading + "6",
            PredefinedStyles.Heading + "7",
            PredefinedStyles.Heading + "8",
            PredefinedStyles.Heading + "9",
            PredefinedStyles.Hyperlink,
            PredefinedStyles.IntenseQuote,
            PredefinedStyles.ListParagraph,
            PredefinedStyles.Quote,
            PredefinedStyles.QuoteChar,
            PredefinedStyles.TableGrid,
            PredefinedStyles.Paragraph,
            PredefinedStyles.TOCHeading,
            PredefinedStyles.TOC + "1",
            PredefinedStyles.TOC + "2",
            PredefinedStyles.TOC + "3",
            PredefinedStyles.TOC + "4",
            PredefinedStyles.TOC + "5",
            PredefinedStyles.TOC + "6",
            PredefinedStyles.TOC + "7",
            PredefinedStyles.TOC + "8",
            PredefinedStyles.TOC + "9",
        ];
        this.mainPart = mainPart;
    }

    //____________________________________________________________________
    //

    /// <summary>
    /// Preload the styles from the Word document to match localized style name.
    /// </summary>
    internal void PrepareStyles(MainDocumentPart mainPart)
    {
        if (mainPart.StyleDefinitionsPart == null) return;

        Styles? styles = mainPart.StyleDefinitionsPart.Styles;
        if (styles == null) return;

        foreach (var s in styles.Elements<Style>())
        {
            if (s.StyleId == null)
                continue;

            if (s.StyleName != null)
            {
                string? name = s.StyleName!.Val?.Value;
                if (name != null && name != s.StyleId) knownStyles[name] = s;
            }

            knownStyles.TryAdd(s.StyleId!, s);
        }
    }

    internal ParagraphStyleId? GetParagraphStyle(string name)
    {
        var style = GetStyle(name, StyleValues.Paragraph);
        return style is null? null : new ParagraphStyleId() { Val = style };
    }
    internal RunStyle? GetRunStyle(string name)
    {
        var style = GetStyle(name, StyleValues.Character);
        return style is null? null : new RunStyle() { Val = style };
    }
    internal TableStyle? GetTableStyle(string name)
    {
        var style = GetStyle(name, StyleValues.Table);
        return style is null? null : new TableStyle() { Val = style };
    }

    /// <summary>
    /// Helper method to obtain the StyleId of a named style (invariant or localized name).
    /// </summary>
    /// <param name="name">The name of the style to look for.</param>
    /// <param name="styleType">True to obtain the character version of the given style.</param>
    /// <param name="ignoreCase">Indicate whether the search should be performed with the case-sensitive flag or not.</param>
    /// <returns>If not found, returns the given name argument.</returns>
    internal string? GetStyle(string name, StyleValues styleType, bool ignoreCase = false)
    {
        Style? style;

        // OpenXml is case-sensitive but CSS is not.
        // We will try to find the styles another time with case-insensitive:
        if (ignoreCase)
        {
            if (!knownStyles.TryGetValueIgnoreCase(name, styleType, out style))
            {
                if (StyleMissing != null)
                {
                    StyleMissing(this, new StyleEventArgs(name, styleType));
                    if (knownStyles.TryGetValueIgnoreCase(name, styleType, out style))
                        return style?.StyleId;
                }
                return null; // null means we ignore this style (css class)
            }

            return style!.StyleId;
        }
        else
        {
            if (!knownStyles.TryGetValue(name, out style))
            {
                if (lazyPredefinedStyles.Contains(name))
                {
                    string? xml = PredefinedStyles.GetOuterXml(name);
                    if (xml != null)
                        AddStyle(name, style = new Style(xml));
                }

                if (style is null)
                {
                    StyleMissing?.Invoke(this, new StyleEventArgs(name, styleType));
                    return name;
                }
            }

            if (styleType == StyleValues.Character && !StyleValues.Character.Equals(style!.Type!))
            {
                LinkedStyle? linkStyle = style!.GetFirstChild<LinkedStyle>();
                if (linkStyle != null) return linkStyle.Val;
            }
            return style.StyleId;
        }
    }

    /// <summary>
    /// Adds a new style to the Word document and refreshes the converter's internal style cache.
    /// 
    /// <para>
    /// Use this method in conjunction with the <see cref="StyleMissing"/> event to inject styles required
    /// by a template that are absent from the source document.
    /// </para>
    /// </summary>
    public void AddStyle(Style style)
    {
        if (style is null) throw new ArgumentNullException(nameof(style));
        if (style.StyleId == null && style.StyleName?.Val?.HasValue != true)
            throw new ArgumentNullException($"{nameof(style)}.{nameof(style.StyleId)}");
        if (style.Type is null)
            throw new ArgumentNullException($"{nameof(style)}.{nameof(style.Type)}");

        if (style.StyleName?.Val?.HasValue != true)
            style.StyleName = new() { Val = style.StyleId };
        else if (style.StyleId?.HasValue != true)
            style.StyleId = style.StyleName.Val;

        AddStyle(style.StyleId!.Value!, style);
    }

    /// <summary>
    /// Adds a new style to the Word document and refreshes the converter's internal style cache.
    /// </summary>
    internal void AddStyle(string name, Style style)
    {
        if (name is null) throw new ArgumentNullException(nameof(name));
        if (style is null) throw new ArgumentNullException(nameof(style));
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Name cannot be empty", nameof(name));

        if (knownStyles.ContainsKey(name))
            return;

        knownStyles[name] = style;
        if (mainPart.StyleDefinitionsPart == null)
            mainPart.AddNewPart<StyleDefinitionsPart>().Styles = new Styles();

        if (style.StyleName?.Val?.HasValue != true)
            style.StyleName = new() { Val = name };

        mainPart.StyleDefinitionsPart!.Styles!.Append(style);
    }

    internal Dictionary<string, int> CollectHeadingStyles()
    {
        var headingStyleIds = new Dictionary<string, int>(9, StringComparer.Ordinal);
        for (int i = 1; i <= 9; i++)
        {
            if (knownStyles.TryGetValue(DefaultStyles.HeadingStyle + i, out var style))
            {
                headingStyleIds.Add(style.StyleId!.Value!, i);
            }
        }

        return headingStyleIds;
    }

    //____________________________________________________________________
    //

    /// <summary>
    /// Contains the default styles for new OpenXml elements, created during the conversion process.
    /// </summary>
    public DefaultStyles DefaultStyles
    {
        get => defaultStyles ??= new DefaultStyles();
    }

    /// <summary>
    /// Defines the beginning and ending characters used in the &lt;q&gt; tag.
    /// Defaults follow the style: « abc ».
    /// </summary>
    public QuoteChars QuoteCharacters { get; set; } = QuoteChars.IE;

    /// <summary>
    /// Default style for the Table Of Contents heading (the caption "Table Of Contents").
    /// </summary>
    /// <value>TOC Heading</value>
    public string TOCHeading { get; set; } = PredefinedStyles.TOCHeading;

    /// <summary>
    /// Gets the styles currently known by the converter.
    /// </summary>
    public IEnumerable<Style> Styles
    {
        get => knownStyles.Values;
    }
}
