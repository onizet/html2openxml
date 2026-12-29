/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Runtime.CompilerServices;
using System.Diagnostics.CodeAnalysis;
using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using AngleSharp.Text;

namespace HtmlToOpenXml;

/// <summary>
/// Helper class that provide some extension methods to AngleSharp SDK.
/// </summary>
static class AngleSharpExtensions
{
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static HtmlAttributeCollection GetStyles(this IElement element)
    {
        return HtmlAttributeCollection.ParseStyle(element.GetAttribute("style"));
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static DirectionMode? GetTextDirection(this IHtmlElement element)
    {
        if ("rtl".Equals(element.Direction, StringComparison.OrdinalIgnoreCase))
            return DirectionMode.Rtl;
        if ("ltr".Equals(element.Direction, StringComparison.OrdinalIgnoreCase))
            return DirectionMode.Ltr;
        return null;
    }

    /// <summary>
    /// Gets whether the anchor is redirect to the `top` of the document.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool IsTopAnchor(this IHtmlAnchorElement element)
    {
        if (element.Hash.Length < 4) return false;
        return IsTopAnchor(element.Hash.AsSpan(1));
    }

    /// <summary>
    /// Gets whether the anchor is redirect to the `top` of the document.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool IsTopAnchor(ReadOnlySpan<char> anchor)
    {
        return anchor.Is("top") || anchor.Is("_top");
    }

    /// <summary>
    /// Gets whether the given child is preceded by any list element (<c>ol</c> or <c>ul</c>).
    /// </summary>
    public static bool IsPrecededByListElement(this INode child, [NotNullWhen(true)] out IElement? precedingElement)
    {
        precedingElement = null;

        if (child.Parent == null)
            return false;

        foreach (INode childNode in child.Parent!.ChildNodes)
        {
            if (childNode == child)
            {
                break;
            }

            if (childNode.NodeType == NodeType.Element && (
                ((IElement) childNode).LocalName == TagNames.Ol || ((IElement) childNode).LocalName == TagNames.Ul))
            {
                precedingElement = (IElement) childNode;
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Aggressively try to parse an URL.
    /// </summary>
    /// <remarks>Inline data in <see cref="IO.DataUri"/> would returns <see langword="false"/>.</remarks>
    public static bool TryParseUrl(string? uriString, UriKind uriKind,
        [NotNullWhen(true)] out Uri? result)
    {
        if (string.IsNullOrEmpty(uriString) || IO.DataUri.IsDataUri(uriString!))
        {
            result = null;
            return false;
        }

        // handle link where the http:// is missing and that starts directly with www
        if(uriString!.StartsWith("www.", StringComparison.OrdinalIgnoreCase))
            uriString = "http://" + uriString;
        // or starts without the protocol
        if (uriString.StartsWith("://"))
            uriString = "http" + uriString;

        return Uri.TryCreate(uriString, uriKind, out result) 
            && (!result.IsAbsoluteUri || result.Scheme != "javascript");
    }

    /// <summary>
    /// Enumerates all the table sections (<c>tbody</c>, <c>thead</c> and <c>tfoot</c>).
    /// </summary>
    public static IEnumerable<IHtmlTableSectionElement> AsTablePartEnumerable(this IHtmlTableElement table)
    {
        if (table.Head != null) yield return table.Head;

        // AngleSharp gracefully remap the <tr> that does not expliclty sit below tbody
        foreach (var body in table.Bodies)
            yield return body;

        if (table.Foot != null) yield return table.Foot;
    }

    /// <summary>
    /// Collapse all line breaks from the given string.
    /// </summary>
    /// <param name="str">The string to examine.</param>
    /// <returns>A new string, which excludes the line breaks and
    /// ensure that two lines are merged with a space between them.</returns>
    public static string CollapseLineBreaks(this string str)
    {
        char[] chars = str.ToCharArray();
        int shift = 0, length = chars.Length, c = 0;
        while (c < length)
        {
            chars[c] = chars[c + shift];

            if (!chars[c].IsLineBreak())
            {
                c++;
                continue;
            }

            // a leading line break separates this text from the previous node, it must not vanish
            if (c == 0 || !chars[c - 1].IsWhiteSpaceCharacter())
            {
                chars[c] = ' ';
                c++;
            }
            else
            {
                shift++;
                length--;
            }
        }

        return new string(chars, 0, length);
    }

    /// <summary>
    /// Traverses the HTML to compute the path selector to the provided DOM element.
    /// </summary>
    public static string GetElementPath(this IElement element)
    {
        var segments = new Stack<string>();
        IElement? current = element;
        while (current != null)
        {
            string segment = current.LocalName;

            // use named ancestor id if provided
            if (!string.IsNullOrEmpty(current.Id))
            {
                segments.Push($"{segment}#{current.Id}");
                break;
            }

            // count only the same siblings
            int position = 1;
            IElement? sibling = current.PreviousElementSibling;
            while (sibling != null)
            {
                if (sibling.LocalName == current.LocalName)
                    position++;

                sibling = sibling.PreviousElementSibling;
            }

            segments.Push(current.ParentElement == null?
                current.LocalName :
                $"{current.LocalName}[{position}]");

            current = current.ParentElement;
        }

        return string.Join(" > ", segments);
    }

    /// <summary>
    /// Determines whether the layout mode is inline vs block or flex.
    /// </summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool IsInlineLayout(ReadOnlySpan<char> displayMode, string defaultLayout)
    {
        if (displayMode.IsEmpty)
            displayMode = defaultLayout.AsSpan();

        return displayMode.StartsWith("inline".AsSpan(), StringComparison.InvariantCultureIgnoreCase);
    }

    public static bool RequiresPageBreakBefore(this HtmlAttributeCollection styleAttributes)
    {
        return styleAttributes["break-before"].Is("page") ||
            styleAttributes["page-break-before"].Is("always");
    }

    public static bool RequiresPageBreakAfter(this HtmlAttributeCollection styleAttributes)
    {
        return styleAttributes["break-after"].Is("page") ||
            styleAttributes["page-break-after"].Is("always");
    }

    public static bool RequiresColumnBreakBefore(this HtmlAttributeCollection styleAttributes)
    {
        return styleAttributes["break-before"].Is("column");
    }

    public static bool RequiresColumnBreakAfter(this HtmlAttributeCollection styleAttributes)
    {
        return styleAttributes["break-after"].Is("column");
    }
}