/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;

namespace HtmlToOpenXml;

/// <summary>
/// Helper class that provide some extension methods to OpenXml SDK.
/// </summary>
[System.Diagnostics.DebuggerStepThrough]
static class OpenXmlExtensions
{
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public static bool HasChild<T>(this OpenXmlElement element) where T : OpenXmlElement
    {
        return element.GetFirstChild<T>() != null;
    }

    public static T? GetLastChild<T>(this OpenXmlElement element) where T : OpenXmlElement
    {
        if (element == null) return null;

        for (int i = element.ChildElements.Count - 1; i >= 0; i--)
        {
            if (element.ChildElements[i] is T t)
                return t;
        }

        return null;
    }

    /// <summary>
    /// Finds the first content control associated with the specified document part gallery.
    /// </summary>
    public static SdtBlock? FindNamedSdtBlock(this Body body, string name)
    {
        foreach (var stdBlock in body.Descendants<SdtBlock>())
        {
            if (stdBlock.SdtProperties?
                .GetFirstChild<SdtContentDocPartObject>()?
                .DocPartGallery?.Val?.Value == name)
            {
                return stdBlock;
            }
        }

        return null;
    }

    /// <summary>
    /// Relocates an existing element or inserts a new element at the specified document position.
    /// </summary>
    public static void InsertOrMove<T>(this Body body,
        T element, DocumentPosition position) where T: OpenXmlElement
    {
        if (element.Parent != null)
            element.Remove();

        if (position == DocumentPosition.AfterCover)
        {
            var coverPage = body.GetCoverPage();
            if (coverPage != null)
            {
                body.InsertAfter(element, coverPage);
                return;
            }

            position = DocumentPosition.DocumentStart;
        }

        if (position == DocumentPosition.DocumentStart)
        {
            body.InsertAt(element, 0);
        }
        else if (position == DocumentPosition.DocumentEnd)
        {
            var sectionProperties = body.GetLastChild<SectionProperties>();
            body.InsertBefore(element, sectionProperties);
        }
    }

    public static bool MarginEquals(this PageMargin obj, PageMargin? other)
    {
        if (ReferenceEquals(obj, other))
            return true;

        if (obj is null || other is null)
            return false;

        return obj.Top?.Value == other.Top?.Value &&
            obj.Right?.Value == other.Right?.Value &&
            obj.Bottom?.Value == other.Bottom?.Value &&
            obj.Left?.Value == other.Left?.Value &&
            obj.Header?.Value == other.Header?.Value &&
            obj.Footer?.Value == other.Footer?.Value &&
            obj.Gutter?.Value == other.Gutter?.Value;
    }

    public static void MergeStyles(this RunProperties runStyledProperties, RunProperties targetRunProperties)
    {
        var knownTags = new HashSet<string>();
        foreach (var prop in targetRunProperties)
        {
            knownTags.Add(prop.LocalName);
        }

        // inherit only properties that are not already defined
        foreach (var prop in runStyledProperties)
        {
            if (!knownTags.Contains(prop.LocalName))
                targetRunProperties.AddChild(prop.CloneNode(true));
        }
    }

    /// <summary>
    /// Determines whether the specified page size represents a landscape orientation.
    /// </summary>
    public static bool IsLandscape(this PageSize pageSize)
    {
        return pageSize.Width?.Value >= pageSize.Height?.Value;
    }

    /// <summary>
    /// Swap the orientation of a page.
    /// </summary>
    public static void FlipPage(this PageSize pageSize)
    {
        (pageSize.Height, pageSize.Width) = (pageSize.Width, pageSize.Height);
        pageSize.Orient = pageSize.IsLandscape() ? PageOrientationValues.Landscape : PageOrientationValues.Portrait;
    }

    // needed since December 2009 CTP refactoring, where casting is not anymore an option

    public static TableRowAlignmentValues ToTableRowAlignment(this JustificationValues val)
    {
        if (val == JustificationValues.Center) return TableRowAlignmentValues.Center;
        else if (val == JustificationValues.Right) return TableRowAlignmentValues.Right;
        else return TableRowAlignmentValues.Left;
    }
    public static JustificationValues ToJustification(this TableRowAlignmentValues val)
    {
        if (val == TableRowAlignmentValues.Left) return JustificationValues.Left;
        else if (val == TableRowAlignmentValues.Center) return JustificationValues.Center;
        else return JustificationValues.Right;
    }
}