/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Invisible content <c>mphantom</c>.
/// </summary>
sealed class MPhantomExpression(IElement node) : MathNodeExpression
{
    public override IEnumerable<OpenXmlElement> Build(IHtmlNodeContext context)
    {
        var childElements = BuildChildren(context, node.Children);
        return [new mth.Phantom(
            new mth.PhantomProperties(new mth.ShowPhantom { Val = mth.BooleanValues.Off }),
            new mth.Base(childElements)
        )];
    }
}