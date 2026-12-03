/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Base class for MathNL expressions.
///
/// <para>
/// MathML expressions form an independent interpretation tree rooted at the <c>&lt;math&gt;</c> element.
/// Each expression is responsible for converting a single MathML node into its corresponding OpenXml Math element.
/// </para>
/// </summary>
static class MathNodeFactory
{
    static readonly Dictionary<string, Func<IElement, MathNodeExpression>> knownTags = InitKnownMathTags();


    private static Dictionary<string, Func<IElement, MathNodeExpression>> InitKnownMathTags()
    {
        return new Dictionary<string, Func<IElement, MathNodeExpression>>(StringComparer.InvariantCultureIgnoreCase) {
            { "MSQRT", el => new SqrtExpression(el) },
            { "MI", el => new RunExpression(el, isMathIdentifier: true) }, // (e.g.: x, y, sin)
            { "MN", el => new RunExpression(el) },     // number
            { "MO", el => new RunExpression(el) },     // operator
            { "MTEXT", el => new RunExpression(el, preserveWhitespace: true) },  // text (legend or comment)
            { "MS", el => new RunExpression(el) },     // string literal
            { "MROOT", el => new RootExpression(el) }, // root with base index
            { "MSUB", el => new SubscriptExpression(el) },
            { "MSUP", el => new SuperscriptExpression(el) },
            { "MSUBSUP", el => new SubSupscriptExpression(el) },
            { "MUNDER", el => new LimitExpression(el) },
            { "MOVER", el => new LimitExpression(el) },
            { "MUNDEROVER", el => new LimitExpression(el) },
            { "MFRAC", el => new FractionExpression(el) },
            { "MFENCED", el => new FencedExpression(el) },
            { "MSPACE", el => new SpaceExpression(el) },
            { "MPADDED", el => new PaddedExpression(el) },
            { "MROW", el => new GroupExpression(el) },
            { "MPHANTOM", el => new PhantomExpression(el) },
            { "MSTYLE", el => new StyledGroupExpression(el) },
            { "MTABLE", el => new MatrixExpression(el) },
        };
    }

    /// <summary>
    /// Create a new interpreter for the given math node.
    /// </summary>
    public static MathNodeExpression? Create (INode node)
    {
        if (node.NodeType == NodeType.Element &&
            knownTags.TryGetValue(node.NodeName, out Func<IElement, MathNodeExpression>? handler))
        {
            return handler((IElement)node);
        }

        return null;
    }
}