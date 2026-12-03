/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using AngleSharp.Dom;
using DocumentFormat.OpenXml;

namespace HtmlToOpenXml.Expressions.Math;

/// <summary>
/// Base class for MathNL expressions.
///
/// <para>
/// MathML expressions form an independent interpretation tree rooted at the <c>&lt;math&gt;</c> element.
/// Each expression is responsible for converting a single MathML node into its corresponding OpenXml Math element.
/// </para>
/// </summary>
abstract class MathNodeExpression
{
    private static readonly HashSet<char> NaryOperators = [
        '∑', '∏', '∐', '∫', '∬', '∭', '∮', '∯', '∰', '⋃', '⋂', '⋁', '⋀'
    ];

    /// <summary>
    /// Build the OpenXml Math representation of the current MathML node.
    /// </summary>
    /// <param name="context">Provide access to document services and inherited style state
    /// required during document generation.
    /// </param>
    public abstract IEnumerable<OpenXmlElement> Build(IHtmlNodeContext context);

    public static IEnumerable<OpenXmlElement> BuildChildren(
        IHtmlNodeContext context, IEnumerable<IElement> childNodes)
    {
        var elements = childNodes.ToList();
        var runs = new List<OpenXmlElement>();

        for (int i = 0; i < elements.Count; i++)
        {
            var child = elements[i];
            var expression = MathNodeFactory.Create(child);
            if (expression == null) continue;

            foreach (var element in expression.Build(context))
            {
                // if the element is a Nary, consume the next child and push it inside the Nary.
                // Otherwise, Word will display a squared empty rectangle.
                if (element is mth.Nary nary
                    && nary.Base?.HasChildren == false)
                {
                    if (i + 1 < elements.Count)
                    {
                        var remaining = BuildChildren(context, elements.Skip(i + 1)).ToList();
                        if (remaining.Count > 0)
                        {
                            nary.Base.Append(remaining[0]);

                            // if the nary stands inside <mstyle>, ensure to apply any promoted style
                            context.CascadeStyles(element);
                            runs.Add(element);

                            runs.AddRange(remaining.Skip(1));
                            return runs;
                        }
                    }

                    // if Nary is the last element, create an empty run to hide the empty square
                    nary.Base.Append(new mth.Run(new mth.Text(" ") {
                        Space = SpaceProcessingModeValues.Preserve
                    }));
                }

                context.CascadeStyles(element);
                runs.Add(element);
            }
        }

        return runs;
    }

    protected static IEnumerable<OpenXmlElement> BuildChild (IHtmlNodeContext context, INode childNode)
    {
        var runs = new List<OpenXmlElement>();
        var expression = MathNodeFactory.Create(childNode);
        if (expression == null) return runs;

        foreach (var element in expression.Build(context).ToList())
        {
            context.CascadeStyles(element);
            runs.Add(element);
        }

        return runs;
    }

    /// <summary>
    /// Determines whether the specified element is a n-ary operator
    /// (e.g., <c>∑</c>, <c>∏</c>, <c>∫</c>) and extracts its symbol.
    /// </summary>
    protected static bool TryGetNaryOperator(IElement element, out string opChar)
    {
        opChar = string.Empty;

        // unfold all the <mo|mstyle> containing one single child
        // we look for a lone <mo>
        while ((element.TagName.Is("MROW") || element.TagName.Is("MSTYLE"))
           && element.ChildElementCount == 1)
        {
            element = element.Children[0];
        }

        if (!element.TagName.Is("MO"))
            return false;

        var text = element.TextContent?.Trim();
        if (text?.Length == 1 && NaryOperators.Contains(text[0]))
        {
            opChar = text;
            return true;
        }

        return false;
    }

    /// <summary>
    /// Creates an OpenXML <see cref="mth.Nary"/> element with optional lower and upper limits.
    /// The benefits is a more realistic rendering for a taller n-ary operator.
    /// </summary>
    protected static mth.Nary CreateNary(IHtmlNodeContext context,
        string opChar, IElement? subElement, IElement? supElement,
        bool isSubSupLocation, IElement? baseElement = null)
    {
        var props = new mth.NaryProperties(
            new mth.AccentChar { Val = opChar },
            new mth.LimitLocation {
                Val = isSubSupLocation?
                    mth.LimitLocationValues.SubscriptSuperscript : mth.LimitLocationValues.UnderOver
            }
        );

        var subArg = new mth.SubArgument();
        if (subElement != null)
            subArg.Append(BuildChild(context, subElement));
        else
            props.AppendChild(new mth.HideSubArgument { Val = mth.BooleanValues.On });

        var supArg = new mth.SuperArgument();
        if (supElement != null)
            supArg.Append(BuildChild(context, supElement));
        else
            props.AppendChild(new mth.HideSuperArgument { Val = mth.BooleanValues.On });

        var baseArg = new mth.Base();
        if (baseElement != null)
            baseArg.Append(BuildChild(context, baseElement));

        return new mth.Nary(props, subArg, supArg, baseArg);
    }
}