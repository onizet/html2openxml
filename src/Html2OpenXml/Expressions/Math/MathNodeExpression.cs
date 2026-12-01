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
    private static readonly HashSet<char> NaryOperators = new() {
        '∑', '∏', '∐', '∫', '∬', '∭', '∮', '∯', '∰', '⋃', '⋂', '⋁', '⋀'
    };

    /// <summary>
    /// Build the OpenXml Math representation of the current MathML node.
    /// </summary>
    /// <param name="context">Provide access to document services and inherited style state
    /// required during document generation.
    /// </param>
    public abstract IEnumerable<OpenXmlElement> Build(IHtmlNodeContext context);

    protected static IEnumerable<OpenXmlElement> Build (
        IHtmlNodeContext context, IEnumerable<IElement> childNodes)
    {
        var runs = new List<OpenXmlElement>();
        foreach (var child in childNodes)
        {
            var expression = MathNodeFactory.Create(child);
            if (expression == null) continue;

            foreach (var element in expression.Build(context))
            {
                //context.CascadeStyles(element);
                runs.Add(element);
            }
        }

        return runs;
    }

    protected static IEnumerable<OpenXmlElement> Build (IHtmlNodeContext context, INode childNode)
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
        if (element.TagName != "MO")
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
    /// </summary>
    protected static mth.Nary CreateNary(IHtmlNodeContext context,
        string opChar, IElement? subElement, IElement? supElement, bool isSubSupLocation)
    {
        var props = new mth.NaryProperties(
            new mth.AccentChar { Val = opChar },
            //new mth.GrowOperators { Val = mth.BooleanValues.On },
            new mth.LimitLocation {
                Val = isSubSupLocation?
                    mth.LimitLocationValues.SubscriptSuperscript : mth.LimitLocationValues.UnderOver
            }
        );

        var subArg = new mth.SubArgument();
        if (subElement != null)
            subArg.Append(Build(context, subElement));
        else
            props.AppendChild(new mth.HideSubArgument { Val = mth.BooleanValues.On });

        var supArg = new mth.SuperArgument();
        if (supElement != null)
            supArg.Append(Build(context, supElement));
        else
            props.AppendChild(new mth.HideSuperArgument { Val = mth.BooleanValues.On });

        return new mth.Nary(props, subArg, supArg, new mth.Base());
    }
}