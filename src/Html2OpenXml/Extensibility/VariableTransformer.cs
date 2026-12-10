/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root fo full license information
 */
using System.Globalization;
using System.Text.RegularExpressions;
using AngleSharp.Dom;

namespace HtmlToOpenXml;

/// <summary>
/// Specifies where variables should be expanded.
/// </summary>
[Flags]
public enum VariableTransformerMode
{
    /// <summary>
    /// Replaces variables found in text content.
    /// </summary>
    Content = 1,
    /// <summary>
    /// Replace variables found in element attributes.
    /// </summary>
    Attributes = 2,
    /// <summary>
    /// Replace variables in both text content and attributes.
    /// </summary>
    All = Content | Attributes
}

/// <summary>
/// Replace template variables enclosed in double curly braces.
/// </summary>
/// <remarks>
/// Variables may optionnaly specify a format string, e.g., <c>{{ CurrentDate:dd MMM yyyy }}</c>.
/// <para>
/// Prefix the opening braces with <c>\</c> to prevent replacement, e.g., <c>\{{ Variable }}</c>.
/// </para>
/// </remarks>
public class VariableTransformer : IHtmlTransformer
{
    /// <summary>
    /// Search for token enclosed in curly braces, except if they are prefixed with "\".
    /// </summary>
    private static readonly Regex VariableRegex = new(
        @"(?<!\\)\{\{\s*(?<name>[^:{}]+?)\s*(?::\s*(?<format>[^{}]+?)\s*)?\}\}", RegexOptions.Compiled
    );
    private readonly Dictionary<string, object?> variables;

    /// <summary>
    /// Initializes a new instance of the <see cref="VariableTransformer"/> class using the specified variables.
    /// </summary>
    /// <param name="variables">The variables available for replacement.</param>
    public VariableTransformer(IEnumerable<KeyValuePair<string, object?>> variables)
    {
        this.variables = variables.ToDictionary(x => x.Key, x => x.Value,
            StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="VariableTransformer"/> class using the specified variables.
    /// </summary>
    /// <param name="variables">A collection of variable names and values.</param>
    public VariableTransformer(params (string Name, object? Value)[] variables)
        : this(variables.Select(v => new KeyValuePair<string, object?>(v.Name, v.Value)))
    {
    }

    /// <summary>
    /// Gets or sets the locations where variables should be replaced.
    /// </summary>
    /// <value><see cref="VariableTransformerMode.Content"/> by default</value>
    public VariableTransformerMode Mode { get; set; } = VariableTransformerMode.Content;

    /// <inheritdoc />
    public Task TransformAsync(IDocument document, CancellationToken cancellationToken)
    {
        if (variables.Count == 0)
            return Task.CompletedTask;;

        if (Mode.HasFlag(VariableTransformerMode.Content))
        {
            foreach (var textNode in document.Descendants<IText>())
            {
                var textContent = textNode.TextContent;
                if (textContent.Contains("{{"))
                    textNode.TextContent = ReplaceVariables(textContent);
            }
        }

        if (Mode.HasFlag(VariableTransformerMode.Attributes))
        {
            foreach (var element in document.All)
            {
                foreach (var attribute in element.Attributes)
                {
                    if (attribute.Value.Contains("{{"))
                        attribute.Value = ReplaceVariables(attribute.Value);
                }
            }
        }

        return Task.CompletedTask;
    }

    private string ReplaceVariables(string value)
    {
        value = VariableRegex.Replace(value, match => {
            var name = match.Groups["name"].Value.Trim();
            var format = match.Groups["format"].Value.Trim();

            if (!variables.TryGetValue(name, out var variable))
                return match.Value;

            if (!string.IsNullOrEmpty(format) && variable is IFormattable formattable)
            {
                return formattable.ToString(format, CultureInfo.CurrentCulture);
            }

            return variable?.ToString() ?? string.Empty;
        });

        // unescaped braces
        return value.Replace(@"\{{", "{{");
    }
}
