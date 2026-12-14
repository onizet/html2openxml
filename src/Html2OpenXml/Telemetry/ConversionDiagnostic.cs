/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */

namespace HtmlToOpenXml.Telemetry;

/// <summary>
/// Describes a recoverable issue encountered during HTML conversion.
/// </summary>
/// <remarks>
/// Diagnostics report issues that may affect the generated document,
/// without necessarily interrupting the conversion.
/// </remarks>
public sealed class ConversionDiagnostic
{
    /// <summary>
    /// Gets the trace identifier of the current activity, if available.
    /// </summary>
    public string? TraceId { get; init; }

    /// <summary>
    /// Gets the identifier of the HTML element associated with the issue, if available.
    /// </summary>
    public string? ElementId { get; set; }

    /// <summary>
    /// Gets the structural path to the element within the HTML document, allowing it to be located
    /// even without an <c>id</c> attribute.
    /// </summary>
    public string? ElementPath { get; set; }

    /// <summary>
    /// Gets the reason for the reported issue.
    /// </summary>
    public required string Outcome { get; init; }

    /// <summary>
    /// Gets a human-readable description of the issue.
    /// </summary>
    public required string Message { get; init; }

    /// <summary>
    /// Gets the exception associated with the issue, if any.
    /// </summary>
    public Exception? Exception { get; init; }
}