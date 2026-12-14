/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Diagnostics;

namespace HtmlToOpenXml.Telemetry;

/// <summary>
/// HtmlToOpenXml emits diagnostic events for selected conversion failures that may otherwise go unnoticed.
/// Diagnostics are intended to help identify missing or unsupported resources, not to validate HTML or CSS.
/// </summary>
internal static class ConversionDiagnostics
{
    internal static readonly DiagnosticListener Listener =
        new(HtmlToOpenXmlTelemetry.DiagnosticListenerName);

    internal static void Report(AngleSharp.Dom.IElement element,
        string eventName, string outcome, string message,
        Exception? exception = null)
    {
        if (!Listener.IsEnabled(eventName))
            return;

        Listener.Write(eventName, new ConversionDiagnostic()
        {
            TraceId = Activity.Current?.TraceId.ToString(),
            Outcome = outcome,
            Message = message,
            ElementId = string.IsNullOrEmpty(element.Id)? null : element.Id,
            ElementPath = element.GetElementPath(),
            Exception = exception
        });
    }
}
