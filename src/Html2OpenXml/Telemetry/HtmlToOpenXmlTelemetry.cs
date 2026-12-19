/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */

namespace HtmlToOpenXml.Telemetry;

/// <summary>
/// Provides the names of HtmlToOpenXml diagnostic sources and events.
/// </summary>
public static class HtmlToOpenXmlTelemetry
{
    /// <summary>
    /// The name of the diagnostic listener.
    /// </summary>
    public const string DiagnosticListenerName = "HtmlToOpenXml";

    /// <summary>
    /// Defines the name of the diagnostic events emitted during conversion.
    /// </summary>
    public static class Events
    {
        /// <summary>Report an image that could not be processed or included in the document.</summary>
        public const string ImageFailed = "Image.Failed";
    }

    /// <summary>
    /// Identifies the reason a conversion operation failed.
    /// </summary>
    public static class Outcomes
    {
        /// <summary>The resource could not be retrieved.</summary>
        public const string ResourceUnavailable = "resource_unavailable";

        /// <summary>The resource contains invalid data.</summary>
        public const string InvalidData = "invalid_data";

        /// <summary>The resource format is not supported.</summary>
        public const string UnsupportedFormat = "unsupported_format";

        /// <summary>The resource could not be processed.</summary>
        public const string ProcessingFailed = "processing_failed";

        /// <summary>The resource was rejected because it exceeded an enforced size limit.</summary>
        public const string ResourceTooLarge = "resource_too_large";
    }
}