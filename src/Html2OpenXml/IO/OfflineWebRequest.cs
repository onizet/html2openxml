/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root fo full license information
 */

namespace HtmlToOpenXml.IO;

/// <summary>
/// Provides a resource loader that never retrieves external resources.
/// </summary>
/// <remarks>
/// HTTP, HTTPS and local file resources are never fetched.
/// External image relationship can still be created when using <see cref="ImageProcessingMode.LinkExternal"/>.
/// Inline data URI resources are processed independently of this loader.
/// </remarks>
public sealed class OfflineWebRequest : IWebRequest
{
    /// <summary>
    /// Gets the shared instance of the offline resource loader.
    /// </summary>
    public static OfflineWebRequest Instance { get; } = new();

    private OfflineWebRequest() {}

    /// <inheritdoc />
    public bool SupportsProtocol(string _) => true;

    /// <inheritdoc />
    public Task<Resource?> FetchAsync(Uri requestUri, CancellationToken cancellationToken)
        => Task.FromResult<Resource?>(null);
}
