/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Net;
#if !NET8_0_OR_GREATER
using System.Net.Http;
#endif

namespace HtmlToOpenXml.IO;

/// <summary>
/// Default implementation of <see cref="IWebRequest"/>.
/// Supports http, https, local file and inline data (base64).
///
/// Derive from this class to customise resource retrieval, authentication, image processing,
/// URL resolution, or content transformation while reusing the built-in behaviour.
/// </summary>
public class DefaultWebRequest : IWebRequest
{
    private static readonly HashSet<string> SupportedProtocols = new(StringComparer.OrdinalIgnoreCase) {
        "http", "https", "file"
    };
    private Uri? baseImageUri;
    private static readonly HttpClient DefaultHttp = new(new HttpClientHandler() {
        AutomaticDecompression = DecompressionMethods.GZip | DecompressionMethods.Deflate,
        AllowAutoRedirect = false,
        UseCookies = false
    });
    private readonly HttpClient httpClient;



    /// <summary>
    /// Initialize a new instance of the <see cref="DefaultWebRequest"/> class.
    /// </summary>
    public DefaultWebRequest() : this(DefaultHttp) { }

    /// <summary>
    /// Initialize a new instance of the <see cref="DefaultWebRequest"/> class with
    /// the specified <see cref="HttpClient"/>.
    /// <para>
    /// Supply your own <see cref="HttpClient"/> to customise how external resources are retrieved,
    /// for example to configure cookies, authentication headers, API keys, proxies, or message handlers.
    /// </para>
    /// </summary>
    /// <param name="httpClient">The HTTP client to use to download remote resources.</param>
    public DefaultWebRequest(HttpClient httpClient)
    {
        this.httpClient = httpClient ?? DefaultHttp;
    }

    /// <inheritdoc/>
    public virtual Task<Resource?> FetchAsync(Uri requestUri, CancellationToken cancellationToken)
    {
        if (requestUri.IsAbsoluteUri && !SupportsProtocol(requestUri.Scheme))
            return Task.FromResult<Resource?>(null);

        if (!requestUri.IsAbsoluteUri && BaseImageUrl != null)
        {
            requestUri = new Uri(BaseImageUrl, requestUri);
        }

        bool isLocalFile;
        try
        {
            isLocalFile = requestUri.IsFile;
        }
        catch (InvalidOperationException)
        {
            isLocalFile = false;
        }

        return isLocalFile switch {
            true when !IsAllowedLocalFile(requestUri) => Task.FromResult((Resource?) null),
            true => DownloadLocalFile(requestUri, cancellationToken),
            _ => DownloadHttpFile(requestUri, cancellationToken)
        };
    }

    /// <summary>
    /// Process to the read of a file from the File System.
    /// </summary>
    protected virtual Task<Resource?> DownloadLocalFile(Uri requestUri, CancellationToken cancellationToken)
    {
        // replace string %20 in LocalPath by daviderapicavoli (patch #15938)
        string localPath = Uri.UnescapeDataString(requestUri.LocalPath);

        try
        {
            var fileInfo = new FileInfo(localPath);
            if (MaxResourceSize > 0 && (ulong) fileInfo.Length > MaxResourceSize)
            {
                throw new ResourceSizeLimitExceededException(MaxResourceSize);
            }

            return Task.FromResult<Resource?>(new Resource() {
                Content = File.OpenRead(localPath),
                StatusCode = HttpStatusCode.OK
            });
        }
        catch (Exception exc) when ((exc is IOException && exc is not ResourceSizeLimitExceededException) ||
            exc is UnauthorizedAccessException or System.Security.SecurityException or NotSupportedException)
        {
            return Task.FromResult<Resource?>(null);
        }
    }

    /// <summary>
    /// Process to the download of a resource with Http/Https protocol.
    /// </summary>
    protected virtual async Task<Resource?> DownloadHttpFile(Uri requestUri, CancellationToken cancellationToken)
    {
        if (httpClient.BaseAddress is null && !requestUri.IsAbsoluteUri)
            return null;

        using var timeoutCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);

        var maxBytesPerImage = MaxResourceSize;
        var timeout = Timeout;
        if (timeout != System.Threading.Timeout.InfiniteTimeSpan)
            timeoutCts.CancelAfter(timeout);

        try
        {
            using var response = await httpClient.GetAsync(requestUri,
                HttpCompletionOption.ResponseHeadersRead,
                timeoutCts.Token).ConfigureAwait(false);

            var resource = new Resource() {
                StatusCode = response.StatusCode
            };

            foreach (var header in response.Headers)
                resource.Headers[header.Key] = string.Join(", ", header.Value);
            foreach (var header in response.Content.Headers)
                resource.Headers[header.Key] = string.Join(", ", header.Value);

            if (!response.IsSuccessStatusCode)
                return resource;

            using var source =
#if NET8_0_OR_GREATER
                resource.Content = await response.Content.ReadAsStreamAsync(timeoutCts.Token).ConfigureAwait(false);
#else
                resource.Content = await response.Content.ReadAsStreamAsync().ConfigureAwait(false);
#endif

            resource.Content = await ReadCappedAsync(source, maxBytesPerImage, timeoutCts.Token);
            return resource;
        }
        // internal timeout ticked off but caller cancellation not
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested &&
            timeoutCts.IsCancellationRequested)
        {
            return null;
        }
    }

    /// <inheritdoc/>
    public virtual bool SupportsProtocol(string protocol)
        => AllowLocalFiles? SupportedProtocols.Contains(protocol) :
            protocol.Is("http") || protocol.Is("https");

    /// <summary>
    /// Checks whether a local file is within the base image directory, preventing directory traversal outside the allowed path.
    /// </summary>
    private bool IsAllowedLocalFile(Uri uri)
    {
        if (!AllowLocalFiles)
            return false;

        // no directory restriction when the base URI is not a local file
        if (BaseImageUrl is not { IsFile: true } baseUri)
            return true;

        string basePath = Path.GetFullPath(baseUri.LocalPath)
            .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;

        string requestPath = Path.GetFullPath(uri.LocalPath);
        // Windows paths are case-insensitive, unlike Unix paths
        var comparison = Path.DirectorySeparatorChar == '\\' ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal;

        // prevent traversal outside the base directory
        return requestPath.StartsWith(basePath, comparison);
    }

    /// <summary>
    /// Reads a stream into memory while enforcing <see cref="MaxResourceSize"/>,
    /// without relying on the reported <c>Content-Length</c>.
    /// </summary>
    /// <exception cref="ResourceSizeLimitExceededException">Thrown when the resource exceeds the configured size limit.</exception>
    private static async Task<Stream> ReadCappedAsync(Stream source, ulong maxResourceSize, CancellationToken ct)
    {
        // This code is largely inspired from https://github.com/Ank-KhoaHo/DocToolkit

        var destination = new MemoryStream();
        var buffer = new byte[8192];

        try
        {
            ulong totalRead = 0;

            while (true)
            {
                int read = await source.ReadAsync(buffer, 0, buffer.Length, ct).ConfigureAwait(false);
                if (read == 0) break;

                totalRead += (ulong) read;

                if (maxResourceSize > 0 && totalRead > maxResourceSize)
                    throw new ResourceSizeLimitExceededException(maxResourceSize);

                destination.Write(buffer, 0, read);
            }

            destination.Position = 0L;
            return destination;
        }
        catch
        {
            destination.Dispose();
            throw;
        }
    }

    /// <summary>
    /// Gets or sets whether local files resources can be accessed.
    /// </summary>
    /// <remarks>
    /// Disabled by default to prevent HTML content from accessing files on the host filesystem.
    /// Enable only when procesing trusted HTML.
    /// </remarks>
    public bool AllowLocalFiles { get; set; }

    /// <summary>
    /// Gets or sets the maximum allowed size, in bytes, of a downloaded resource.
    /// Sets to <c>0</c> to disables the size limit.
    /// </summary>
    /// <value>Capped to 10 MB by default.</value>
    public ulong MaxResourceSize { get; set; } = 10 * 1024 * 1024;

    /// <summary>
    /// Gets or sets the maximum duration allowed for an HTTP request, including downloading its content.
    /// </summary>
    /// <remarks>
    /// Set to <see cref="System.Threading.Timeout.InfiniteTimeSpan"/> to disable the timeout.
    /// </remarks>
    /// <value>Defaults to 30 seconds.</value>
    public TimeSpan Timeout { get; set; } = TimeSpan.FromSeconds(30);

    /// <summary>
    /// Defines the base URI used to resolve image URLs.
    /// <para>
    /// Use this property when HTML content contains relative images references such as
    /// <c>/images/logo.png</c> or <c>/../assets/banner.jpg</c>.
    /// During conversion, relative URLs are combined with this base URI to locate
    /// and download the image resource
    /// </para>
    /// </summary>
    public Uri? BaseImageUrl
    {
        get { return baseImageUri; }
        set
        {
            if (value != null)
            {
                if (!value.IsAbsoluteUri)
                    throw new ArgumentException("BaseImageUrl should be an absolute Uri");

                // treat local base URIs as directories when resolving relative paths
                if (value.IsFile && value.AbsolutePath[^1] != '/')
                    value = new Uri(value.AbsoluteUri + '/');
            }

            baseImageUri = value;
        }
    }
}
