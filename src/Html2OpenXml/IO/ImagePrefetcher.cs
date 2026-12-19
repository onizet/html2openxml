/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */
using System.Collections.Concurrent;
using DocumentFormat.OpenXml.Packaging;
using HtmlToOpenXml.Telemetry;

namespace HtmlToOpenXml.IO;

interface IImageLoader
{
    /// <summary>
    /// Processes an HTML image according to the configured image processing mode.
    /// </summary>
    /// <returns>The image metadata, or <see langword="null"/> if the image cannot be processed.</returns>
    Task<HtmlImageInfo?> Download(
        AngleSharp.Html.Dom.IHtmlImageElement element,
        CancellationToken cancellationToken);
}

/// <summary>
/// Retrieves, embeds, or links images and provides their metadata.
/// </summary>
sealed class ImagePrefetcher<T> : ImagePrefetcherBase, IImageLoader
    where T: OpenXmlPartContainer, ISupportedRelationship<ImagePart>
{
    private readonly T hostingPart;
    private readonly IWebRequest resourceLoader;
    private readonly ConcurrentDictionary<string, HtmlImageInfo> prefetchedImages;
    private readonly object lockObject = new();
    private readonly ImageProcessingMode processingMode;


    /// <summary>
    /// Constructor.
    /// </summary>
    /// <param name="hostingPart">The image will be linked to that hosting part.
    /// Images are not shared between header, footer and body.</param>
    /// <param name="resourceLoader">Service to resolve an image.</param>
    /// <param name="processingMode">Specifies how images should be processed (embed, link, or data URI only).</param>
    public ImagePrefetcher(T hostingPart, IWebRequest resourceLoader, ImageProcessingMode processingMode = ImageProcessingMode.Embed)
    {
        this.hostingPart = hostingPart;
        this.resourceLoader = resourceLoader;
        this.processingMode = processingMode;
        this.prefetchedImages = [];
    }

    //____________________________________________________________________
    //
    // Public Functionality

    /// <inheritdoc/>
    public async Task<HtmlImageInfo?> Download(AngleSharp.Html.Dom.IHtmlImageElement element, CancellationToken cancellationToken)
    {
        string? src = element.GetAttribute("src");
        if (src == null)
            return null;

        // Check if image is already cached using thread-safe operation
        if (prefetchedImages.TryGetValue(src, out var iinfo))
            return ReferenceEquals(iinfo, HtmlImageInfo.Failed)? null : iinfo;

        // Bug reported by Erik2014. Inline 64 bit images can be too big and Uri.TryCreate will fail silently with a SizeLimit error.
        // To circumvent this buffer size, we will work either on the Uri, either on the original src.
        if (DataUri.IsDataUri(src))
        {
            iinfo = ReadDataUri(element, src);
        }
        // Handle external images based on processing mode
        else if (processingMode == ImageProcessingMode.EmbedDataUriOnly)
        {
            // Skip external images entirely
            return null;
        }
        else
        {
            if (!AngleSharpExtensions.TryParseUrl(src, UriKind.RelativeOrAbsolute, out var imageUri))
            {
                ConversionDiagnostics.Report(element,
                    HtmlToOpenXmlTelemetry.Events.ImageFailed,
                    HtmlToOpenXmlTelemetry.Outcomes.InvalidData,
                    "The image source is not a valid URI");
            }
            else if (processingMode == ImageProcessingMode.LinkExternal)
            {
                // Create external link without downloading
                iinfo = CreateExternalImageLink(element, imageUri);
            }
            else
            {
                // Default: Download and embed
                iinfo = await DownloadRemoteImage(element, imageUri, cancellationToken).ConfigureAwait(false);
            }
        }

        // Add to cache using thread-safe operation
        prefetchedImages.TryAdd(src, iinfo ?? HtmlImageInfo.Failed);

        return iinfo;
    }

    /// <summary>
    /// Download the image and try to guess its format type.
    /// </summary>
    private async Task<HtmlImageInfo?> DownloadRemoteImage(AngleSharp.Dom.IElement element, Uri imageUri, CancellationToken cancellationToken)
    {
        if (imageUri.IsAbsoluteUri && !resourceLoader.SupportsProtocol(imageUri.Scheme))
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ResourceUnavailable,
                "The image URI scheme is not supported by the resource loader");

            return null;
        }

        Resource? response;
        try
        {
            response = await resourceLoader.FetchAsync(imageUri, cancellationToken).ConfigureAwait(false);
        }
        catch (ResourceSizeLimitExceededException exc)
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ResourceTooLarge,
                "The image exceeded the enforced size limit", exc);

            return null;
        }
        catch (Exception exc) when (exc is not OperationCanceledException)
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ResourceUnavailable,
                "The image resource could not be retrieved", exc);

            throw;
        }

        using (response)
        {
            if (response?.Content == null || !response.Content.CanRead)
            {
                ConversionDiagnostics.Report(element,
                    HtmlToOpenXmlTelemetry.Events.ImageFailed,
                    HtmlToOpenXmlTelemetry.Outcomes.ResourceUnavailable,
                    "The image resource is unavailable or cannot be read");

                return null;
            }

            // For requested url with no filename, we need to read the media mime type if provided
            response.Headers.TryGetValue("Content-Type", out var mime);

            if (!TryInspectMimeType(mime, out PartTypeInfo type)
                && !TryGuessTypeFromUri(imageUri, out type)
                && !TryGuessTypeFromStream(response.Content, out type))
            {
                ConversionDiagnostics.Report(element,
                    HtmlToOpenXmlTelemetry.Events.ImageFailed,
                    HtmlToOpenXmlTelemetry.Outcomes.UnsupportedFormat,
                    "The image format could not be determined");

                return null;
            }

            try
            {
                return SaveImageAssert(type, response.Content.CopyTo);
            }
            catch (Exception exc) when (exc is not OperationCanceledException)
            {
                ConversionDiagnostics.Report(element,
                    HtmlToOpenXmlTelemetry.Events.ImageFailed,
                    HtmlToOpenXmlTelemetry.Outcomes.ProcessingFailed,
                    "The image could not be embedded in the document", exc);

                return null;
            }
        }
    }

    /// <summary>
    /// Create an external relationship to an image without downloading it.
    /// </summary>
    private HtmlImageInfo? CreateExternalImageLink(AngleSharp.Dom.IElement element, Uri imageUri)
    {
        // Resolve relative URIs if possible (only for DefaultWebRequest which has BaseImageUrl)
        if (!imageUri.IsAbsoluteUri && resourceLoader is DefaultWebRequest defaultWebRequest
            && defaultWebRequest.BaseImageUrl != null)
        {
            /* With baseUri= "https://example.com/reports/"
              "/images/logo.png" -> https://example.com/images/logo.png
              "./images/logo.png" -> https://example.com/reports/image/logo.png
             */
            imageUri = new Uri(defaultWebRequest.BaseImageUrl, imageUri);
        }

        // Only create external links for absolute URIs with supported protocols
        if (!imageUri.IsAbsoluteUri || !resourceLoader.SupportsProtocol(imageUri.Scheme))
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ResourceUnavailable,
                "The image URI cannot be resolved or its scheme is unsupported");

            return null;
        }

        // Generate a unique GUID-based relationship ID for the external relationship
        string relationshipId = $"imgext_{Guid.NewGuid():N}";

        // Create external relationship
        try
        {
            lock (lockObject)
            {
                hostingPart.AddExternalRelationship(
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
                    imageUri,
                    relationshipId);
            }
        }
        catch (Exception exc) when (exc is not OperationCanceledException)
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ProcessingFailed,
                "The external image relationship could not be created", exc);

            return null;
        }

        // Return image info with external flag set
        // Note: Size will be empty as we don't download the image
        return new HtmlImageInfo(relationshipId) {
            IsExternal = true,
            Size = Size.Empty,
            TypeInfo = ImagePartType.Png // Default type, actual type doesn't matter for external links
        };
    }

    /// <summary>
    /// Parse the Data inline image.
    /// </summary>
    private HtmlImageInfo? ReadDataUri(AngleSharp.Dom.IElement element, string src)
    {
        if (!DataUri.TryCreateImage(src, out var dataUri) || dataUri.Data is null)
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.InvalidData,
                "The image data URI is malformed or cannot be decoded");

            return null;
        }
        if (!TryInspectMimeType(dataUri.MimeType, out PartTypeInfo type))
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.UnsupportedFormat,
                $"The image MIME type {dataUri.MimeType} is not supported");

            return null;
        }

        try
        {
            return SaveImageAssert(type, stream => stream.Write(dataUri.Data, 0, dataUri.Data.Length));
        }
        catch (Exception exc) when (exc is not OperationCanceledException)
        {
            ConversionDiagnostics.Report(element,
                HtmlToOpenXmlTelemetry.Events.ImageFailed,
                HtmlToOpenXmlTelemetry.Outcomes.ProcessingFailed,
                "The image could not be embedded in the document", exc);

            return null;
        }
    }

    private HtmlImageInfo SaveImageAssert(PartTypeInfo type, Action<Stream> writeImage)
    {
        ImagePart ipart;
        string relationshipId = $"img_{Guid.NewGuid():N}";
        lock (lockObject)
        {
            ipart = hostingPart.AddImagePart(type, relationshipId);
        }

        try
        {
            Size originalSize;
            using (var outputStream = ipart.GetStream(FileMode.Create))
            {
                writeImage(outputStream);
                outputStream.Seek(0L, SeekOrigin.Begin);
                originalSize = GetImageSize(outputStream);
            }

            string partId = hostingPart.GetIdOfPart(ipart);
            return new HtmlImageInfo(partId) {
                TypeInfo = type,
                Size = originalSize
            };
        }
        catch
        {
            lock (lockObject)
            {
                // revoke this imagePart as we failed to persist its binary content
                hostingPart.DeletePart(ipart);
            }

            throw;
        }
    }
}
