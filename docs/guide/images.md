---
lang: en-US
title: Image and Asset Processing Guide
description: Configure image embedding, external links, resource retrieval, and safe handling of untrusted HTML.
---

# Image and Asset Processing

HtmlToOpenXml converts HTML image references into images embedded in, or linked from, a Word document. Images can come from inline data URIs, HTTP(S) resources, or local files when explicitly enabled.

If you convert HTML from an untrusted source, review [Security considerations](#security-considerations) before enabling resource retrieval. The built-in safeguards limit some risks, but **HtmlToOpenXml is not a network security boundary or a complete SSRF defense**.

## Quick decision guide

| Scenario | Recommended approach |
| :--- | :--- |
| Inline images only | Use `ImageProcessingMode.EmbedDataUriOnly`; no external images are fetched. |
| Ordinary HTTP(S) images | Use `DefaultWebRequest` with its size and timeout limits. |
| Authenticated HTTP(S) images | Supply a configured `HttpClient` to `DefaultWebRequest`. |
| Local images | Explicitly set `AllowLocalFiles = true`, only for trusted content and paths. |
| Relative image URLs | Configure `DefaultWebRequest.BaseImageUrl`. |
| Strict network or host restrictions | Supply a custom `IWebRequest` and enforce application-specific policies. |
| No resource retrieval | Use `OfflineWebRequest`; choose an image-processing mode appropriate to whether inline images should be retained. |

## Image processing modes

Set `HtmlConverter.ImageProcessing` to control how image references are handled.

| Mode | Behavior | Typical use |
| :--- | :--- | :--- |
| `Embed` (default) | Retrieves supported external images and embeds their content in the document. Also processes inline data URIs. | Portable, self-contained documents. |
| `LinkExternal` | Creates an external image relationship **without downloading** the image. The target must remain accessible to the document viewer. | Smaller documents whose images are hosted elsewhere. |
| `EmbedDataUriOnly` | Processes inline data URI images and skips external image references. | Converting untrusted HTML without network or filesystem image retrieval. |

> **Security note:** `LinkExternal` avoids downloads during conversion, but the resulting Word document contains external references that a viewer may later attempt to resolve. Use `EmbedDataUriOnly` or remove external image references if that is unacceptable.

## Supported image sources and formats

The library supports image formats such as `bmp`, `emf`, `gif`, `ico`, `jp2`, `jpe`, `jpeg`, `pcx`, `png`, `svg`, `tif`, and `tiff`, subject to the capabilities of the target OpenXML format and the image-processing pipeline. Unsupported formats such as WebP can be converted using a custom resource loader.

### Inline assets (data URIs)

Embed Base64 image data directly in HTML:

```html
<img src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAUA..." alt="Red dot" />
```

Data URIs do not require network access. **`DefaultWebRequest.MaxResourceSize` does not limit inline data URIs**, which are decoded by the image-processing pipeline. If accepting untrusted HTML, also constrain input size and resource consumption at the application boundary.

### External downloads (network and disk)

When an image uses an HTTP(S) or file URL, the converter delegates retrieval to an `IWebRequest` implementation. `DefaultWebRequest` supports HTTP and HTTPS by default. Local `file://` access requires explicit opt-in.

For relative image references, configure a base URL:

```csharp
var loader = new DefaultWebRequest
{
    BaseImageUrl = new Uri("https://assets.example.com/reports/")
};

var converter = new HtmlConverter(mainPart, loader);
```

Use an absolute base URI. Be aware that resolving a relative reference against a base URL does **not** establish that the resulting destination is trusted. For untrusted HTML, validate the resolved destination as part of your application's policy.

## DefaultWebRequest safeguards

`DefaultWebRequest` includes basic controls to reduce accidental or excessive resource access.

| Property | Default | Behavior |
| :--- | :--- | :--- |
| `AllowLocalFiles` | `false` | Refuses local file resources unless explicitly enabled. |
| `MaxResourceSize` | `10 * 1024 * 1024` (10 MiB) | Limits the number of bytes downloaded per resource; set to `0` to disable. |
| `Timeout` | `TimeSpan.FromSeconds(30)` | Limits an HTTP request, including consumption of the response body; use `System.Threading.Timeout.InfiniteTimeSpan` to disable. |
| `BaseImageUrl` | Not set | Resolves relative image references. When set to a **local** directory, also restricts local file access to that directory and its subdirectories. |

For example:

```csharp
var loader = new DefaultWebRequest
{
    AllowLocalFiles = false,
    MaxResourceSize = 5UL * 1024 * 1024,
    Timeout = TimeSpan.FromSeconds(15),
    BaseImageUrl = new Uri("https://assets.example.com/")
};

var converter = new HtmlConverter(mainPart, loader);
```

When `AllowLocalFiles` is enabled and `BaseImageUrl` points to a local directory, **local file access is restricted to that directory and its subdirectories**. Paths that resolve outside this directory, including those using "../" traversal or absolute file URLs, are rejected.

```csharp
var loader = new DefaultWebRequest
{
    AllowLocalFiles = true,
    BaseImageUrl = new Uri("file:///home/user/images/")
};
```

For this configuration:

- `logo.png` and `icons/logo.png` are allowed.
- `../secret.txt` and `file:///etc/passwd` are rejected.

If `BaseImageUrl` is not set or points to an HTTP(S) address, no directory restriction is applied to explicitly allowed files.

This protection valides normalized paths but does not resolve symbolic links. Application processing untrusted content should not rely on it as a complete file system security boundary.

The download limit is enforced while reading the response body, rather than relying solely on the HTTP `Content-Length` header. Resources that exceed the limit are rejected. Downloaded content is provided as a seekable stream so image metadata can be inspected and the stream rewound before embedding.

The size limit is a **transfer/resource-byte limit**, not a decoded-pixel or memory-use limit. Highly compressed images can require substantially more memory when decoded. The default loader's limits also do not automatically apply to custom `IWebRequest` implementations.

### Built-in HTTP client and caller-provided clients

The HTTP client owned by `DefaultWebRequest` is configured without automatic redirects or cookies. This avoids silently following a redirect to another destination and sharing cookies across resource requests. Some image URLs that depend on redirects will therefore not load with the built-in client.

If you supply your own `HttpClient`, its handler configuration, authentication, proxy, cookies, and redirect behavior remain under **your** control. HtmlToOpenXml does not modify the supplied client's default headers or handler settings.

```csharp
// Configure the client and its handler in your application.
var loader = new DefaultWebRequest(myHttpClient)
{
    MaxResourceSize = 10UL * 1024 * 1024,
    Timeout = TimeSpan.FromSeconds(30)
};

var converter = new HtmlConverter(mainPart, loader);
```

The loader's per-request timeout is separate from `HttpClient.Timeout`. A caller-supplied client can have additional limits of its own.

## Security considerations

**Treat image URLs in untrusted HTML as untrusted network requests.** An attacker may use `<img src="..">` to probe internal services, cloud metadata endpoints, or local resources. Preventing such requests requires controls that depend on the environment where your application runs.

`AllowLocalFiles = false`, local directory restriction, a download-size limit, a timeout, and disabled automatic redirects reduce exposure, but **they do not prevent direct requests to private or otherwise sensitive network addresses**. `DefaultWebRequest` does not provide a host allowlist, private-address filtering, or a complete defense against server-side request forgery (SSRF).

### Recommended defenses for untrusted HTML

Choose controls appropriate to your deployment:

1. **Avoid fetching external images when possible.** Use `ImageProcessingMode.EmbedDataUriOnly`, or use `OfflineWebRequest` when no resource retrieval is desired. Note that embedded data URIs still need input-size controls.
2. **Allowlist trusted destinations.** In a custom `IWebRequest`, allow only approved hostnames (and, where relevant, ports and schemes). Prefer an explicit allowlist over trying to blacklist every unsafe hostname.
3. **Restrict network destinations.** Block loopback, private, link-local, cloud metadata, and other non-public addresses unless specifically required. Validate the **actual connection destination**, not just an earlier DNS lookup, to avoid DNS-rebinding gaps.
4. **Validate every redirect.** If your custom HTTP handler follows redirects, reapply destination checks to every hop and cap the redirect count. Disabling automatic redirects is simpler when redirects are unnecessary.
5. **Enforce egress controls outside the library.** Use firewall rules, network policies, or an outbound proxy that prevents the conversion service from reaching sensitive networks. Application checks alone are not a complete boundary.
6. **Bound resource consumption.** Set appropriate download-size and timeout limits, constrain HTML/data-URI input size, and consider decoded-image dimensions and total resources per conversion.
7. **Protect credentials and local files.** Avoid forwarding authorization headers or cookies to arbitrary destinations. Be careful with signed URLs in logs and diagnostics. Keep `AllowLocalFiles` disabled for untrusted HTML unless local access is necessary, and use a dedicated image directory without symbolic links to sensitive locations.

These are **application-level security policies**, not guarantees provided by HtmlToOpenXml. Applications requiring strict SSRF protection should implement and test their own `IWebRequest` or use a dedicated, restricted resource-fetching service.

### Offline conversion

To process inline data URI images while skipping external image references:

```csharp
var converter = new HtmlConverter(mainPart, OfflineWebRequest.Instance)
{
    ImageProcessing = ImageProcessingMode.EmbedDataUriOnly
};
```

If you must prevent even embedded image processing, remove image elements or reject them in your application's HTML validation step.

## Customizing downloads with IWebRequest

Implement `HtmlToOpenXml.IO.IWebRequest` when you need non-standard protocols, domain allowlisting, authentication rules, content transformation, or other application-specific controls:

```csharp
var converter = new HtmlConverter(mainPart, myCustomDownloader);
```

A custom loader is responsible for its own security and resource policies. It should return readable, **seekable** streams because the image-processing pipeline inspects image headers, rewinds streams, and copies the complete content into the OpenXML package.

### Dynamic format transformation (WebP example)

If the source format is unsupported, a derived loader can convert it to PNG. The following illustrates the extension point using ImageSharp; add the corresponding ImageSharp package and imports in your application.

```csharp
class WebPWebRequest : DefaultWebRequest
{
    protected override async Task<Resource?> DownloadHttpFile(
        Uri requestUri, CancellationToken cancellationToken)
    {
        var resource = await base.DownloadHttpFile(requestUri, cancellationToken);
        if (resource?.Content is null ||
            !requestUri.AbsolutePath.EndsWith(".webp", StringComparison.OrdinalIgnoreCase))
            return resource;

        using var image = await SixLabors.ImageSharp.Image.LoadAsync(
            resource.Content, cancellationToken);

        var converted = new MemoryStream();
        try
        {
            await image.SaveAsPngAsync(converted, cancellationToken);
            converted.Position = 0;
            resource.Content.Dispose();
            resource.Content = converted;
            resource.Headers["Content-Type"] = "image/png";
            return resource;
        }
        catch
        {
            converted.Dispose();
            resource.Dispose();
            throw;
        }
    }
}

var converter = new HtmlConverter(mainPart, new WebPWebRequest());
await converter.ParseBody("<img src='https://example.com/sample.webp'>");
```

This is an illustration, not a complete production image-transcoding policy. Consider decoded dimensions, memory use, and output size in addition to the source download limit.

## Image failure diagnostics

When image retrieval or processing fails, HtmlToOpenXml can report a diagnostic associated with the source HTML element. For example, a resource rejected by the default loader's size limit can be reported with the `ResourceTooLarge` outcome.

This outcome describes an enforced size-limit failure; it is not a promise that every custom `IWebRequest` reports size-limit failures in the same way. Other failures may be reported as unavailable resources, invalid data, unsupported formats, or processing failures. Applications can use diagnostics to explain missing images without exposing sensitive full URLs in telemetry.

## Metadata and sizing controls

- **Alternative text:** The `alt` attribute supplies an accessible description for images.
- **Dimensions:** Use `width` and `height` attributes or CSS dimensions. When only one dimension is supplied, the converter can preserve the image's aspect ratio. Without explicit dimensions, it attempts to detect the original image size.
- **Captions:** Use `<figure>` and `<figcaption>` to associate a caption with an image.
- **SVG descriptions:** Use `<title>` and `<desc>` inside SVG content to provide descriptive metadata.

The converter normally constrains images to the available page width, although explicit sizing and layout can affect the result.

## Styling and layout support

The library interprets image-related HTML and CSS styling, including:

- **Borders:** `border`, `border-style`, `border-width`, and `border-color`.
  - `border-style`: `dotted`, `dashed`, `solid`, `double`, `inset`, `outset`, or `none`.
  - `border-width`: pixel values or keywords such as `medium`, `thick`, and `thin`.
- **Scaling:** Widths and heights can be expressed in pixels or percentages, subject to the surrounding Word layout.
- **Page width**: Images are automatically constrained to the available page width and will never overflow it.
