/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root for full license information
 */

namespace HtmlToOpenXml.IO;

/// <summary>
/// Exception thrown when a resource exceeds the configured maximum allowed size.
/// </summary>
sealed class ResourceSizeLimitExceededException : IOException
{
    public ResourceSizeLimitExceededException(ulong maxSize)
        : base($"Resource exceeds the maximum allowed size of {maxSize} bytes.")
    {
    }

    public ResourceSizeLimitExceededException() : base()
    {
    }

    public ResourceSizeLimitExceededException(string message) : base(message)
    {
    }

    public ResourceSizeLimitExceededException(string message, Exception innerException) : base(message, innerException)
    {
    }

    public ResourceSizeLimitExceededException(string message, int hresult) : base(message, hresult)
    {
    }

}