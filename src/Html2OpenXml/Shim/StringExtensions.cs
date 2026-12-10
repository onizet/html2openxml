/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root fo full license information
 */

#if !NET8_0_OR_GREATER

namespace System;

/// <summary>
/// Polyfill helper class to provide extension methods for <see cref="string"/>.
/// </summary>
static partial class StringExtensions
{
    /// <summary>
    /// Determines whether this string instance starts with the specified character.
    /// </summary>
    /// <param name="str">The string instance.</param>
    /// <param name="value">The character to compare.</param>
    /// <returns>true if value matches the beginning of this string; otherwise, false.</returns>
    public static bool StartsWith(this string str, char value)
    {
        if (string.IsNullOrEmpty(str))
            return false;
        return str[0] == value;
    }
}
#endif
