/* Copyright (C) Olivier Nizet https://github.com/onizet/html2openxml
 * Licensed under the MIT License.
 * Please see the LICENSE file in the project root fo full license information
 */
using System.Globalization;

namespace HtmlToOpenXml;

/// <summary>
/// Represents an ARGB color.
/// </summary>
readonly partial struct HtmlColor : IEquatable<HtmlColor>
{
    private static readonly char[] hexDigits = {
        '0', '1', '2', '3', '4', '5', '6', '7',
        '8', '9', 'A', 'B', 'C', 'D', 'E', 'F'};

    /// <summary>
    /// Represents a color that is null.
    /// </summary>
    public static readonly HtmlColor Empty = new HtmlColor();
    /// <summary>
    /// Gets a system-defined color that has an ARGB value of #FF000000.
    /// </summary>
    public static readonly HtmlColor Black = FromArgb(0, 0, 0);


    public HtmlColor(double alpha, byte red, byte green, byte blue) : this()
    {
        A = alpha;
        R = red;
        G = green;
        B = blue;
    }

    /// <summary>
    /// Try to parse a value (RGB(A) or HSL(A), hexadecimal, or named color) to its RGB representation.
    /// </summary>
    /// <param name="span">The color to parse.</param>
    /// <param name="allowLegacyHex">True to support parsing of hexa digits without '#' prefix.</param>
    /// <returns>Returns <see cref="HtmlColor.Empty"/> if parsing failed.</returns>
    public static HtmlColor Parse(ReadOnlySpan<char> span, bool allowLegacyHex = false)
    {
        span = span.Trim();
        if (span.Length < 3)
            return Empty;

        // Is it in hexa?
        if (IsHexColor(span, allowLegacyHex))
        {
            return ParseHexa(span[0] == '#'? span.Slice(1) : span);
        }

        // RGB or RGBA
        if (span.StartsWith(['r','g','b'], StringComparison.OrdinalIgnoreCase))
        {
            return ParseRgb(span);
        }

        // HSL or HSLA
        if (span.StartsWith(['h','s','l'], StringComparison.OrdinalIgnoreCase))
        {
            return ParseHsl(span);
        }

        return GetNamedColor(span);
    }

    private static HtmlColor ParseHexa(ReadOnlySpan<char> span)
    {
        if (span.Length == 6)
        {
            if (span.Slice(0, 2).TryParseByte(NumberStyles.HexNumber, out var r) &&
                span.Slice(2, 2).TryParseByte(NumberStyles.HexNumber, out var g) &&
                span.Slice(4, 2).TryParseByte(NumberStyles.HexNumber, out var b))
            {
                return FromArgb(r, g, b);
            }
        }
        else if (span.Length == 3)
        {
            // #0FF --> #00FFFF
            ReadOnlySpan<char> rSpan = [span[0], span[0]];
            ReadOnlySpan<char> gSpan = [span[1], span[1]];
            ReadOnlySpan<char> bSpan = [span[2], span[2]];
            if (rSpan.TryParseByte(NumberStyles.HexNumber, out var r) &&
                gSpan.TryParseByte(NumberStyles.HexNumber, out var g) &&
                bSpan.TryParseByte(NumberStyles.HexNumber, out var b))
            {
                return FromArgb(r, g, b);
            }
        }
        else if (span.Length == 4)
        {
            // #f008 --> #FF0000 with alpha 53% (digits are expanded)
            ReadOnlySpan<char> rSpan = [span[0], span[0]];
            ReadOnlySpan<char> gSpan = [span[1], span[1]];
            ReadOnlySpan<char> bSpan = [span[2], span[2]];
            ReadOnlySpan<char> aSpan = [span[3], span[3]];
            if (rSpan.TryParseByte(NumberStyles.HexNumber, out var r) &&
                gSpan.TryParseByte(NumberStyles.HexNumber, out var g) &&
                bSpan.TryParseByte(NumberStyles.HexNumber, out var b) &&
                aSpan.TryParseByte(NumberStyles.HexNumber, out var alpha))
            {
                return FromArgb(alpha / 255d, r, g, b);
            }
        }
        else if (span.Length == 8)
        {
            if (span.Slice(0, 2).TryParseByte(NumberStyles.HexNumber, out var r) &&
                span.Slice(2, 2).TryParseByte(NumberStyles.HexNumber, out var g) &&
                span.Slice(4, 2).TryParseByte(NumberStyles.HexNumber, out var b) &&
                span.Slice(6, 2).TryParseByte(NumberStyles.HexNumber, out var alpha))
            {
                return FromArgb(alpha / 255d, r, g, b);
            }
        }

        return Empty;
    }

    private static HtmlColor ParseRgb(ReadOnlySpan<char> span)
    {
        int startIndex = span.IndexOf('('), endIndex = span.LastIndexOf(')');
        if (startIndex < 3 || endIndex == -1)
            return Empty;

        span = span.Slice(startIndex + 1, endIndex - startIndex - 1);
        Span<Range> tokens = stackalloc Range[5];
        var sep = span.IndexOf(',') > -1? ',' : ' ';
        var tokenCount = span.Split(tokens, sep, StringSplitOptions.RemoveEmptyEntries);
        if (tokenCount < 3) return Empty;

        Span<byte> rgb = stackalloc byte[3];
        if (!TryGetBytes(span, tokens, rgb))
            return Empty;

        return tokenCount switch
        {
            3 => FromArgb(1.0, rgb[0], rgb[1], rgb[2]),
            // r g b / a
            4 or 5 => span[tokens[tokenCount-1]].TryParseDouble(out var a)?
                FromArgb(a, rgb[0], rgb[1], rgb[2]) :
                Empty,
            _ => Empty
        };
    }

    private static HtmlColor ParseHsl(ReadOnlySpan<char> span)
    {
        int startIndex = span.IndexOf('('), endIndex = span.LastIndexOf(')');
        if (startIndex < 3 || endIndex == -1)
            return Empty;

        span = span.Slice(startIndex + 1, endIndex - startIndex - 1);
        Span<Range> tokens = stackalloc Range[4];
        var sep = span.IndexOf(',') > -1? ',' : ' ';
        var tokenCount = span.Split(tokens, sep, StringSplitOptions.RemoveEmptyEntries);
        if (tokenCount < 2) return Empty;

        Span<double> sl = stackalloc double[2];
        if (!TryGetPercents(span, tokens, 1, sl))
            return Empty;

        return tokenCount switch
        {
            3 => span[tokens[0]].TryParseDouble(out var hue)?
                FromHsl(1.0, hue, sl[0], sl[1]) :
                Empty,
            4 => span[tokens[3]].TryParseDouble(out var alpha) &&
                span[tokens[0]].TryParseDouble(out var hue)?
                FromHsl(alpha, hue, sl[0], sl[1]) :
                Empty,
            _ => Empty
        };
    }

    /// <summary>
    /// Shorthand for multiple byte.TryParse.
    /// </summary>
    private static bool TryGetBytes(ReadOnlySpan<char> span, Span<Range> ranges, Span<byte> values,
        NumberStyles numberStyles = NumberStyles.Integer)
    {
        for (int i = 0; i < values.Length; i++)
        {
            if (!span[ranges[i]].TryParseByte(numberStyles, out values[i]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Shorthand for multiple double.TryParse with percentage.
    /// </summary>
    private static bool TryGetPercents(ReadOnlySpan<char> span, Span<Range> ranges, int startIndex, Span<double> percents)
    {
        for (int i = 0; i < percents.Length; i++)
        {
            if (!span[ranges[i + startIndex]].TryParsePercent(out percents[i]))
                return false;
        }

        return true;
    }

    /// <summary>
    /// Creates a <see cref="HtmlColor"/> structure from the four RGB component values.
    /// </summary>
    /// <param name="red">The red component.</param>
    /// <param name="green">The green component.</param>
    /// <param name="blue">The blue component.</param>
    public static HtmlColor FromArgb(byte red, byte green, byte blue)
    {
        return FromArgb(1d, red, green, blue);
    }

    /// <summary>
    /// Creates a <see cref="HtmlColor"/> structure from the four ARGB component values.
    /// </summary>
    /// <param name="alpha">The alpha component (0.0-1.0).</param>
    /// <param name="red">The red component (0-255).</param>
    /// <param name="green">The green component (0-255).</param>
    /// <param name="blue">The blue component (0-255).</param>
    public static HtmlColor FromArgb(double alpha, byte red, byte green, byte blue)
    {
        if (alpha < 0.0 || alpha > 1.0)
            throw new ArgumentOutOfRangeException(nameof(alpha), alpha, "Alpha should be comprised between 0.0 and 1.0");

        return new HtmlColor(alpha, red, green, blue);
    }

    /// <summary>
    /// Convert a color using the HSL to RGB.
    /// </summary>
    /// <param name="alpha">The alpha component (0.0-1.0).</param>
    /// <param name="hue">The Hue component (0.0 - 360.0).</param>
    /// <param name="saturation">The saturation component (0.0 - 1.0).</param>
    /// <param name="luminosity">The luminosity component (0.0 - 1.0).</param>
    public static HtmlColor FromHsl(double alpha, double hue, double saturation, double luminosity)
    {
        if (alpha < 0.0 || alpha > 1.0)
            throw new ArgumentOutOfRangeException(nameof(alpha), alpha, "Alpha should be comprised between 0.0 and 1.0");

        if (hue < 0 || hue > 360)
            throw new ArgumentOutOfRangeException(nameof(hue), hue, "Hue should be comprised between 0° and 360°");

        if (saturation < 0 || saturation > 1)
            throw new ArgumentOutOfRangeException(nameof(saturation), saturation, "Saturation should be comprised between 0.0 and 1.0");

        if (luminosity < 0 || luminosity > 1)
            throw new ArgumentOutOfRangeException(nameof(luminosity), luminosity, "Brightness should be comprised between 0.0 and 1.0");

        if (saturation == 0)
        {
            return FromArgb(alpha, Convert.ToByte(luminosity * 255),
                Convert.ToByte(luminosity * 255), Convert.ToByte(luminosity * 255));
        }

        double fMax, fMid, fMin;
        int iSextant;

        if (0.5 < luminosity)
        {
            fMax = luminosity - (luminosity * saturation) + saturation;
            fMin = luminosity + (luminosity * saturation) - saturation;
        }
        else
        {
            fMax = luminosity + (luminosity * saturation);
            fMin = luminosity - (luminosity * saturation);
        }

        iSextant = (int) Math.Floor(hue / 60f);
        if (300f <= hue)
        {
            hue -= 360f;
        }
        hue /= 60f;
        hue -= 2f * (float) Math.Floor((iSextant + 1f) % 6f / 2f);
        if (0 == iSextant % 2)
        {
            fMid = hue * (fMax - fMin) + fMin;
        }
        else
        {
            fMid = fMin - hue * (fMax - fMin);
        }

        byte iMax = Convert.ToByte(fMax * 255);
        byte iMid = Convert.ToByte(fMid * 255);
        byte iMin = Convert.ToByte(fMin * 255);

        return iSextant switch
        {
            1 => FromArgb(alpha, iMid, iMax, iMin),
            2 => FromArgb(alpha, iMin, iMax, iMid),
            3 => FromArgb(alpha, iMin, iMid, iMax),
            4 => FromArgb(alpha, iMid, iMin, iMax),
            5 => FromArgb(alpha, iMax, iMin, iMid),
            _ => FromArgb(alpha, iMax, iMid, iMin),
        };
    }

    /// <summary>
    /// Tests whether the specified object is a HtmlColor structure and is equivalent to this color structure.
    /// </summary>
    public bool Equals(HtmlColor color)
    {
        return color.A == A && color.R == R && color.G == G && color.B == B;
    }

    /// <summary>
    /// Convert a .Net Color to a hex string.
    /// </summary>
    public string ToHexString()
    {
        // http://www.cambiaresearch.com/c4/24c09e15-2941-4ad2-8695-00b1b4029f4d/Convert-dotnet-Color-to-Hex-String.aspx

        byte[] bytes = [R, G, B];
        char[] chars = new char[bytes.Length * 2];
        for (int i = 0; i < bytes.Length; i++)
        {
            int b = bytes[i];
            chars[i * 2] = hexDigits[b >> 4];
            chars[i * 2 + 1] = hexDigits[b & 0xF];
        }
        return new string(chars);
    }

    /// <summary>
    /// Gets a representation of this color expressed in ARGB.
    /// </summary>
    public override string ToString()
    {
        return string.Format("A: {0:#0.##} R: {1:#0##} G: {2:#0##} B: {3:#0##}", A, R, G, B);
    }

#if NET8_0_OR_GREATER
    private static readonly System.Buffers.SearchValues<char> normalizedColourChars =
        System.Buffers.SearchValues.Create("0123456789ABCDEFabcdef");
#endif

    /// <summary>
    /// MathML accepts legacy hexa colour such as 'FF0000' (without the hex prefix),
    /// which is very common with generated editor.
    /// </summary>
    private static bool IsHexColor(ReadOnlySpan<char> span, bool supportHexaLegacy)
    {
        if (span[0] == '#')
        {
            if (!(span.Length is 4 or 7 or 5 or 9))
            {
                return false;
            }
            span = span.Slice(1);
        }
        else if (!supportHexaLegacy || !(span.Length is 3 or 6))
        {
            return false;
        }

        // assert this contains only whitelisted characters
#if NET8_0_OR_GREATER
        return span.IndexOfAnyExcept(normalizedColourChars) < 0;
#else
        foreach (char c in span)
        {
            bool isHex =
                (c >= '0' && c <= '9') ||
                (c >= 'A' && c <= 'F') ||
                (c >= 'a' && c <= 'f');

            if (!isHex)
                return false;
        }

        return true;
#endif
    }

    //____________________________________________________________________
    //

    /// <summary>Gets the alpha component value of this color structure.</summary>
    public double A { get; }
    /// <summary>Gets the red component value of this cColor structure.</summary>
    public byte R { get; }
    /// <summary>Gets the green component value of this color structure.</summary>
    public byte G { get; }
    /// <summary>Gets the blue component value of this color structure.</summary>
    public byte B { get; }

    /// <summary>
    /// Specifies whether this HtmlColor structure is uninitialized.
    /// </summary>
    public bool IsEmpty { get => A == 0 && R == 0 && G == 0 && B == 0; }
}
