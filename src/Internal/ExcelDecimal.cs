using System.Numerics;

namespace MacExcelReader.Internal;

/// <summary>
/// How Excel 1.x turns number text into a double, as its formula compiler, VALUE and typed entries do: the scanner
/// (<c>11.0d</c> in 1.00) keeps at most 14 significant digits, dropping the rest, and the interpreter's str2num (CODE 1,
/// <c>0x1D30</c>) builds them into a 64-bit integer and scales it by powers of ten from a table, in 64-bit arithmetic
/// whose carries and rounding are not exact. Every constant measured (the Typed Numbers sample) came out the nearest
/// double to its 14 digits, but the arithmetic is Excel's, so one that does not would too (spec §15.4).
/// </summary>
internal static class ExcelDecimal
{
    /// <summary>The most significant digits the scanner keeps.</summary>
    public const int MaxDigits = 14;

    // 10^1, 10^2, 10^4 … 10^256 and their reciprocals as Excel's table holds them: a binary exponent and a 64-bit
    // mantissa, the value mantissa / 2^64 × 2^exponent.
    private static readonly short[] s_positiveExponents = [4, 7, 14, 27, 54, 107, 213, 426, 851];

    private static readonly ulong[] s_positiveMantissas =
    [
        0xA000000000000000, 0xC800000000000000, 0x9C40000000000000, 0xBEBC200000000000, 0x8E1BC9BF04000000,
        0x9DC5ADA82B70B59E, 0xC2781F49FFCFA6D5, 0x93BA47C980E98CE0, 0xAA7EEBFB9DF9DE8E,
    ];

    private static readonly short[] s_negativeExponents = [-3, -6, -13, -26, -53, -106, -212, -425, -850];

    private static readonly ulong[] s_negativeMantissas =
    [
        0xCCCCCCCCCCCCCCCD, 0xA3D70A3D70A3D70A, 0xD1B71758E219652C, 0xABCC77118461CEFD, 0xE69594BEC44DE15B,
        0xCFB11EAD453994BA, 0xA87FEA27A539E9A5, 0xDDD0467C64BCE4A1, 0xC0314325637A193A,
    ];

    /// <summary>
    /// Reads number text the way the scanner does: digits with commas between them where <paramref name="commas"/>
    /// allows, a decimal point, an exponent (E, e, a sign and digits), and a trailing % where <paramref name="percent"/>
    /// allows. Returns the characters read, 0 if there is no number, or -1 for an exponent of 307 or more.
    /// </summary>
    public static int Scan(ReadOnlySpan<char> text, bool commas, bool percent, out double value)
    {
        value = 0;
        Span<byte> digits = stackalloc byte[MaxDigits];
        int count = 0, exponent = 0, i = 0;
        bool significant = false, any = false;
        while (i < text.Length && text[i] == '0')
        {
            i++;
            any = true;
        }

        // Whole digits: each counts towards the exponent, whether or not it is kept.
        while (i < text.Length && char.IsAsciiDigit(text[i]))
        {
            significant = true;
            any = true;
            exponent++;
            if (count < MaxDigits)
            {
                digits[count++] = (byte)(text[i] - '0');
            }

            i++;
            if (commas && i < text.Length && text[i] == ',')
            {
                i++;
            }
        }

        if (i < text.Length && text[i] == '.')
        {
            i++;

            // Zeros straight after the point, before any significant digit, move the exponent down.
            while (!significant && i < text.Length && text[i] == '0')
            {
                exponent--;
                i++;
                any = true;
            }

            while (i < text.Length && char.IsAsciiDigit(text[i]))
            {
                any = true;
                if (count < MaxDigits)
                {
                    digits[count++] = (byte)(text[i] - '0');
                }

                i++;
            }
        }

        if (!any)
        {
            return 0;
        }

        if (i < text.Length && (text[i] | 0x20) == 'e')
        {
            int at = i + 1;
            bool negative = false;
            if (at < text.Length && text[at] is '+' or '-')
            {
                negative = text[at] == '-';
                at++;
            }

            int start = at, power = 0;
            while (at < text.Length && char.IsAsciiDigit(text[at]) && power < 10000)
            {
                power = power * 10 + (text[at] - '0');
                at++;
            }

            if (at == start)
            {
                return 0;
            }

            exponent += negative ? -power : power;
            i = at;
        }

        if (percent && i < text.Length && text[i] == '%')
        {
            exponent -= 2;
            i++;
        }

        if (Math.Abs(exponent) >= 307)
        {
            return -1;
        }

        value = ToDouble(digits[..count], exponent);
        return i;
    }

    /// <summary>
    /// str2num: the value 0.d₁d₂…dₙ × 10^<paramref name="exponent"/> of at most 14 digits, as Excel works it out.
    /// </summary>
    public static double ToDouble(ReadOnlySpan<byte> digits, int exponent)
    {
        ulong mantissa = 0;
        foreach (byte digit in digits)
        {
            mantissa = mantissa * 10 + digit;
        }

        if (mantissa == 0)
        {
            return 0;
        }

        // Up by tens until the top word reaches 0x19990000, then normalised so the top bit is set.
        int scale = exponent - digits.Length;
        while ((mantissa >> 32) < 0x19990000)
        {
            mantissa *= 10;
            scale--;
        }

        int binary = 64;
        int shift = BitOperations.LeadingZeroCount(mantissa);
        mantissa <<= shift;
        binary -= shift;

        // Times the powers of ten for each bit of the decimal exponent, smallest first.
        bool down = scale < 0;
        var exponents = down ? s_negativeExponents : s_positiveExponents;
        var mantissas = down ? s_negativeMantissas : s_positiveMantissas;
        for (int bit = 0, rest = Math.Abs(scale); rest != 0 && bit < exponents.Length; bit++, rest >>= 1)
        {
            if ((rest & 1) != 0)
            {
                Multiply(ref mantissa, ref binary, mantissas[bit], exponents[bit]);
            }
        }

        return Round(mantissa, binary);
    }

    // The table multiply (0x248C): a schoolbook product of 16-bit words, each partial product added into a 32-bit
    // column that passes a carry one word up and no further; then the top 64 bits, normalised, rounded up only when
    // what is dropped is at least a half and the last bit kept is odd.
    private static void Multiply(ref ulong mantissa, ref int binary, ulong factor, int factorExponent)
    {
        Span<ushort> words = stackalloc ushort[16];
        words.Clear();
        var m = words[8..12];
        var t = words[12..];
        for (int i = 0; i < 4; i++)
        {
            m[i] = (ushort)(mantissa >> (48 - 16 * i));
            t[i] = (ushort)(factor >> (48 - 16 * i));
        }

        words = words[..8];
        for (int column = 6; column >= 0; column--)
        {
            int first = Math.Max(0, column - 3), last = Math.Min(3, column);
            for (int i = first; i <= last; i++)
            {
                uint product = (uint)m[i] * t[column - i];
                uint sum = ((uint)words[column] << 16 | words[column + 1]) + product;
                // The carry goes one word up; out of the top column it is lost (it lands in the stack frame).
                if (sum < product && column > 0)
                {
                    words[column - 1]++;
                }

                words[column] = (ushort)(sum >> 16);
                words[column + 1] = (ushort)sum;
            }
        }

        ulong high = (ulong)words[0] << 48 | (ulong)words[1] << 32 | (ulong)words[2] << 16 | words[3];
        uint low = (uint)(words[4] << 16 | (words[5] | words[6] | words[7]));
        binary += factorExponent;
        if ((long)high >= 0)
        {
            binary--;
            high = high << 1 | low >> 31;
            low <<= 1;
        }

        if (low >= 0x80000000 && (high & 1) != 0)
        {
            high++;
            if (high == 0)
            {
                binary++;
                high = 1UL << 63;
            }
        }

        mantissa = high;
    }

    // To a double (0x1D96): the hidden bit dropped, then rounded by adding 0x7FE to the 12 bits that go, with 0x400 more
    // when the last bit kept is odd.
    private static double Round(ulong mantissa, int binary)
    {
        int exponent = binary + 0x3FE;
        if (exponent < 0)
        {
            return 0;
        }

        ulong fraction = mantissa << 1;
        fraction |= (fraction & 0x1000) >> 2;
        ulong rounded = fraction + 0x7FE;
        if (rounded < fraction)
        {
            exponent++;
        }

        if (exponent == 0)
        {
            return 0;
        }

        return BitConverter.UInt64BitsToDouble(((ulong)exponent << 52) | (rounded >> 12));
    }
}
