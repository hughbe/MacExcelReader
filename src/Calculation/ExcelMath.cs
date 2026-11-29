namespace MacExcelReader;

/// <summary>
/// Excel 1.00's mathematical functions (<c>49.00</c>–<c>49.06</c>, <c>4a.05</c>–<c>4a.07</c>): native code built from the
/// interpreter's IEEE operations and constant tables, so not correctly rounded (docs/Calculation.md).
/// </summary>
internal static class ExcelMath
{
    /// <summary>
    /// The square root (<c>49.00</c> in 1.00): a 32-bit estimate g of √x, from a linear guess refined by Newton steps
    /// in 16-bit integer division, then one Newton step in doubles, (x/g + g)/2. The last step from a 32-bit estimate
    /// can leave the result a unit in the last place low: SQRT(2) is <c>3FF6A09E667F3BCC</c>.
    /// </summary>
    public static double Sqrt(ref ExcelArithmetic arithmetic, double x)
    {
        if (x == 0 || double.IsSubnormal(x))
        {
            return x;
        }

        if (x < 0)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        // x = m × 2^k with m a 48-bit fraction in [0.5, 1), or [0.25, 0.5) once k is made even; the mantissa's last
        // five bits are dropped.
        ulong bits = BitConverter.DoubleToUInt64Bits(x);
        int k = (int)(bits >> 52) - 0x3FE;
        ulong m = (1UL << 47) | ((bits & 0xFFFFFFFFFFFFFUL) >> 5);
        if ((k & 1) != 0)
        {
            k++;
            m >>= 1;
        }

        uint high = (uint)(m >> 16);
        uint estimate = high >= 0xFFFE0000 ? high << 1 : Estimate(high, (ushort)m);
        double g = BitConverter.UInt64BitsToDouble(((ulong)(0x3FE + k / 2) << 52) | ((ulong)estimate << 20));
        return arithmetic.Add(arithmetic.Divide(x, g), g) / 2;
    }

    // 2√m in 32-bit fixed point, its leading 1 dropped: a linear guess at √m from m's top 16 bits, two Newton steps in
    // 16 bits, and a third that divides all 48 bits of m for a 32-bit quotient.
    private static uint Estimate(uint high, ushort low)
    {
        uint guess = Math.Min(0xFFFF, ((0xAFB1 * (high >> 16)) >> 16) + 0x57D8);
        guess = (guess + Quotient(high & 0xFFFF0000, guess)) >> 1;
        guess = (((guess + Quotient(high, guess) + 1) & 0xFFFF) >> 1) | 0x8000;
        uint top = Quotient(high, guess);
        uint remainder = high % guess;
        uint bottom = ((remainder << 16) | low) / guess;
        return (((guess + top) & 0xFFFF) << 16) | (bottom & 0xFFFF);
    }

    // A 32-by-16-bit division's quotient as the 68000 leaves it in the low word: the dividend's low word when the
    // quotient does not fit in 16 bits.
    private static uint Quotient(uint dividend, uint divisor)
    {
        uint quotient = dividend / divisor;
        return quotient > 0xFFFF ? dividend & 0xFFFF : quotient;
    }

    public static double Ln(ref ExcelArithmetic arithmetic, double x)
    {
        if (x <= 0)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        return arithmetic.Round(Math.Log(x));
    }

    public static double Log10(ref ExcelArithmetic arithmetic, double x)
    {
        if (x <= 0)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        return arithmetic.Round(Math.Log10(x));
    }

    public static double Exp(ref ExcelArithmetic arithmetic, double x) => arithmetic.Round(Math.Exp(x));

    public static double Sin(ref ExcelArithmetic arithmetic, double x) => Trig(ref arithmetic, x, Math.Sin);

    public static double Cos(ref ExcelArithmetic arithmetic, double x) => Trig(ref arithmetic, x, Math.Cos);

    public static double Tan(ref ExcelArithmetic arithmetic, double x) => Trig(ref arithmetic, x, Math.Tan);

    public static double Atan(ref ExcelArithmetic arithmetic, double x) => arithmetic.Round(Math.Atan(x));

    public static double Asin(ref ExcelArithmetic arithmetic, double x)
    {
        if (Math.Abs(x) > 1)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        return arithmetic.Round(Math.Asin(x));
    }

    public static double Acos(ref ExcelArithmetic arithmetic, double x)
    {
        if (Math.Abs(x) > 1)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        return arithmetic.Round(Math.Acos(x));
    }

    public static double Atan2(ref ExcelArithmetic arithmetic, double x, double y)
    {
        if (x == 0 && y == 0)
        {
            arithmetic.DivideByZero = true;
            return 0;
        }

        return arithmetic.Round(Math.Atan2(y, x));
    }

    // Excel reduces the argument with a π more precise than a double, and from somewhere between 1E8 and 1E9 the
    // result is #NUM! (docs/Calculation.md).
    private static double Trig(ref ExcelArithmetic arithmetic, double x, Func<double, double> function)
    {
        if (Math.Abs(x) >= 1E9)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        return arithmetic.Round(function(x));
    }
}
