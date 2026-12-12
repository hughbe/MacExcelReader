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

    // ln 2 in two parts, the first with few enough bits that n times it is exact (Cody and Waite).
    private const double Ln2High = 0.693359375;
    private static readonly double Ln2Low = Bits(0xBF2BD0105C610CA8);

    // ln((1 + z/2)/(1 - z/2)) = z + z·w·A(w)/B(w), w = z², on |z| ≤ 0.34 (Cody and Waite's coefficients).
    private static readonly double[] s_lnNumerator = [Bits(0xBFE94415B356BD29), Bits(0x4030624A2016AFED), Bits(0xC05007FF12B3B59A)];

    private static readonly double[] s_lnDenominator = [1, Bits(0xC041D5804B67CE0F), Bits(0x40738083FA15267E), Bits(0xC0880BFE9C0D9077)];

    private static double Bits(ulong bits) => BitConverter.UInt64BitsToDouble(bits);

    /// <summary>
    /// The natural logarithm (<c>49.01</c> in 1.00): Cody and Waite's, x = f × 2^n with f in [√½, √2) and
    /// ln f = z + z·w·A(w)/B(w) for z = 2(f − 1)/(f + 1), carried out with extra precision: z is worked out again from f
    /// and z split into a high part (their leading bits) and the rest, and n·ln 2 is added back in two parts.
    /// </summary>
    public static double Ln(ref ExcelArithmetic arithmetic, double x)
    {
        // Zero, a negative or a denormal number raises the flag and comes back as it is (49.01 tests the top word's
        // sign and exponent first), so NPER(-1,…), dividing by ln 0, is #DIV/0! and NPER(-2.5,…) #NUM! (`Calc Sweep`).
        if (x <= 0 || double.IsSubnormal(x))
        {
            arithmetic.Invalid = true;
            return x;
        }

        ulong bits = BitConverter.DoubleToUInt64Bits(x);
        int n = (int)(bits >> 52) - 0x3FE;
        double f = BitConverter.UInt64BitsToDouble((bits & 0x800FFFFFFFFFFFFFUL) | (0x3FEUL << 52));
        if (f < Math.Sqrt(0.5))
        {
            n--;
            f *= 2;
        }

        double nLow = n * Ln2Low, nHigh = n * Ln2High;
        double denominator = f + 1, numerator = (f - 1) * 2;
        double z = numerator / denominator;

        // z again, as a high part zh and the rest, from f split the same way.
        double zh = High(z, 40), fh = High(f, 32), fl = f - fh;
        double zl = ((numerator - fh * zh) - zh - fl * zh) / denominator;
        double zFull = zl + zh;
        double w = zFull * zFull;
        double r = zFull * Horner(s_lnNumerator, w) * w / Horner(s_lnDenominator, w);
        double sum = r + zl + nLow;

        // n·ln 2's high part split again, so that adding zh to it loses nothing.
        double nh = High(nHigh, 40);
        sum = nHigh - nh + sum;
        double vh = High(nh + zh, 32);
        return arithmetic.Round(zh - (vh - nh) + sum + vh);
    }

    // A double with its last `bits` bits of mantissa cleared.
    private static double High(double x, int bits) => BitConverter.UInt64BitsToDouble(BitConverter.DoubleToUInt64Bits(x) & (ulong.MaxValue << bits));

    // A polynomial in Horner's form, highest coefficient first.
    private static double Horner(ReadOnlySpan<double> coefficients, double x)
    {
        double result = coefficients[0];
        for (int i = 1; i < coefficients.Length; i++)
        {
            result = result * x + coefficients[i];
        }

        return result;
    }

    // LOG10 is LN times log10 e (2f.02).
    public static double Log10(ref ExcelArithmetic arithmetic, double x)
    {
        double ln = Ln(ref arithmetic, x);
        return arithmetic.Failed ? 0 : arithmetic.Multiply(ln, Bits(0x3FDBCB7B1526E50E));
    }

    // exp g = ½ + g·P(w)/(Q(w) − g·P(w)) times 2, w = g², on |g| ≤ ½ ln 2.
    private static readonly double[] s_expP = [Bits(0x3EF152A46F58DC1C), Bits(0x3F7C70E46FB3F6E0), 0.25];

    private static readonly double[] s_expQ = [Bits(0x3F403F996FDE3809), Bits(0x3FAC718E714251B3), 0.5];

    /// <summary>
    /// e to a power (<c>49.02</c> in 1.00), Cody and Waite's: x = n·ln 2 + g with n the nearest whole number to x/ln 2
    /// (halves away from zero) and g worked out with ln 2 in two parts, then exp g from a rational approximation and
    /// n added to the exponent. Above 709.78… it overflows; below −708.39… it is 0.
    /// </summary>
    public static double Exp(ref ExcelArithmetic arithmetic, double x)
    {
        if (x - Bits(0x40862E42FEFA39EE) > 0)
        {
            arithmetic.Overflow = true;
            return 0;
        }

        if (double.IsNegative(x - Bits(0xC086232BDD7ABCD1)))
        {
            return 0;
        }

        // Below 2^-54, e^x is 1.
        if (((BitConverter.DoubleToUInt64Bits(x) >> 52) & 0x7FF) < 0x3C9)
        {
            return 1;
        }

        double scaled = x * Bits(0x3FF71547652B82FE);
        int n = (int)(Math.Abs(scaled) + 0.5);
        if (double.IsNegative(scaled))
        {
            n = -n;
        }

        double g = x - n * Ln2High - n * Ln2Low;
        double w = g * g;
        double gp = Horner(s_expP, w) * g;
        double r = gp / (Horner(s_expQ, w) - gp) + 0.5;
        return arithmetic.Round(Math.ScaleB(r, n + 1));
    }

    // tan r = (r + r·w·A(w)) / (1 + w·B(w)), w = r², on |r| ≤ π/4.
    private static readonly double[] s_tanA = [Bits(0xBEF2BAB72EA2C724), Bits(0x3F6C0E82A63BAADF), Bits(0xBFC112B5E54D0900)];

    private static readonly double[] s_tanB = [Bits(0x3EA0B774F07678E9), Bits(0xBF346F6499094841), Bits(0x3F9A479EA17E2159), Bits(0xBFDDDEB047FBD9D5)];

    // π/2 in two parts, the first short enough that whole multiples of it are exact.
    private const double HalfPiHigh = 1.5707855224609375;
    private static readonly double HalfPiLow = Bits(0x3EE6A8885A308D31);

    /// <summary>
    /// The tangent as a fraction (<c>49.03</c>'s helper in 1.00): y less the nearest multiple q of π/2, with π/2 in two
    /// parts, its tangent from a rational approximation, and for an odd q −cot instead. #NUM! from |y| = 2^26 on.
    /// </summary>
    private static bool TryTangent(ref ExcelArithmetic arithmetic, double y, out double numerator, out double denominator)
    {
        double a = Math.Abs(y);
        if (a >= 67108864)
        {
            arithmetic.Invalid = true;
            numerator = denominator = 0;
            return false;
        }

        double q = Math.Floor(a * Bits(0x3FE45F306DC9C883) + 0.5);
        double r = a - q * HalfPiHigh - q * HalfPiLow;
        if (double.IsNegative(y))
        {
            r = -r;
        }

        double w = r * r;
        double num = Horner(s_tanA, w) * r * w + r;
        double den = Horner(s_tanB, w) * w + 1;
        (numerator, denominator) = ((long)q & 1) != 0 ? (den, -num) : (num, den);
        return true;
    }

    /// <summary>The sine (<c>49.03</c>): from t = tan(x/2), 2/(t + 1/t); x itself below 2^-28.</summary>
    public static double Sin(ref ExcelArithmetic arithmetic, double x)
    {
        if (Exponent(x) <= 0x3E3)
        {
            return x;
        }

        if (!TryTangent(ref arithmetic, x / 2, out double n, out double d))
        {
            return 0;
        }

        double inverse = arithmetic.Divide(d, n), t = arithmetic.Divide(n, d);
        return arithmetic.Divide(2, arithmetic.Add(t, inverse));
    }

    /// <summary>The cosine (<c>49.04</c>): from t = tan(x/2), 1 − 2/(1 + 1/t²); 1 below 2^-28.</summary>
    public static double Cos(ref ExcelArithmetic arithmetic, double x)
    {
        if (Exponent(x) <= 0x3E3)
        {
            return 1;
        }

        if (!TryTangent(ref arithmetic, x / 2, out double n, out double d))
        {
            return 0;
        }

        double inverse = arithmetic.Divide(d, n);
        return 1 - arithmetic.Divide(2, inverse * inverse + 1);
    }

    /// <summary>The tangent (<c>49.05</c>), so #NUM! from 2^26, half the sine's and cosine's limit.</summary>
    public static double Tan(ref ExcelArithmetic arithmetic, double x)
        => TryTangent(ref arithmetic, x, out double n, out double d) ? arithmetic.Divide(n, d) : 0;

    // atan f = f + f·w·A(w)/B(w), w = f², on 0 ≤ f ≤ 2 − √3.
    private static readonly double[] s_atanA = [Bits(0xBFEACD7AD9B187BD), Bits(0xC020FD3F5C8D6A63), Bits(0xC034817FB9E2BCCB), Bits(0xC02B60A651061CE2)];

    private static readonly double[] s_atanB = [1, Bits(0x402E0C49E14AC710), Bits(0x404DCA0A320DA3D7), Bits(0x40558A12040B6DA5), Bits(0x4044887CBCC495A9)];

    // What is added back for each reduction: none, past 2 − √3, past 1, past both.
    private static readonly double[] s_atanOffsets = [0, Bits(0x3FE0C152382D7366), Bits(0x3FF921FB54442D18), Bits(0x3FF0C152382D7366)];

    /// <summary>
    /// The arctangent (<c>49.06</c>), Cody and Waite's: |x| past 1 is turned into 1/|x|, then past 2 − √3 into
    /// (f(√3 − 1) − 1 + f)/(√3 + f); a rational approximation, then π/6, π/2 or π/3 added back.
    /// </summary>
    public static double Atan(ref ExcelArithmetic arithmetic, double x)
    {
        double f = Math.Abs(x);
        int reduction = 0;
        if (f >= 1)
        {
            f = 1 / f;
            reduction = 2;
        }

        if (f - Bits(0x3FD126145E9ECD56) >= 0)
        {
            f = ((f * Bits(0x3FE76CF5D0B09955) - 1) + f) / (Bits(0x3FFBB67AE8584CAA) + f);
            reduction++;
        }

        double r = f;
        if (Exponent(f) >= 0x3E3)
        {
            double w = f * f;
            r = Horner(s_atanA, w) * f * w / Horner(s_atanB, w) + f;
        }

        if (reduction >= 2)
        {
            r = -r;
        }

        r += s_atanOffsets[reduction];
        return arithmetic.Round(double.IsNegative(x) ? -r : r);
    }

    /// <summary>
    /// ATAN2(x, y) (<c>4a.05</c>): the angle of the point (x, y), atan(y/x) plus π on the left (−π below the axis);
    /// ±π/2 by y's sign on the y axis, and #DIV/0! at the origin.
    /// </summary>
    public static double Atan2(ref ExcelArithmetic arithmetic, double x, double y)
    {
        if (x == 0)
        {
            if (y == 0)
            {
                arithmetic.DivideByZero = true;
                return 0;
            }

            return (double.IsNegative(y) ? -Math.PI : Math.PI) / 2;
        }

        double offset = x >= 0 ? 0 : double.IsNegative(y) ? -Math.PI : Math.PI;
        return arithmetic.Add(Atan(ref arithmetic, arithmetic.Divide(y, x)), offset);
    }

    /// <summary>The arcsine (<c>4a.08</c>): atan(x/√((1 + x)(1 − x))); ±π/2 at ±1, #NUM! past them.</summary>
    public static double Asin(ref ExcelArithmetic arithmetic, double x) => InverseSine(ref arithmetic, x, cosine: false);

    /// <summary>The arccosine (<c>4a.08</c>): π/2 less the arcsine; 0 at 1 and π at −1.</summary>
    public static double Acos(ref ExcelArithmetic arithmetic, double x) => InverseSine(ref arithmetic, x, cosine: true);

    private static double InverseSine(ref ExcelArithmetic arithmetic, double x, bool cosine)
    {
        double a = Math.Abs(x);
        if (a > 1)
        {
            arithmetic.Invalid = true;
            return 0;
        }

        bool negative = double.IsNegative(x);
        if (a == 1)
        {
            return cosine ? (negative ? Math.PI : 0) : (negative ? -Math.PI / 2 : Math.PI / 2);
        }

        double oneLess = 1 - x;
        double root = Sqrt(ref arithmetic, (2 - oneLess) * oneLess);
        double asin = Atan(ref arithmetic, x / root);
        return cosine ? Math.PI / 2 - asin : asin;
    }

    private static int Exponent(double x) => (int)((BitConverter.DoubleToUInt64Bits(x) >> 52) & 0x7FF);
}
