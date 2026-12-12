namespace MacExcelReader;

/// <summary>
/// Excel 1.x's floating point: IEEE doubles, but a result too small for a normal double is 0 (no denormals), and an
/// overflow or a division by zero raises a flag that makes the result of the operator or function that raised it an
/// error (docs/Calculation.md).
/// </summary>
internal struct ExcelArithmetic
{
    // The interpreter's error flags (g024c in Excel 1.00): an overflow gives #NUM!, a division by zero #DIV/0!.
    public bool Overflow;
    public bool DivideByZero;
    public bool Invalid;

    public readonly bool Failed => Overflow || DivideByZero || Invalid;

    // The error the flags stand for: #DIV/0! when a division by zero was flagged, otherwise #NUM! (4a.00's ending).
    public readonly ExcelError Error => DivideByZero ? ExcelError.DivideByZero : ExcelError.Number;

    /// <summary>
    /// The error the flags stand for, clearing them, or null when none is raised: an operator or a function that
    /// overflowed gives the error as its own result, so the rest of the formula goes on from it (`ISERROR(2^1023*2)`
    /// is TRUE).
    /// </summary>
    public ExcelError? TakeError()
    {
        if (!Failed)
        {
            return null;
        }

        var error = Error;
        this = default;
        return error;
    }

    public double Add(double a, double b) => double.IsFinite(a) && double.IsFinite(b) && !IsZero(a) && !IsZero(b) ? Round(a + b) : AddUnpacked(a, b);

    // Excel's floating point takes a number whose exponent field is 0 as zero: ±0, and the denormals it never makes.
    private static bool IsZero(double x) => (BitConverter.DoubleToInt64Bits(x) & 0x7FF0_0000_0000_0000L) == 0;

    /// <summary>
    /// The interpreter's negation (CODE 1 <c>0x22fe</c> in 1.00): it flips the sign bit unless the top 16 bits are 0,
    /// so −(+0) is +0 and −(−0) is +0 too.
    /// </summary>
    public static double Negate(double x) => (ushort)(BitConverter.DoubleToInt64Bits(x) >> 48) == 0 ? x : -x;

    /// <summary>
    /// The interpreter's sign test (CODE 1 <c>0x22ea</c>): the top 16 bits taken as a signed word, so −0 is negative.
    /// </summary>
    public static int Sign(double x) => Math.Sign((short)(BitConverter.DoubleToInt64Bits(x) >> 48));

    public double Subtract(double a, double b) => double.IsFinite(a) && double.IsFinite(b) && !IsZero(a) && !IsZero(b) ? Round(a - b) : AddUnpacked(a, Negate(b));

    public double Multiply(double a, double b)
    {
        if (IsZero(a) || IsZero(b))
        {
            // A zero operand gives +0, whatever the signs (0x20fe).
            return 0;
        }

        if (double.IsFinite(a) && double.IsFinite(b))
        {
            return Round(a * b);
        }

        // fmul (CODE 1 0x20dc in 1.00): a zero operand gives 0; otherwise the exponents add.
        var (aNegative, aExponent, aSignificand) = Unpack(a);
        var (bNegative, bExponent, bSignificand) = Unpack(b);
        return aExponent == 0 || bExponent == 0 ? 0 : Pack(aNegative ^ bNegative, aExponent + bExponent - 1023, aSignificand * bSignificand);
    }

    public double Divide(double a, double b)
    {
        if (IsZero(b))
        {
            DivideByZero = true;
            return 0;
        }

        if (IsZero(a))
        {
            // A zero dividend gives +0 (0x2222).
            return 0;
        }

        if (double.IsFinite(a) && double.IsFinite(b))
        {
            return Round(a / b);
        }

        // fdiv (CODE 1 0x2200): a zero dividend gives 0; otherwise the exponents subtract.
        var (aNegative, aExponent, aSignificand) = Unpack(a);
        var (bNegative, bExponent, bSignificand) = Unpack(b);
        return aExponent == 0 ? 0 : Pack(aNegative ^ bNegative, aExponent - bExponent + 1023, aSignificand / bSignificand);
    }

    // Excel's floating point reads a double's exponent field as a number, 0x7FF included, so an infinity or a NaN a file
    // holds is (1 + fraction) × 2^1024, and only the packing at the end of an operation checks the range (CODE 1 0x2096
    // in 1.00): an exponent field of 0x7FF or more overflows, below 1 is 0. Operations on finite numbers give the IEEE
    // result; these are the ones with an infinity or a NaN in them (docs/Calculation.md).
    private static (bool Negative, int Exponent, double Significand) Unpack(double x)
    {
        long bits = BitConverter.DoubleToInt64Bits(x);
        return (bits < 0, (int)((bits >> 52) & 0x7FF), BitConverter.Int64BitsToDouble((bits & 0x000F_FFFF_FFFF_FFFFL) | (1023L << 52)));
    }

    // sign × significand × 2^(exponent − 1023), the significand already rounded to 53 bits.
    private double Pack(bool negative, int exponent, double significand)
    {
        if (significand == 0)
        {
            return 0;
        }

        int shift = Math.ILogB(significand);
        exponent += shift;
        if (exponent >= 0x7FF)
        {
            Overflow = true;
            return 0;
        }

        if (exponent <= 0)
        {
            return 0;
        }

        long fraction = BitConverter.DoubleToInt64Bits(Math.ScaleB(significand, -shift)) & 0x000F_FFFF_FFFF_FFFFL;
        return BitConverter.Int64BitsToDouble(fraction | ((long)exponent << 52) | (negative ? long.MinValue : 0));
    }

    // fadd (CODE 1 0x1f5a; fsub flips the second operand's sign first): the larger in magnitude (the first of two the
    // same) is the result as it is when the other is 0 or 55 or more binary places smaller, so an infinity or NaN plus
    // a number it dwarfs comes back unchanged, and −0 + 0 is −0; otherwise the two are added and packed.
    private double AddUnpacked(double a, double b)
    {
        // Of two the same size, the second: 0+-0 is -0 and -0+0 is +0 (`Fuzz Questions 2`).
        if ((BitConverter.DoubleToInt64Bits(b) & long.MaxValue) >= (BitConverter.DoubleToInt64Bits(a) & long.MaxValue))
        {
            (a, b) = (b, a);
        }

        var (aNegative, aExponent, aSignificand) = Unpack(a);
        var (bNegative, bExponent, bSignificand) = Unpack(b);
        if (bExponent == 0 || aExponent - bExponent >= 55)
        {
            return a;
        }

        double sum = (aNegative ? -aSignificand : aSignificand) + Math.ScaleB(bNegative ? -bSignificand : bSignificand, bExponent - aExponent);
        return Pack(sum < 0, aExponent, Math.Abs(sum));
    }

    // A result outside the normal range: an overflow is flagged, and anything smaller than the smallest normal double
    // is 0.
    public double Round(double value)
    {
        if (double.IsInfinity(value) || double.IsNaN(value))
        {
            Overflow = true;
            return 0;
        }

        return double.IsSubnormal(value) ? 0 : value;
    }

    /// <summary>
    /// The power operator (<c>4a.00</c> in 1.00): a half power is the square root, a whole power is multiplied out
    /// by repeated squaring, and any other is exp(y × ln x) for a positive x. A negative power is the reciprocal,
    /// or 0 where the positive power overflowed.
    /// </summary>
    public double Power(double x, double y)
    {
        double a = Math.Abs(y);
        double result;
        if (a - 0.5 == 0)
        {
            result = ExcelMath.Sqrt(ref this, x);
        }
        else if (Math.Floor(a) == a && a <= int.MaxValue)
        {
            int n = (int)a;
            // Only positive zero to the power 0 is #NUM!: the negative zero a folded -0 constant or Excel 1.5's TRUNC
            // gives is not taken as zero, so (-0)^0 is 1, while 0*-1 is positive zero and (0*-1)^0 #NUM! (`Index Zero`).
            if (n == 0 && BitConverter.DoubleToInt64Bits(x) == 0)
            {
                Invalid = true;
                return 0;
            }

            result = 1;
            double square = x;
            while (true)
            {
                if ((n & 1) != 0)
                {
                    result = Multiply(square, result);
                }

                n >>= 1;
                if (n == 0)
                {
                    break;
                }

                square = Multiply(square, square);
            }
        }
        else if (x == 0)
        {
            result = 0;
        }
        else if (x > 0)
        {
            result = ExcelMath.Exp(ref this, Multiply(ExcelMath.Ln(ref this, x), a));
        }
        else
        {
            Invalid = true;
            return 0;
        }

        if (y < 0)
        {
            if (Overflow)
            {
                Overflow = false;
                return 0;
            }

            result = Divide(1, result);
        }

        return result;
    }
}
