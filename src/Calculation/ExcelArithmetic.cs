namespace MacExcelReader;

/// <summary>
/// Excel 1.x's floating point: IEEE doubles, but a result too small for a normal double is 0 (no denormals), and an
/// overflow or a division by zero raises a flag that turns the formula's result into an error (docs/Calculation.md).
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

    public double Add(double a, double b) => Round(a + b);

    /// <summary>
    /// The interpreter's negation (CODE 1 <c>0x22fe</c> in 1.00): it flips the sign bit unless the top 16 bits are 0,
    /// so −(+0) is +0 and −(−0) is +0 too.
    /// </summary>
    public static double Negate(double x) => (ushort)(BitConverter.DoubleToInt64Bits(x) >> 48) == 0 ? x : -x;

    /// <summary>
    /// The interpreter's sign test (CODE 1 <c>0x22ea</c>): the top 16 bits taken as a signed word, so −0 is negative.
    /// </summary>
    public static int Sign(double x) => Math.Sign((short)(BitConverter.DoubleToInt64Bits(x) >> 48));

    public double Subtract(double a, double b) => Round(a - b);

    public double Multiply(double a, double b) => Round(a * b);

    public double Divide(double a, double b)
    {
        if (b == 0)
        {
            DivideByZero = true;
            return 0;
        }

        return Round(a / b);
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
            if (x == 0 && n == 0)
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
