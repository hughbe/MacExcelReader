using MacExcelReader.Internal;
using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Excel 1.x's worksheet functions, by function number (spec §15.3). A function the calculator does not implement
/// leaves the formula unsupported, so it keeps its saved result.
/// </summary>
internal static partial class WorksheetFunctions
{
    public static bool TryCall(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> a, out Operand result)
    {
        result = number switch
        {
            FunctionNumber.Count => Count(e, a),
            FunctionNumber.If => If(e, a),
            FunctionNumber.Isna => Operand.Of(e.ToValue(a[0]) is { Kind: ExcelValueKind.Error, Error: ExcelError.NotAvailable }),
            FunctionNumber.Iserror => Operand.Of(e.ToValue(a[0]).Kind == ExcelValueKind.Error),
            FunctionNumber.Sum => Aggregate(e, a, Sum),
            FunctionNumber.Average => Aggregate(e, a, Average),
            FunctionNumber.Min => Aggregate(e, a, Min),
            FunctionNumber.Max => Aggregate(e, a, Max),
            FunctionNumber.Row => RowOrColumn(e, a, row: true),
            FunctionNumber.Column => RowOrColumn(e, a, row: false),
            FunctionNumber.Na => Operand.Of(ExcelError.NotAvailable),
            FunctionNumber.Npv => Npv(e, a),
            FunctionNumber.Stdev => Aggregate(e, a, StandardDeviation),
            FunctionNumber.Dollar => Format(e, a, dollar: true),
            FunctionNumber.Fixed => Format(e, a, dollar: false),
            FunctionNumber.Sin => Math1(e, a, ExcelMath.Sin),
            FunctionNumber.Cos => Math1(e, a, ExcelMath.Cos),
            FunctionNumber.Tan => Math1(e, a, ExcelMath.Tan),
            FunctionNumber.Atan => Math1(e, a, ExcelMath.Atan),
            FunctionNumber.Pi => Operand.Of(Math.PI),
            FunctionNumber.Sqrt => Math1(e, a, ExcelMath.Sqrt),
            FunctionNumber.Exp => Math1(e, a, ExcelMath.Exp),
            FunctionNumber.Ln => Math1(e, a, ExcelMath.Ln),
            FunctionNumber.Log10 => Math1(e, a, ExcelMath.Log10),
            FunctionNumber.Abs => Number1(e, a, Math.Abs),
            FunctionNumber.Int => Number1(e, a, Math.Floor),
            FunctionNumber.Sign => Number1(e, a, Sign),
            FunctionNumber.Round => Round(e, a),
            FunctionNumber.Lookup => Lookup(e, a),
            FunctionNumber.Index => Index(e, a),
            FunctionNumber.Rept => Rept(e, a),
            FunctionNumber.Mid => Mid(e, a),
            FunctionNumber.Len => Text1(e, a, t => Operand.Of(t.Length)),
            FunctionNumber.Value => Value(e, a),
            FunctionNumber.True => Operand.Of(true),
            FunctionNumber.False => Operand.Of(false),
            FunctionNumber.And => Logical(e, a, and: true),
            FunctionNumber.Or => Logical(e, a, and: false),
            FunctionNumber.Not => Not(e, a),
            FunctionNumber.Mod => Mod(e, a),
            FunctionNumber.Dcount or FunctionNumber.Dsum or FunctionNumber.Daverage or FunctionNumber.Dmin or FunctionNumber.Dmax or FunctionNumber.Dstdev or FunctionNumber.Dvar => Database(e, a, number),
            FunctionNumber.Linest or FunctionNumber.Trend or FunctionNumber.Logest or FunctionNumber.Growth => Regression(e, a, number),
            FunctionNumber.Rand => Operand.Of((ushort)e.NextRandom() / 65536.0),
            FunctionNumber.Offset => Offset(e, a),
            FunctionNumber.Absref => AbsRef(e, a),
            FunctionNumber.Relref => RelRef(a),
            FunctionNumber.Deref => Operand.Of(e.ToValue(a[0])),
            FunctionNumber.GetFormula => GetFormula(e, a[0]),
            FunctionNumber.GetName => GetName(e, a[0]),
            FunctionNumber.Reftext => RefText(e, a),
            FunctionNumber.Textref => TextRef(e, a),
            FunctionNumber.Indirect => Indirect(e, a),
            FunctionNumber.GetDef => GetDef(e, a),
            FunctionNumber.Iserr => Operand.Of(e.ToValue(a[0]) is { Kind: ExcelValueKind.Error } v && v.Error != ExcelError.NotAvailable),
            FunctionNumber.Istext => Operand.Of(FirstCellValue(e, a[0]).Kind == ExcelValueKind.Text),
            FunctionNumber.Isnontext => Operand.Of(FirstCellValue(e, a[0]).Kind != ExcelValueKind.Text),
            FunctionNumber.Isnumber => Operand.Of(FirstCellValue(e, a[0]).Kind == ExcelValueKind.Number),
            FunctionNumber.Islogical => Operand.Of(FirstCellValue(e, a[0]).Kind == ExcelValueKind.Boolean),
            FunctionNumber.Isblank => Operand.Of(FirstCellValue(e, a[0]).Kind == ExcelValueKind.Empty),
            FunctionNumber.Left or FunctionNumber.Right => LeftOrRight(e, a, left: number == FunctionNumber.Left),
            FunctionNumber.Find => Find(e, a),
            FunctionNumber.Replace => Replace(e, a),
            FunctionNumber.Substitute => Substitute(e, a),
            FunctionNumber.Code => Text1(e, a, Code),
            FunctionNumber.Char => Char(e, a),
            FunctionNumber.Upper or FunctionNumber.Lower => Text1(e, a, t => ChangeCase(t, upper: number == FunctionNumber.Upper)),
            FunctionNumber.Proper => Text1(e, a, Proper),
            FunctionNumber.Trim => Text1(e, a, Trim),
            FunctionNumber.Clean => Text1(e, a, Clean),
            FunctionNumber.Exact => Exact(e, a),
            FunctionNumber.T => T(e, a[0]),
            FunctionNumber.N => N(e, a[0]),
            FunctionNumber.Datevalue or FunctionNumber.Timevalue => DateOrTimeValue(e, a, date: number == FunctionNumber.Datevalue),
            FunctionNumber.Log => Log(e, a),
            FunctionNumber.Trunc => Number1(e, a, Math.Truncate),
            FunctionNumber.Fact => Fact(e, a),
            FunctionNumber.Mdeterm => Mdeterm(e, a),
            FunctionNumber.Minverse => Minverse(e, a),
            FunctionNumber.Mmult => Mmult(e, a),
            FunctionNumber.Sln => Sln(e, a),
            FunctionNumber.Syd => Syd(e, a),
            FunctionNumber.Ddb => Ddb(e, a),
            FunctionNumber.Ipmt or FunctionNumber.Ppmt => InterestOrPrincipal(e, a, interest: number == FunctionNumber.Ipmt),
            FunctionNumber.Product => Aggregate(e, a, Product),
            FunctionNumber.Counta => CountAll(e, a),
            FunctionNumber.Stdevp => Aggregate(e, a, PopulationStandardDeviation),
            FunctionNumber.Varp => Aggregate(e, a, PopulationVariance),
            FunctionNumber.Dproduct or FunctionNumber.Dcounta or FunctionNumber.Dstdevp or FunctionNumber.Dvarp => Database(e, a, number),
            FunctionNumber.Cell => Cell(e, a),
            FunctionNumber.GetCell => GetCell(e, a),
            FunctionNumber.GetDocument => GetDocument(e, a),
            FunctionNumber.GetWindow => GetWindow(e, a),
            FunctionNumber.GetWorkspace => GetWorkspace(e, a),
            FunctionNumber.Now => Operand.Of(ExcelDates.Now(e.LocalNow)),
            FunctionNumber.Var => Aggregate(e, a, Variance),
            FunctionNumber.Text => TextFunction(e, a),
            FunctionNumber.Pv or FunctionNumber.Fv or FunctionNumber.Nper or FunctionNumber.Pmt => Annuity(e, a, number),
            FunctionNumber.Rate => Rate(e, a),
            FunctionNumber.Mirr => Mirr(e, a),
            FunctionNumber.Irr => Irr(e, a),
            FunctionNumber.Match => Match(e, a),
            FunctionNumber.Date => Date(e, a),
            FunctionNumber.Time => Time(e, a),
            FunctionNumber.Day or FunctionNumber.Month or FunctionNumber.Year or FunctionNumber.Weekday or FunctionNumber.Hour or FunctionNumber.Minute or FunctionNumber.Second => DatePart(e, a, number),
            FunctionNumber.Areas => a[0].Kind == OperandKind.Reference ? Operand.Of(a[0].AreaCount) : Operand.Of(ExcelError.Value),
            FunctionNumber.Rows => Dimension(a[0], rows: true),
            FunctionNumber.Columns => Dimension(a[0], rows: false),
            FunctionNumber.Search => Search(e, a),
            FunctionNumber.Transpose => Transpose(e, a[0]),
            FunctionNumber.Type => Type(e, a[0]),
            FunctionNumber.Atan2 => Math2(e, a, ExcelMath.Atan2),
            FunctionNumber.Asin => Math1(e, a, ExcelMath.Asin),
            FunctionNumber.Acos => Math1(e, a, ExcelMath.Acos),
            FunctionNumber.Choose => Choose(e, a),
            FunctionNumber.Hlookup => TableLookup(e, a, vertical: false),
            FunctionNumber.Vlookup => TableLookup(e, a, vertical: true),
            FunctionNumber.Isref => Operand.Of(a[0].Kind == OperandKind.Reference),
            _ => Operand.Missing,
        };

        return result.Kind != OperandKind.Missing;
    }

    // ---- Arguments ----------------------------------------------------------------------------------------------

    // ISTEXT, ISNUMBER, ISBLANK, ISLOGICAL and ISNONTEXT take a reference whole and look at its first cell (Excel 1.5,
    // `IS Functions`); anything else is its value.
    private static ExcelValue FirstCellValue(FormulaEvaluator e, in Operand operand)
    {
        if (operand.Kind != OperandKind.Reference)
        {
            return e.ToValue(operand);
        }

        var area = operand.GetArea(0);
        return e.CellValue(area, area.FirstRow, area.FirstColumn);
    }

    private static bool TryNumber(FormulaEvaluator e, in Operand operand, out double number, out Operand error)
    {
        if (FormulaEvaluator.TryNumber(e.ToValue(operand), out number, out var code))
        {
            error = default;
            return true;
        }

        error = Operand.Of(code);
        return false;
    }

    private static bool TryText(FormulaEvaluator e, in Operand operand, out string text, out Operand error)
    {
        if (FormulaEvaluator.TryText(e.ToValue(operand), out text, out var code))
        {
            error = default;
            return true;
        }

        error = Operand.Of(code);
        return false;
    }

    private static Operand Result(FormulaEvaluator e, double value)
    {
        value = e.Arithmetic.Round(value);
        return Operand.Of(value);
    }

    // The values an argument stands for, cell by cell: a reference's cells, an array's elements, or the value itself.
    private static void Values(FormulaEvaluator e, in Operand operand, List<(ExcelValue Value, bool Direct)> values)
    {
        switch (operand.Kind)
        {
            case OperandKind.Reference:
                for (int i = 0; i < operand.AreaCount; i++)
                {
                    var area = operand.GetArea(i);
                    for (int row = area.FirstRow; row <= area.LastRow; row++)
                    {
                        for (int column = area.FirstColumn; column <= area.LastColumn; column++)
                        {
                            values.Add((e.CellValue(area, row, column), false));
                        }
                    }
                }

                break;
            case OperandKind.Array:
                foreach (var value in operand.Array!)
                {
                    values.Add((value, false));
                }

                break;
            case OperandKind.Value:
                values.Add((operand.Value, true));
                break;
        }
    }

    [ThreadStatic]
    private static List<(ExcelValue Value, bool Direct)>? t_values;

    [ThreadStatic]
    private static List<double>? t_numbers;

    // The numbers of a SUM-like function's arguments: a number typed as an argument, TRUE or FALSE, or text that reads
    // as a number counts; in a reference or array only numbers count. An error is the result.
    private static bool TryNumbers(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, List<double> numbers, out ExcelError error)
    {
        var values = t_values ??= [];
        error = default;
        numbers.Clear();
        foreach (var argument in arguments)
        {
            values.Clear();
            Values(e, argument, values);
            foreach (var (value, direct) in values)
            {
                if (value.Kind == ExcelValueKind.Error)
                {
                    error = value.Error;
                    return false;
                }

                if (value.Kind == ExcelValueKind.Number)
                {
                    numbers.Add(value.Number);
                }
                else if (direct && value.Kind != ExcelValueKind.Empty)
                {
                    if (!FormulaEvaluator.TryNumber(value, out double number, out error))
                    {
                        return false;
                    }

                    numbers.Add(number);
                }
            }
        }

        return true;
    }

    private static Operand Aggregate(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, Func<FormulaEvaluator, List<double>, Operand> function)
    {
        var numbers = t_numbers ??= [];
        return TryNumbers(e, arguments, numbers, out var error) ? function(e, numbers) : Operand.Of(error);
    }

    private static Operand Sum(FormulaEvaluator e, List<double> numbers)
    {
        double total = 0;
        foreach (double number in numbers)
        {
            total = e.Arithmetic.Add(total, number);
        }

        return Operand.Of(total);
    }

    private static Operand Average(FormulaEvaluator e, List<double> numbers)
        => numbers.Count == 0 ? Operand.Of(ExcelError.DivideByZero) : Operand.Of(e.Arithmetic.Divide(Sum(e, numbers).Value.Number, numbers.Count));

    private static Operand Min(FormulaEvaluator e, List<double> numbers)
    {
        double min = numbers.Count == 0 ? 0 : double.MaxValue;
        foreach (double number in numbers)
        {
            min = Math.Min(min, number);
        }

        return Operand.Of(min);
    }

    private static Operand Max(FormulaEvaluator e, List<double> numbers)
    {
        double max = numbers.Count == 0 ? 0 : double.MinValue;
        foreach (double number in numbers)
        {
            max = Math.Max(max, number);
        }

        return Operand.Of(max);
    }

    /// <summary>
    /// VAR (<c>42.08</c>): Σx and Σx² added up value by value, then (Σx² − (Σx)²/n)/(n − 1), 0 if that comes out
    /// negative; fewer than two values is #DIV/0!.
    /// </summary>
    private static Operand Variance(FormulaEvaluator e, List<double> numbers)
    {
        if (numbers.Count < 2)
        {
            return Operand.Of(ExcelError.DivideByZero);
        }

        ref var arithmetic = ref e.Arithmetic;
        double sum = 0, squares = 0;
        foreach (double number in numbers)
        {
            sum = arithmetic.Add(sum, number);
            squares = arithmetic.Add(arithmetic.Multiply(number, number), squares);
        }

        double spread = arithmetic.Add(-arithmetic.Divide(arithmetic.Multiply(sum, sum), numbers.Count), squares);
        return Operand.Of(arithmetic.Divide(spread < 0 ? 0 : spread, numbers.Count - 1));
    }

    // STDEV is Excel's square root of VAR (42.07).
    private static Operand StandardDeviation(FormulaEvaluator e, List<double> numbers)
    {
        var variance = Variance(e, numbers);
        return variance.IsError ? variance : Operand.Of(ExcelMath.Sqrt(ref e.Arithmetic, variance.Value.Number));
    }

    // COUNT counts the numbers among its arguments, and TRUE and FALSE typed as arguments (docs/Calculation.md).
    private static Operand Count(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var values = t_values ??= [];
        int count = 0;
        foreach (var argument in arguments)
        {
            values.Clear();
            Values(e, argument, values);
            foreach (var (value, direct) in values)
            {
                if (value.Kind == ExcelValueKind.Number || (direct && value.Kind == ExcelValueKind.Boolean))
                {
                    count++;
                }
            }
        }

        return Operand.Of(count);
    }

    private static Operand Logical(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool and)
    {
        var values = t_values ??= [];
        bool result = and;
        foreach (var argument in arguments)
        {
            values.Clear();
            Values(e, argument, values);
            foreach (var (value, direct) in values)
            {
                if (value.Kind == ExcelValueKind.Error)
                {
                    return Operand.Of(value.Error);
                }

                if (!direct && value.Kind is not (ExcelValueKind.Number or ExcelValueKind.Boolean))
                {
                    continue;
                }

                if (!FormulaEvaluator.TryBoolean(value, out bool b, out var error))
                {
                    return Operand.Of(error);
                }

                result = and ? result && b : result || b;
            }
        }

        return Operand.Of(result);
    }

    private static Operand Not(FormulaEvaluator e, ReadOnlySpan<Operand> a)
        => FormulaEvaluator.TryBoolean(e.ToValue(a[0]), out bool b, out var error) ? Operand.Of(!b) : Operand.Of(error);

    // ---- IF and CHOOSE ------------------------------------------------------------------------------------------

    private static Operand If(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (a[0].IsArrayLike)
        {
            return IfEach(e, a);
        }

        if (!FormulaEvaluator.TryBoolean(e.ToValue(a[0]), out bool condition, out var error))
        {
            return Operand.Of(error);
        }

        if (condition)
        {
            return a.Length > 1 && a[1].Kind != OperandKind.Missing ? a[1] : Operand.Of(true);
        }

        return a.Length > 2 && a[2].Kind != OperandKind.Missing ? a[2] : Operand.Of(false);
    }

    // IF with an array of conditions in an array formula (`{=IF(A1:A3>1,"y","n")}`): each element picks from the matching
    // elements of the other two.
    private static Operand IfEach(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        int rows = 1, columns = 1;
        foreach (var operand in a)
        {
            var (r, c) = FormulaEvaluator.Dimensions(operand);
            rows = Math.Max(rows, r);
            columns = Math.Max(columns, c);
        }

        var result = new ExcelValue[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                if (!FormulaEvaluator.TryBoolean(e.Element(a[0], r, c), out bool condition, out var error))
                {
                    result[r, c] = ExcelValue.FromError(error);
                    continue;
                }

                int branch = condition ? 1 : 2;
                result[r, c] = a.Length > branch && a[branch].Kind != OperandKind.Missing ? e.Element(a[branch], r, c) : ExcelValue.FromBoolean(condition);
            }
        }

        return Operand.Of(result);
    }

    // CHOOSE truncates its index (docs/Calculation.md).
    private static Operand Choose(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double index, out var error))
        {
            return error;
        }

        int i = (int)Math.Truncate(index);
        return i >= 1 && i < a.Length ? a[i] : Operand.Of(ExcelError.Value);
    }

    // ---- Numbers ------------------------------------------------------------------------------------------------

    private delegate double MathFunction(ref ExcelArithmetic arithmetic, double x);

    private delegate double MathFunction2(ref ExcelArithmetic arithmetic, double x, double y);

    private static Operand Math1(FormulaEvaluator e, ReadOnlySpan<Operand> a, MathFunction function)
    {
        if (!TryNumber(e, a[0], out double x, out var error))
        {
            return error;
        }

        var arithmetic = default(ExcelArithmetic);
        double result = function(ref arithmetic, x);
        return arithmetic.Failed ? Operand.Of(arithmetic.Error) : Operand.Of(result);
    }

    private static Operand Math2(FormulaEvaluator e, ReadOnlySpan<Operand> a, MathFunction2 function)
    {
        if (!TryNumber(e, a[0], out double x, out var error) || !TryNumber(e, a[1], out double y, out error))
        {
            return error;
        }

        var arithmetic = default(ExcelArithmetic);
        double result = function(ref arithmetic, x, y);
        return arithmetic.Failed ? Operand.Of(arithmetic.Error) : Operand.Of(result);
    }

    private static Operand Number1(FormulaEvaluator e, ReadOnlySpan<Operand> a, Func<double, double> function)
        => TryNumber(e, a[0], out double x, out var error) ? Operand.Of(function(x)) : error;

    // SIGN goes by the sign bit (2f.03): 0 is 0, but negative zero (=SIGN(-0)) is -1.
    private static double Sign(double x) => x == 0 && !double.IsNegative(x) ? 0 : double.IsNegative(x) ? -1 : 1;

    /// <summary>
    /// ROUND: half away from zero on the decimal value, Excel's 14-digit conversion of the number, so digits past it are
    /// lost first; a fractional count of digits is truncated (docs/Calculation.md).
    /// </summary>
    private static Operand Round(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double x, out var error) || !TryNumber(e, a[1], out double places, out error))
        {
            return error;
        }

        return Operand.Of(RoundDecimal(x, (int)Math.Truncate(places)));
    }

    internal static double RoundDecimal(double x, int places)
    {
        if (x == 0 || double.IsNaN(x))
        {
            return x;
        }

        // The number as its 14 significant digits.
        var digits = decimal.Parse(x.ToString("E13", CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
        if (places >= 0)
        {
            return (double)decimal.Round(digits, Math.Min(places, 28), MidpointRounding.AwayFromZero);
        }

        decimal scale = 1;
        for (int i = 0; i < -places && i < 28; i++)
        {
            scale *= 10;
        }

        return (double)(decimal.Round(digits / scale, 0, MidpointRounding.AwayFromZero) * scale);
    }

    /// <summary>
    /// MOD (<c>2f.05</c>): x − f·y for f = ⌊x/y⌋, with y split into its leading 26 bits yh and the rest yl so that f·yh
    /// is exact, (x − f·yh) − f·yl; so it takes the sign of the divisor, and |f| of 2^27 or more is #NUM!
    /// (docs/Calculation.md, <c>MOD Limit</c>).
    /// </summary>
    private static Operand Mod(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double x, out var error) || !TryNumber(e, a[1], out double y, out error))
        {
            return error;
        }

        double quotient = e.Arithmetic.Divide(x, y);
        if (e.Arithmetic.Failed)
        {
            return Operand.Of(e.Arithmetic.Error);
        }

        double f = Math.Floor(quotient);
        if (Math.Abs(f) >= 134217728)
        {
            return Operand.Of(ExcelError.Number);
        }

        double yh = BitConverter.UInt64BitsToDouble(BitConverter.DoubleToUInt64Bits(y) & ~0x7FFFFFFUL);
        double yl = y - yh;
        return Result(e, x - f * yh - f * yl);
    }

    // ---- Text ---------------------------------------------------------------------------------------------------

    private static Operand Text1(FormulaEvaluator e, ReadOnlySpan<Operand> a, Func<string, Operand> function)
        => TryText(e, a[0], out string text, out var error) ? function(text) : error;

    // REPT: at most 255 characters (docs/Calculation.md).
    private static Operand Rept(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryText(e, a[0], out string text, out var error) || !TryNumber(e, a[1], out double times, out error))
        {
            return error;
        }

        int n = (int)Math.Truncate(times);
        if (n < 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (text.Length == 0 || n == 0)
        {
            return Operand.Of(string.Empty);
        }

        int length = Math.Min(255, text.Length * Math.Min(n, 256));
        return Operand.Of(string.Create(length, text, (span, t) =>
        {
            for (int i = 0; i < span.Length; i++)
            {
                span[i] = t[i % t.Length];
            }
        }));
    }

    // MID from position 0 or with a negative length is #VALUE!; past the end it is empty (docs/Calculation.md).
    private static Operand Mid(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryText(e, a[0], out string text, out var error) || !TryNumber(e, a[1], out double start, out error) || !TryNumber(e, a[2], out double count, out error))
        {
            return error;
        }

        int s = (int)Math.Truncate(start), n = (int)Math.Truncate(count);
        if (s < 1 || n < 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        return s > text.Length ? Operand.Of(string.Empty) : Operand.Of(text.Substring(s - 1, Math.Min(n, text.Length - s + 1)));
    }

    private static Operand Value(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        var value = e.ToValue(a[0]);
        return value.Kind switch
        {
            ExcelValueKind.Number => Operand.Of(value),
            ExcelValueKind.Error => Operand.Of(value),
            ExcelValueKind.Text when ExcelNumberText.TryParse(value.Text, out double number) => Operand.Of(number),
            ExcelValueKind.Empty => Operand.Of(0.0),
            _ => Operand.Of(ExcelError.Value),
        };
    }

    // SEARCH: where one text first appears in another from a position, without regard to case (docs/Calculation.md).
    private static Operand Search(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryText(e, a[0], out string find, out var error) || !TryText(e, a[1], out string within, out error))
        {
            return error;
        }

        double start = 1;
        if (a.Length > 2 && a[2].Kind != OperandKind.Missing && !TryNumber(e, a[2], out start, out error))
        {
            return error;
        }

        int s = (int)Math.Truncate(start);
        if (s < 1 || s > within.Length + 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        int found = ExcelText.IndexOf(within, find, s - 1);
        return found < 0 ? Operand.Of(ExcelError.Value) : Operand.Of(found + 1);
    }

    /// <summary>
    /// TEXT (<c>43.00</c> in 1.00): the number in the format given as text, compiled without General or a fill, which
    /// make it #VALUE!, as are a date Excel cannot show and a result past 255 characters (docs/Calculation.md).
    /// </summary>
    private static Operand TextFunction(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        var value = e.ToValue(a[0]);
        if (!TryText(e, a[1], out string formatText, out var error))
        {
            return error;
        }

        if (!FormulaEvaluator.TryNumber(value, out double number, out var code))
        {
            return value.Kind == ExcelValueKind.Text ? Operand.Of(value) : Operand.Of(code);
        }

        ExcelNumberFormat format;
        try
        {
            format = NumberFormatCompiler.Compile(formatText, e.Version, textSection: e.Version >= ExcelVersion.Excel150, forText: true);
        }
        catch (FormatException)
        {
            return Operand.Of(ExcelError.Value);
        }

        return format.TryFormatForText(number, out string text) ? Operand.Of(text) : Operand.Of(ExcelError.Value);
    }

    // FIXED and DOLLAR: the number rounded to so many decimals and shown with commas, DOLLAR's with a dollar sign and a
    // negative in parentheses (docs/Calculation.md).
    private static Operand Format(FormulaEvaluator e, ReadOnlySpan<Operand> a, bool dollar)
    {
        if (!TryNumber(e, a[0], out double number, out var error))
        {
            return error;
        }

        double decimals = 2;
        if (a.Length > 1 && a[1].Kind != OperandKind.Missing && !TryNumber(e, a[1], out decimals, out error))
        {
            return error;
        }

        int places = Math.Clamp((int)Math.Truncate(decimals), -127, 127);
        string body = places > 0 ? "#,##0." + new string('0', places) : "#,##0";
        string text = dollar ? $"${body};(${body})" : body;
        var format = ExcelNumberFormat.Parse(text, ExcelVersion.Excel100);
        return Operand.Of(format.Format(RoundDecimal(number, places)));
    }

    // ---- References ---------------------------------------------------------------------------------------------

    private static Operand RowOrColumn(FormulaEvaluator e, ReadOnlySpan<Operand> a, bool row)
    {
        if (a.Length == 0 || a[0].Kind == OperandKind.Missing)
        {
            return Operand.Of((row ? e.Cell.Row : e.Cell.Column) + 1);
        }

        if (a[0].Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        // An array of the rows (or columns) of a longer reference; one value takes its first (docs/Calculation.md).
        var area = a[0].GetArea(0);
        int count = row ? area.Rows : area.Columns;
        if (count == 1)
        {
            return Operand.Of((row ? area.FirstRow : area.FirstColumn) + 1);
        }

        var result = row ? new ExcelValue[count, 1] : new ExcelValue[1, count];
        for (int i = 0; i < count; i++)
        {
            result[row ? i : 0, row ? 0 : i] = (row ? area.FirstRow : area.FirstColumn) + i + 1;
        }

        return Operand.Of(result);
    }

    private static Operand Dimension(in Operand operand, bool rows) => operand.Kind switch
    {
        OperandKind.Reference => Operand.Of(rows ? operand.GetArea(0).Rows : operand.GetArea(0).Columns),
        OperandKind.Array => Operand.Of(operand.Array!.GetLength(rows ? 0 : 1)),
        _ when operand.IsError => operand,
        _ => Operand.Of(1),
    };

    private static Operand Type(FormulaEvaluator e, in Operand operand)
    {
        var value = e.ToValue(operand);
        return Operand.Of(operand.Kind == OperandKind.Array ? 64 : value.Kind switch
        {
            ExcelValueKind.Text => 2,
            ExcelValueKind.Boolean => 4,
            ExcelValueKind.Error => 16,
            _ => 1,
        });
    }

    // A grid of values: a reference's first area, an array, or a single value.
    private readonly struct Grid(FormulaEvaluator e, Operand operand)
    {
        public int Rows => operand.Kind switch
        {
            OperandKind.Reference => operand.GetArea(0).Rows,
            OperandKind.Array => operand.Array!.GetLength(0),
            _ => 1,
        };

        public int Columns => operand.Kind switch
        {
            OperandKind.Reference => operand.GetArea(0).Columns,
            OperandKind.Array => operand.Array!.GetLength(1),
            _ => 1,
        };

        public ExcelValue this[int row, int column] => operand.Kind switch
        {
            OperandKind.Reference => e.CellValue(operand.GetArea(0), operand.GetArea(0).FirstRow + row, operand.GetArea(0).FirstColumn + column),
            OperandKind.Array => operand.Array![row, column],
            _ => e.ToValue(operand),
        };

        public bool IsReference => operand.Kind == OperandKind.Reference;

        public Operand Cell(int row, int column) => IsReference
            ? Operand.Of(CellArea.Of(operand.GetArea(0).FirstRow + row, operand.GetArea(0).FirstColumn + column) with { Source = operand.GetArea(0).Source })
            : Operand.Of(this[row, column]);
    }

    // INDEX: the cell or element at a row and column, counting from 1; outside its array #REF! (docs/Calculation.md).
    private static Operand Index(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (a[0].IsError)
        {
            // An error in place of the array is the result (INDEX(MINVERSE(singular),2,3) is #NUM!, Excel 1.5).
            return a[0];
        }

        var grid = new Grid(e, a[0]);
        double row = 0, column = 0;
        if (a.Length > 1 && a[1].Kind != OperandKind.Missing && !TryNumber(e, a[1], out row, out var error))
        {
            return error;
        }

        if (a.Length > 2 && a[2].Kind != OperandKind.Missing && !TryNumber(e, a[2], out column, out error))
        {
            return error;
        }

        int r = (int)Math.Truncate(row), c = (int)Math.Truncate(column);
        if (grid.Rows == 1 && a.Length == 2)
        {
            (r, c) = (1, r);
        }
        else if (c == 0 && grid.Columns == 1)
        {
            c = 1;
        }

        if (r < 1 || c < 1 || r > grid.Rows || c > grid.Columns)
        {
            return Operand.Of(ExcelError.Reference);
        }

        return grid.Cell(r - 1, c - 1);
    }

    // The position of the last value not greater than the one looked up in a sorted vector, as LOOKUP, VLOOKUP and
    // HLOOKUP and MATCH's type 1 find it; -1 if every value is greater.
    private static int FindSorted(Grid grid, bool down, ExcelValue value)
    {
        int count = down ? grid.Rows : grid.Columns;
        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.IsEmpty)
            {
                continue;
            }

            if (FormulaEvaluator.CompareValues(candidate, value) > 0)
            {
                break;
            }

            found = i;
        }

        return found;
    }

    private static Operand Lookup(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        var value = e.ToValue(a[0]);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        var vector = new Grid(e, a[1]);
        if (a.Length == 2)
        {
            // An array form: look in the first column (or row, when it is wider than tall) and return from the last.
            bool down = vector.Rows >= vector.Columns;
            int i = FindSorted(vector, down, value);
            return i < 0 ? Operand.Of(ExcelError.NotAvailable) : down ? vector.Cell(i, vector.Columns - 1) : vector.Cell(vector.Rows - 1, i);
        }

        bool vertical = vector.Columns == 1;
        int found = FindSorted(vector, vertical, value);
        if (found < 0)
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        var result = new Grid(e, a[2]);
        return result.Columns == 1 ? (found < result.Rows ? result.Cell(found, 0) : Operand.Of(ExcelError.Reference))
            : (found < result.Columns ? result.Cell(0, found) : Operand.Of(ExcelError.Reference));
    }

    private static Operand TableLookup(FormulaEvaluator e, ReadOnlySpan<Operand> a, bool vertical)
    {
        var value = e.ToValue(a[0]);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        if (!TryNumber(e, a[2], out double index, out var error))
        {
            return error;
        }

        var table = new Grid(e, a[1]);
        int n = (int)Math.Truncate(index);
        if (n < 1 || n > (vertical ? table.Columns : table.Rows))
        {
            return Operand.Of(n < 1 ? ExcelError.Value : ExcelError.Reference);
        }

        int found = FindSorted(table, vertical, value);
        return found < 0 ? Operand.Of(ExcelError.NotAvailable) : vertical ? table.Cell(found, n - 1) : table.Cell(n - 1, found);
    }

    // MATCH: type 1 the last value not greater, 0 the first equal (ignoring case), -1 the last not smaller.
    private static Operand Match(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        var value = e.ToValue(a[0]);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        double type = 1;
        if (a.Length > 2 && a[2].Kind != OperandKind.Missing && !TryNumber(e, a[2], out type, out var error))
        {
            return error;
        }

        var grid = new Grid(e, a[1]);
        bool down = grid.Columns == 1;
        int count = down ? grid.Rows : grid.Columns;
        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.IsEmpty)
            {
                continue;
            }

            int order = FormulaEvaluator.CompareValues(candidate, value);
            if (type == 0)
            {
                if (order == 0)
                {
                    found = i;
                    break;
                }
            }
            else if (type > 0 ? order <= 0 : order >= 0)
            {
                found = i;
            }
            else
            {
                break;
            }
        }

        return found < 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(found + 1);
    }

    // ---- Dates --------------------------------------------------------------------------------------------------

    private static Operand Date(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double y, out var error) || !TryNumber(e, a[1], out double m, out error) || !TryNumber(e, a[2], out double d, out error))
        {
            return error;
        }

        return ExcelDates.TryDate(y, m, d, out double serial) ? Operand.Of(serial) : Operand.Of(ExcelError.Number);
    }

    // TIME: a negative part is #NUM!; the parts carry and the hours wrap at 24 (docs/Calculation.md).
    private static Operand Time(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double h, out var error) || !TryNumber(e, a[1], out double m, out error) || !TryNumber(e, a[2], out double s, out error))
        {
            return error;
        }

        return ExcelDates.TryTime(h, m, s, out double serial) ? Operand.Of(serial) : Operand.Of(ExcelError.Number);
    }

    // DAY, MONTH, YEAR, WEEKDAY, HOUR, MINUTE and SECOND: the serial to the nearest second, split as the Macintosh
    // splits seconds since 1904 (09.1b, 2f.10); Sunday is weekday 1.
    private static Operand DatePart(FormulaEvaluator e, ReadOnlySpan<Operand> a, FunctionNumber number)
    {
        if (!TryNumber(e, a[0], out double serial, out var error))
        {
            return error;
        }

        if (!ExcelDates.TryParts(serial, out var parts))
        {
            return Operand.Of(ExcelError.Number);
        }

        return Operand.Of(number switch
        {
            FunctionNumber.Day => parts.Day,
            FunctionNumber.Month => parts.Month,
            FunctionNumber.Year => parts.Year,
            FunctionNumber.Weekday => parts.Weekday,
            FunctionNumber.Hour => parts.Hour,
            FunctionNumber.Minute => parts.Minute,
            _ => parts.Second,
        });
    }

    // ---- Finance ------------------------------------------------------------------------------------------------

    /// <summary>
    /// NPV (<c>42.00</c>, the callbacks 20 and 12 of <c>12.02</c>, <c>42.01</c>): the first value as it is, each later one divided by a factor
    /// multiplied up by g = 1 + rate, the sum then divided by g once: (v₁ + v₂/g + v₃/g² + …)/g.
    /// </summary>
    private static Operand Npv(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryNumber(e, a[0], out double rate, out var error))
        {
            return error;
        }

        var numbers = t_numbers ??= [];
        if (!TryNumbers(e, a[1..], numbers, out var code))
        {
            return Operand.Of(code);
        }

        if (numbers.Count == 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        return Settle(e, NetPresentValue(ref e.Arithmetic, rate, numbers));
    }

    private static double NetPresentValue(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
        => arithmetic.Divide(DiscountedSum(ref arithmetic, rate, numbers), arithmetic.Add(1, rate));

    // v₁ + v₂/g + v₃/g² + … with g = 1 + rate, the factor multiplied up by g for each value after the first (the
    // callbacks 20 and 12 of 12.02).
    private static double DiscountedSum(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
    {
        double g = arithmetic.Add(1, rate), factor = 1, total = numbers[0];
        for (int i = 1; i < numbers.Count; i++)
        {
            factor = arithmetic.Multiply(factor, g);
            total = arithmetic.Add(arithmetic.Divide(numbers[i], factor), total);
        }

        return total;
    }

    /// <summary>
    /// PV, FV, NPER and PMT (<c>2f.08</c>–<c>2f.0c</c>), in Excel's order of operations: g = (1 + rate)^nper by the power
    /// operator, k = (g − 1)/rate, times (1 + rate) for payments at the start (type ≠ 0); then PV = −(k·pmt + fv)/g,
    /// FV = −(pv·g + k·pmt), PMT = −(pv·g + fv)/k and NPER = ln((c − fv·rate)/(c + pv·rate))/ln(1 + rate) with
    /// c = pmt, times (1 + rate) for type ≠ 0. At a rate of 0, PV and FV are −(nper·pmt + the other) and PMT and NPER
    /// −(pv + fv) over the other.
    /// </summary>
    private static Operand Annuity(FormulaEvaluator e, ReadOnlySpan<Operand> a, FunctionNumber number)
    {
        Span<double> x = stackalloc double[5];
        x.Clear();
        for (int i = 0; i < Math.Min(5, a.Length); i++)
        {
            if (a[i].Kind != OperandKind.Missing && !TryNumber(e, a[i], out x[i], out var error))
            {
                return error;
            }
        }

        return Settle(e, AnnuityValue(ref e.Arithmetic, number, x, hasFourth: a.Length >= 4, start: a.Length >= 5 && x[4] != 0));
    }

    // PV, FV, NPER or PMT of rate, nper or pmt and the rest, as Annuity describes.
    private static double AnnuityValue(ref ExcelArithmetic arithmetic, FunctionNumber number, ReadOnlySpan<double> x, bool hasFourth, bool start)
    {
        double rate = x[0];
        if (rate == 0)
        {
            // PV and FV: -(nper·pmt + fv or pv); PMT and NPER: -(pv + fv)/(nper or pmt).
            double sum = number is FunctionNumber.Pv or FunctionNumber.Fv ? arithmetic.Multiply(x[1], x[2]) : x[2];
            if (hasFourth)
            {
                sum = arithmetic.Add(sum, x[3]);
            }

            return ExcelArithmetic.Negate(number is FunctionNumber.Pv or FunctionNumber.Fv ? sum : arithmetic.Divide(sum, x[1]));
        }

        double onePlus = arithmetic.Add(rate, 1);
        if (number == FunctionNumber.Nper)
        {
            double c = start ? arithmetic.Multiply(onePlus, x[1]) : x[1];
            double lnRate = ExcelMath.Ln(ref arithmetic, onePlus);
            double denominator = arithmetic.Add(arithmetic.Multiply(x[2], rate), c);
            double numerator = hasFourth ? arithmetic.Add(-arithmetic.Multiply(x[3], rate), c) : c;
            return arithmetic.Divide(ExcelMath.Ln(ref arithmetic, arithmetic.Divide(numerator, denominator)), lnRate);
        }

        double g = arithmetic.Power(onePlus, x[1]);
        double k = arithmetic.Divide(arithmetic.Subtract(g, 1), rate);
        if (start)
        {
            k = arithmetic.Multiply(k, onePlus);
        }

        double result = number switch
        {
            FunctionNumber.Pv => arithmetic.Divide(hasFourth ? arithmetic.Add(arithmetic.Multiply(k, x[2]), x[3]) : arithmetic.Multiply(k, x[2]), g),
            FunctionNumber.Fv => hasFourth ? arithmetic.Add(arithmetic.Multiply(x[3], g), arithmetic.Multiply(k, x[2])) : arithmetic.Multiply(k, x[2]),
            _ => arithmetic.Divide(hasFourth ? arithmetic.Add(arithmetic.Multiply(x[2], g), x[3]) : arithmetic.Multiply(x[2], g), k),
        };
        return ExcelArithmetic.Negate(result);
    }

    // A result, or the error the formula's arithmetic flagged.
    private static Operand Settle(FormulaEvaluator e, double value)
        => e.Arithmetic.Failed ? Operand.Of(e.Arithmetic.Error) : Operand.Of(value);

    /// <summary>
    /// RATE (<c>4a.02</c>, <c>4a.04</c>): the rate at which FV(rate, nper, pmt, pv, type) comes to fv, found as IRR
    /// finds its rate. The guess defaults to 0.1.
    /// </summary>
    private static Operand Rate(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        // x is FV's arguments: the rate being tried, then nper, pmt, pv and type.
        Span<double> x = stackalloc double[5];
        x.Clear();
        double fv = 0, guess = 0.1;
        for (int i = 0; i < a.Length; i++)
        {
            double value = 0;
            if (a[i].Kind != OperandKind.Missing && !TryNumber(e, a[i], out value, out var error))
            {
                return error;
            }

            switch (i)
            {
                case < 3:
                    x[i + 1] = value;
                    break;
                case 3:
                    fv = value;
                    break;
                case 4:
                    x[4] = value;
                    break;
                default:
                    guess = value;
                    break;
            }
        }

        bool start = a.Length >= 5 && x[4] != 0;
        return FindRate(e, guess, static (ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem) =>
        {
            problem.Arguments[0] = rate;
            return arithmetic.Subtract(AnnuityValue(ref arithmetic, FunctionNumber.Fv, problem.Arguments, hasFourth: true, problem.Start), problem.Target);
        }, new RateProblem(x, fv, start, null));
    }

    /// <summary>
    /// IRR (<c>4a.02</c>, <c>4a.03</c>): the rate at which the values' NPV is 0, from a guess that defaults to 0.1. The
    /// value it searches on is NPV's sum before its last division by 1 + rate (v₁ + v₂/g + …), which decides the path
    /// and when it stops.
    /// </summary>
    private static Operand Irr(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        // A guess left out of IRR(values,) is 0, as in the annuity functions.
        double guess = a.Length > 1 ? 0 : 0.1;
        if (a.Length > 1 && a[1].Kind != OperandKind.Missing && !TryNumber(e, a[1], out guess, out var error))
        {
            return error;
        }

        // The values are read when the NPV is first worked out, after the guess is checked.
        if (NotAboveMinusOne(ref e.Arithmetic, guess))
        {
            return Operand.Of(ExcelError.Value);
        }

        // An error among the values, or none at all, is #VALUE! (4a.03), whatever the error.
        var numbers = t_numbers ??= [];
        if (!TryNumbers(e, a[..1], numbers, out _) || numbers.Count == 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        return FindRate(e, guess, static (ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem)
            => DiscountedSum(ref arithmetic, rate, problem.Values!), new RateProblem(default, 0, false, numbers));
    }

    private ref struct RateProblem(Span<double> arguments, double target, bool start, List<double>? values)
    {
        public Span<double> Arguments = arguments;
        public readonly double Target = target;
        public readonly bool Start = start;
        public readonly List<double>? Values = values;
    }

    private delegate double RateFunction(ref ExcelArithmetic arithmetic, double rate, ref RateProblem problem);

    private static bool NotAboveMinusOne(ref ExcelArithmetic arithmetic, double rate) => ExcelArithmetic.Sign(arithmetic.Add(rate, 1)) <= 0;

    /// <summary>
    /// The secant search RATE and IRR share (<c>4a.02</c>): a rate of −1 or less as the guess is #VALUE!. f is worked
    /// out at the guess x₀ and at x₁ = x₀ ± 0.001 (towards 0 for f below 0), then the two points take turns: the older
    /// is replaced by x − (x − x_old)·f(x)/(f(x) − f(x_old)), from the newer point x. Where the two values of f are
    /// equal the older point first moves 0.001 towards the newer, and it is #NUM! if they are still equal. The search
    /// ends when |f| ≤ 0.0001, with #NUM! after 20 rounds of two steps or at a rate of −1 or less. Each value of f takes
    /// the arithmetic's flags with it: an overflow or a division by zero since the last one is that error.
    /// </summary>
    private static Operand FindRate(FormulaEvaluator e, double guess, RateFunction f, RateProblem problem)
    {
        ref var arithmetic = ref e.Arithmetic;
        if (NotAboveMinusOne(ref arithmetic, guess))
        {
            return Operand.Of(ExcelError.Value);
        }

        double step = 1 / 1000.0, tolerance = 1 / 10000.0;
        double x0 = guess;
        if (!TryEvaluate(ref arithmetic, f, x0, ref problem, out double f0, out var error))
        {
            return error;
        }

        double x1 = arithmetic.Add(ExcelArithmetic.Sign(f0) < 0 ? -step : step, x0);
        if (!TryEvaluate(ref arithmetic, f, x1, ref problem, out double f1, out error))
        {
            return error;
        }

        for (int round = 0; round < 20; round++)
        {
            // The older point x0 is replaced from x1.
            if (ExcelArithmetic.Sign(arithmetic.Subtract(f1, f0)) == 0)
            {
                x0 = arithmetic.Add(ExcelArithmetic.Sign(arithmetic.Subtract(x0, x1)) > 0 ? -step : step, x0);
                if (!TryEvaluate(ref arithmetic, f, x0, ref problem, out f0, out error))
                {
                    return error;
                }
            }

            if (!TrySecant(ref arithmetic, f, ref x0, ref f0, x1, f1, tolerance, ref problem, out bool found, out error))
            {
                return error;
            }

            if (found)
            {
                return Found(e, x0);
            }

            // Then x1 from x0.
            if (ExcelArithmetic.Sign(arithmetic.Subtract(f0, f1)) == 0)
            {
                x1 = arithmetic.Add(ExcelArithmetic.Sign(arithmetic.Subtract(x1, x0)) > 0 ? -step : step, x1);
                if (!TryEvaluate(ref arithmetic, f, x1, ref problem, out f1, out error))
                {
                    return error;
                }
            }

            if (!TrySecant(ref arithmetic, f, ref x1, ref f1, x0, f0, tolerance, ref problem, out found, out error))
            {
                return error;
            }

            if (found)
            {
                return Found(e, x1);
            }
        }

        return Operand.Of(ExcelError.Number);
    }

    // Replaces the older point with the secant from the newer one; #NUM! where f is the same at both.
    private static bool TrySecant(ref ExcelArithmetic arithmetic, RateFunction f, ref double older, ref double fOlder, double newer, double fNewer, double tolerance, ref RateProblem problem, out bool found, out Operand error)
    {
        found = false;
        double difference = arithmetic.Subtract(fNewer, fOlder);
        if (ExcelArithmetic.Sign(difference) == 0)
        {
            error = Operand.Of(ExcelError.Number);
            return false;
        }

        double shift = arithmetic.Divide(arithmetic.Multiply(arithmetic.Subtract(newer, older), fNewer), difference);
        older = ExcelArithmetic.Negate(arithmetic.Subtract(shift, newer));
        if (!TryEvaluate(ref arithmetic, f, older, ref problem, out fOlder, out error))
        {
            return false;
        }

        found = ExcelArithmetic.Sign(arithmetic.Subtract(Math.Abs(fOlder), tolerance)) <= 0;
        return true;
    }

    // f at a rate: the flags raised since the last value, its own arithmetic's included, make it an error.
    private static bool TryEvaluate(ref ExcelArithmetic arithmetic, RateFunction f, double rate, ref RateProblem problem, out double value, out Operand error)
    {
        value = f(ref arithmetic, rate, ref problem);
        bool failed = arithmetic.Failed;
        error = failed ? Operand.Of(arithmetic.Error) : default;
        arithmetic = default;
        return !failed;
    }

    private static Operand Found(FormulaEvaluator e, double rate)
        => NotAboveMinusOne(ref e.Arithmetic, rate) ? Operand.Of(ExcelError.Number) : Settle(e, rate);

    /// <summary>
    /// MIRR (<c>42.09</c>, <c>42.0a</c>, and the native callback 18 of <c>12.02</c> for each value): the values above 0
    /// discounted at the reinvestment rate and the rest at the finance rate, each by its own factor multiplied up for
    /// every value, P = Σ vᵢ/(1 + rr)ⁱ and N = Σ vᵢ/(1 + fr)ⁱ; then (−P·(1 + rr)ⁿ/(1 + rr)/N)^(1/(n − 1)) − 1 by the
    /// power operator. A value counts as above 0 when the top 16 bits of its double, taken as signed, are.
    /// </summary>
    private static Operand Mirr(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        var numbers = t_numbers ??= [];
        if (!TryNumbers(e, a[..1], numbers, out var code))
        {
            return Operand.Of(code);
        }

        if (!TryNumber(e, a[1], out double finance, out var error) || !TryNumber(e, a[2], out double reinvest, out error))
        {
            return error;
        }

        ref var arithmetic = ref e.Arithmetic;
        double financeFactor = 1, reinvestFactor = 1, positive = 0, negative = 0;
        double financeGrowth = arithmetic.Add(1, finance), reinvestGrowth = arithmetic.Add(1, reinvest);
        foreach (double value in numbers)
        {
            if ((short)(BitConverter.DoubleToInt64Bits(value) >> 48) > 0)
            {
                positive = arithmetic.Add(arithmetic.Divide(value, reinvestFactor), positive);
            }
            else
            {
                negative = arithmetic.Add(arithmetic.Divide(value, financeFactor), negative);
            }

            reinvestFactor = arithmetic.Multiply(reinvestFactor, reinvestGrowth);
            financeFactor = arithmetic.Multiply(financeFactor, financeGrowth);
        }

        int n = numbers.Count;
        if (n >= 65536)
        {
            return Operand.Of(ExcelError.Number);
        }

        double ratio = arithmetic.Divide(ExcelArithmetic.Negate(arithmetic.Divide(arithmetic.Multiply(positive, reinvestFactor), reinvestGrowth)), negative);
        double power = arithmetic.Divide(1, n - 1);
        return Settle(e, arithmetic.Subtract(arithmetic.Power(ratio, power), 1));
    }
}
