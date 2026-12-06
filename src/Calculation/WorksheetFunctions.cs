using MacExcelReader.Internal;
using System.Globalization;

namespace MacExcelReader;

/// <summary>
/// Excel 1.x's worksheet functions, by function number (spec §15.3). A function the calculator does not implement
/// leaves the formula unsupported, so it keeps its saved result.
/// </summary>
internal static partial class WorksheetFunctions
{
    public static bool TryCall(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments, out Operand result)
    {
        result = number switch
        {
            FunctionNumber.Count => Count(e, arguments),
            FunctionNumber.If => If(e, arguments),
            FunctionNumber.Isna when arguments is [_] => Operand.Of(e.ToValue(arguments[0]) is { Kind: ExcelValueKind.Error, Error: ExcelError.NotAvailable }),
            FunctionNumber.Iserror when arguments is [_] => Operand.Of(e.ToValue(arguments[0]).Kind == ExcelValueKind.Error),
            FunctionNumber.Sum => Aggregate(e, arguments, Sum),
            FunctionNumber.Average => Aggregate(e, arguments, Average),
            FunctionNumber.Min => Aggregate(e, arguments, Min),
            FunctionNumber.Max => Aggregate(e, arguments, Max),
            FunctionNumber.Row => RowOrColumn(e, arguments, row: true),
            FunctionNumber.Column => RowOrColumn(e, arguments, row: false),
            FunctionNumber.Na => Operand.Of(ExcelError.NotAvailable),
            FunctionNumber.Npv => Npv(e, arguments),
            FunctionNumber.Stdev => Aggregate(e, arguments, StandardDeviation),
            FunctionNumber.Dollar => Format(e, arguments, dollar: true),
            FunctionNumber.Fixed => Format(e, arguments, dollar: false),
            FunctionNumber.Sin when arguments is [_] => Math1(e, arguments[0], ExcelMath.Sin),
            FunctionNumber.Cos when arguments is [_] => Math1(e, arguments[0], ExcelMath.Cos),
            FunctionNumber.Tan when arguments is [_] => Math1(e, arguments[0], ExcelMath.Tan),
            FunctionNumber.Atan when arguments is [_] => Math1(e, arguments[0], ExcelMath.Atan),
            FunctionNumber.Pi => Operand.Of(Math.PI),
            FunctionNumber.Sqrt when arguments is [_] => Math1(e, arguments[0], ExcelMath.Sqrt),
            FunctionNumber.Exp when arguments is [_] => Math1(e, arguments[0], ExcelMath.Exp),
            FunctionNumber.Ln when arguments is [_] => Math1(e, arguments[0], ExcelMath.Ln),
            FunctionNumber.Log10 when arguments is [_] => Math1(e, arguments[0], ExcelMath.Log10),
            FunctionNumber.Abs when arguments is [_] => Number1(e, arguments[0], Math.Abs),
            FunctionNumber.Int when arguments is [_] => Number1(e, arguments[0], Math.Floor),
            FunctionNumber.Sign when arguments is [_] => Number1(e, arguments[0], Sign),
            FunctionNumber.Round => Round(e, arguments),
            FunctionNumber.Lookup => Lookup(e, arguments),
            FunctionNumber.Index => Index(e, arguments),
            FunctionNumber.Rept => Rept(e, arguments),
            FunctionNumber.Mid => Mid(e, arguments),
            FunctionNumber.Len when arguments is [_] => Text1(e, arguments[0], t => Operand.Of(t.Length)),
            FunctionNumber.Value => Value(e, arguments),
            FunctionNumber.True => Operand.Of(true),
            FunctionNumber.False => Operand.Of(false),
            FunctionNumber.And => Logical(e, arguments, and: true),
            FunctionNumber.Or => Logical(e, arguments, and: false),
            FunctionNumber.Not when arguments is [_] => Not(e, arguments[0]),
            FunctionNumber.Mod => Mod(e, arguments),
            FunctionNumber.Dcount or FunctionNumber.Dsum or FunctionNumber.Daverage or FunctionNumber.Dmin or FunctionNumber.Dmax or FunctionNumber.Dstdev or FunctionNumber.Dvar => Database(e, arguments, number),
            FunctionNumber.Linest or FunctionNumber.Trend or FunctionNumber.Logest or FunctionNumber.Growth => Regression(e, arguments, number),
            FunctionNumber.Rand => Operand.Of((ushort)e.NextRandom() / 65536.0),
            FunctionNumber.Offset => Offset(e, arguments),
            FunctionNumber.Absref => AbsRef(e, arguments),
            FunctionNumber.Relref when arguments is [_, _] => RelRef(arguments[0], arguments[1]),
            FunctionNumber.Deref when arguments is [_] => Operand.Of(e.ToValue(arguments[0])),
            FunctionNumber.GetFormula when arguments is [_] => GetFormula(e, arguments[0]),
            FunctionNumber.GetName when arguments is [_] => GetName(e, arguments[0]),
            FunctionNumber.Reftext => RefText(e, arguments),
            FunctionNumber.Textref => TextRef(e, arguments),
            FunctionNumber.Indirect => Indirect(e, arguments),
            FunctionNumber.GetDef => GetDef(e, arguments),
            FunctionNumber.Iserr when arguments is [_] => Operand.Of(e.ToValue(arguments[0]) is { Kind: ExcelValueKind.Error } v && v.Error != ExcelError.NotAvailable),
            FunctionNumber.Istext when arguments is [_] => Operand.Of(FirstCellValue(e, arguments[0]).Kind == ExcelValueKind.Text),
            FunctionNumber.Isnontext when arguments is [_] => Operand.Of(FirstCellValue(e, arguments[0]).Kind != ExcelValueKind.Text),
            FunctionNumber.Isnumber when arguments is [_] => Operand.Of(FirstCellValue(e, arguments[0]).Kind == ExcelValueKind.Number),
            FunctionNumber.Islogical when arguments is [_] => Operand.Of(FirstCellValue(e, arguments[0]).Kind == ExcelValueKind.Boolean),
            FunctionNumber.Isblank when arguments is [_] => Operand.Of(FirstCellValue(e, arguments[0]).Kind == ExcelValueKind.Empty),
            FunctionNumber.Left or FunctionNumber.Right => LeftOrRight(e, arguments, left: number == FunctionNumber.Left),
            FunctionNumber.Find => Find(e, arguments),
            FunctionNumber.Replace => Replace(e, arguments),
            FunctionNumber.Substitute => Substitute(e, arguments),
            FunctionNumber.Code when arguments is [_] => Text1(e, arguments[0], Code),
            FunctionNumber.Char => Char(e, arguments),
            FunctionNumber.Upper when arguments is [_] => Text1(e, arguments[0], Upper),
            FunctionNumber.Lower when arguments is [_] => Text1(e, arguments[0], Lower),
            FunctionNumber.Proper when arguments is [_] => Text1(e, arguments[0], Proper),
            FunctionNumber.Trim when arguments is [_] => Text1(e, arguments[0], Trim),
            FunctionNumber.Clean when arguments is [_] => Text1(e, arguments[0], Clean),
            FunctionNumber.Exact when arguments is [_, _] => Exact(e, arguments[0], arguments[1]),
            FunctionNumber.T when arguments is [_] => T(e, arguments[0]),
            FunctionNumber.N when arguments is [_] => N(e, arguments[0]),
            FunctionNumber.Datevalue or FunctionNumber.Timevalue => DateOrTimeValue(e, arguments, date: number == FunctionNumber.Datevalue),
            FunctionNumber.Log => Log(e, arguments),
            FunctionNumber.Trunc when arguments is [_] => Number1(e, arguments[0], Math.Truncate),
            FunctionNumber.Fact => Fact(e, arguments),
            FunctionNumber.Mdeterm => Mdeterm(e, arguments),
            FunctionNumber.Minverse => Minverse(e, arguments),
            FunctionNumber.Mmult => Mmult(e, arguments),
            FunctionNumber.Sln => Sln(e, arguments),
            FunctionNumber.Syd => Syd(e, arguments),
            FunctionNumber.Ddb => Ddb(e, arguments),
            FunctionNumber.Ipmt or FunctionNumber.Ppmt => InterestOrPrincipal(e, arguments, interest: number == FunctionNumber.Ipmt),
            FunctionNumber.Product => Aggregate(e, arguments, Product),
            FunctionNumber.Counta => CountAll(e, arguments),
            FunctionNumber.Stdevp => Aggregate(e, arguments, PopulationStandardDeviation),
            FunctionNumber.Varp => Aggregate(e, arguments, PopulationVariance),
            FunctionNumber.Dproduct or FunctionNumber.Dcounta or FunctionNumber.Dstdevp or FunctionNumber.Dvarp => Database(e, arguments, number),
            FunctionNumber.Cell => Cell(e, arguments),
            FunctionNumber.GetCell => GetCell(e, arguments),
            FunctionNumber.GetDocument => GetDocument(e, arguments),
            FunctionNumber.GetWindow => GetWindow(e, arguments),
            FunctionNumber.GetWorkspace => GetWorkspace(e, arguments),
            FunctionNumber.Now => Operand.Of(ExcelDates.Now(e.LocalNow)),
            FunctionNumber.Var => Aggregate(e, arguments, Variance),
            FunctionNumber.Text => TextFunction(e, arguments),
            FunctionNumber.Pv or FunctionNumber.Fv or FunctionNumber.Nper or FunctionNumber.Pmt => Annuity(e, arguments, number),
            FunctionNumber.Rate => Rate(e, arguments),
            FunctionNumber.Mirr => Mirr(e, arguments),
            FunctionNumber.Irr => Irr(e, arguments),
            FunctionNumber.Match => Match(e, arguments),
            FunctionNumber.Date => Date(e, arguments),
            FunctionNumber.Time => Time(e, arguments),
            FunctionNumber.Day or FunctionNumber.Month or FunctionNumber.Year or FunctionNumber.Weekday or FunctionNumber.Hour or FunctionNumber.Minute or FunctionNumber.Second => DatePart(e, arguments, number),
            FunctionNumber.Areas when arguments is [_] => arguments[0].Kind == OperandKind.Reference ? Operand.Of(arguments[0].AreaCount) : Operand.Of(ExcelError.Value),
            FunctionNumber.Rows when arguments is [_] => Dimension(arguments[0], rows: true),
            FunctionNumber.Columns when arguments is [_] => Dimension(arguments[0], rows: false),
            FunctionNumber.Search => Search(e, arguments),
            FunctionNumber.Transpose when arguments is [_] => Transpose(e, arguments[0]),
            FunctionNumber.Type when arguments is [_] => Type(e, arguments[0]),
            FunctionNumber.Atan2 => Math2(e, arguments, ExcelMath.Atan2),
            FunctionNumber.Asin when arguments is [_] => Math1(e, arguments[0], ExcelMath.Asin),
            FunctionNumber.Acos when arguments is [_] => Math1(e, arguments[0], ExcelMath.Acos),
            FunctionNumber.Choose => Choose(e, arguments),
            FunctionNumber.Hlookup => TableLookup(e, arguments, vertical: false),
            FunctionNumber.Vlookup => TableLookup(e, arguments, vertical: true),
            FunctionNumber.Isref when arguments is [_] => Operand.Of(arguments[0].Kind == OperandKind.Reference),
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

    // An argument's number, or the default when it was left out.
    private static bool TryNumberOr(FormulaEvaluator e, in Operand argument, double otherwise, out double number, out Operand error)
    {
        if (argument.IsGiven())
        {
            return TryNumber(e, argument, out number, out error);
        }

        number = otherwise;
        error = default;
        return true;
    }

    private static bool TryNumber(FormulaEvaluator e, in Operand operand, out double number, out Operand error)
    {
        if (e.TryNumber(e.ToValue(operand), out number, out var code))
        {
            error = default;
            return true;
        }

        error = Operand.Of(code);
        return false;
    }

    private static bool TryText(FormulaEvaluator e, in Operand operand, out string text, out Operand error)
    {
        if (e.TryText(e.ToValue(operand), out text, out var code))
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

    // The numbers of a SUM-like function's arguments: a number typed as an argument, TRUE or FALSE, or text that reads
    // as a number counts; in a reference or array only numbers count. An error is the result.
    private static bool TryNumbers(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, List<double> numbers, out ExcelError error)
    {
        using var valuesLease = ScratchList<(ExcelValue Value, bool Direct)>.Rent(out var values);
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
                    if (!e.TryNumber(value, out double number, out error))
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
        using var numbersLease = ScratchList<double>.Rent(out var numbers);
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

    // COUNT counts the numbers among its arguments, and any value given directly that converts to a number: TRUE and
    // FALSE, and text that reads as one ("5", "$5", "1/2/84"), in every release (docs/Calculation.md; `Count Text`).
    private static Operand Count(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        using var valuesLease = ScratchList<(ExcelValue Value, bool Direct)>.Rent(out var values);
        int count = 0;
        foreach (var argument in arguments)
        {
            values.Clear();
            Values(e, argument, values);
            foreach (var (value, direct) in values)
            {
                if (value.Kind == ExcelValueKind.Number
                    || (direct && value.Kind is ExcelValueKind.Boolean or ExcelValueKind.Text && e.TryNumber(value, out _, out _)))
                {
                    count++;
                }
            }
        }

        return Operand.Of(count);
    }

    private static Operand Logical(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool and)
    {
        using var valuesLease = ScratchList<(ExcelValue Value, bool Direct)>.Rent(out var values);
        bool result = and, counted = false;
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

                // In a reference or an array only TRUE and FALSE count, so OR({1,2,3}) and OR(E1) of a number are
                // #VALUE!, there being nothing to go by (`Calc Types`).
                if (!direct && value.Kind != ExcelValueKind.Boolean)
                {
                    continue;
                }

                if (!FormulaEvaluator.TryBoolean(value, out bool b, out var error))
                {
                    return Operand.Of(error);
                }

                result = and ? result && b : result || b;
                counted = true;
            }
        }

        return counted ? Operand.Of(result) : Operand.Of(ExcelError.Value);
    }

    private static Operand Not(FormulaEvaluator e, in Operand logical)
        => FormulaEvaluator.TryBoolean(e.ToValue(logical), out bool b, out var error) ? Operand.Of(!b) : Operand.Of(error);

    // ---- IF and CHOOSE ------------------------------------------------------------------------------------------

    private static Operand If(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (conditionArgument, whenTrue, whenFalse) = arguments;
        if (conditionArgument.IsArrayLike)
        {
            return IfEach(e, arguments);
        }

        if (!FormulaEvaluator.TryBoolean(e.ToValue(conditionArgument), out bool condition, out var error))
        {
            return Operand.Of(error);
        }

        if (condition)
        {
            return whenTrue.IsGiven() ? whenTrue : Operand.Of(true);
        }

        return whenFalse.IsGiven() ? whenFalse : Operand.Of(false);
    }

    // IF with an array of conditions in an array formula (`{=IF(A1:A3>1,"y","n")}`): each element picks from the matching
    // elements of the other two.
    private static Operand IfEach(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (conditionArgument, _) = arguments;
        int rows = 1, columns = 1;
        foreach (var operand in arguments)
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
                if (!FormulaEvaluator.TryBoolean(e.Element(conditionArgument, r, c), out bool condition, out var error))
                {
                    result[r, c] = ExcelValue.FromError(error);
                    continue;
                }

                int branch = condition ? 1 : 2;
                result[r, c] = arguments.Length > branch && arguments[branch].IsGiven() ? e.Element(arguments[branch], r, c) : ExcelValue.FromBoolean(condition);
            }
        }

        return Operand.Of(result);
    }

    // CHOOSE truncates its index (docs/Calculation.md).
    private static Operand Choose(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var indexArgument, ..])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, indexArgument, out double index, out var error))
        {
            return error;
        }

        int i = (int)Math.Truncate(index);
        return i >= 1 && i < arguments.Length ? arguments[i] : Operand.Of(ExcelError.Value);
    }

    // ---- Numbers ------------------------------------------------------------------------------------------------

    private delegate double MathFunction(ref ExcelArithmetic arithmetic, double x);

    private delegate double MathFunction2(ref ExcelArithmetic arithmetic, double x, double y);

    private static Operand Math1(FormulaEvaluator e, in Operand number, MathFunction function)
    {
        if (!TryNumber(e, number, out double x, out var error))
        {
            return error;
        }

        var arithmetic = default(ExcelArithmetic);
        double result = function(ref arithmetic, x);
        return arithmetic.Failed ? Operand.Of(arithmetic.Error) : Operand.Of(result);
    }

    private static Operand Math2(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, MathFunction2 function)
    {
        var (xArgument, yArgument) = arguments;
        if (!TryNumber(e, xArgument, out double x, out var error) || !TryNumber(e, yArgument, out double y, out error))
        {
            return error;
        }

        var arithmetic = default(ExcelArithmetic);
        double result = function(ref arithmetic, x, y);
        return arithmetic.Failed ? Operand.Of(arithmetic.Error) : Operand.Of(result);
    }

    private static Operand Number1(FormulaEvaluator e, in Operand number, Func<double, double> function)
        => TryNumber(e, number, out double x, out var error) ? Operand.Of(function(x)) : error;

    // SIGN goes by the sign bit (2f.03): 0 is 0, but negative zero (=SIGN(-0)) is -1.
    private static double Sign(double x) => x == 0 && !double.IsNegative(x) ? 0 : double.IsNegative(x) ? -1 : 1;

    /// <summary>
    /// ROUND: half away from zero on the decimal value, Excel's 14-digit conversion of the number, so digits past it are
    /// lost first; a fractional count of digits is truncated (docs/Calculation.md).
    /// </summary>
    private static Operand Round(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (number, placesArgument) = arguments;
        if (!TryNumber(e, number, out double x, out var error) || !TryNumber(e, placesArgument, out double places, out error))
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

        // The number as its 14 significant digits: most numbers are decimals that short already.
        decimal digits;
        if (ExcelValueFormatter.TryShortDecimal(Math.Abs(x), out long whole, out int decimals))
        {
            digits = new decimal((int)whole, (int)(whole >> 32), 0, x < 0, (byte)decimals);
        }
        else
        {
            Span<char> text = stackalloc char[32];
            x.TryFormat(text, out int length, "E13", CultureInfo.InvariantCulture);
            digits = decimal.Parse(text[..length], NumberStyles.Float, CultureInfo.InvariantCulture);
        }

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
    private static Operand Mod(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (number, divisor) = arguments;
        if (!TryNumber(e, number, out double x, out var error) || !TryNumber(e, divisor, out double y, out error))
        {
            return error;
        }

        double quotient = e.Arithmetic.Divide(x, y);
        if (e.Arithmetic.TakeError() is { } failed)
        {
            return Operand.Of(failed);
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

    private static Operand Text1(FormulaEvaluator e, in Operand textArgument, Func<string, Operand> function)
        => TryText(e, textArgument, out string text, out var error) ? function(text) : error;

    // REPT: at most 255 characters (docs/Calculation.md).
    private static Operand Rept(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, timesArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryNumber(e, timesArgument, out double times, out error))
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
    private static Operand Mid(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, startArgument, countArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryNumber(e, startArgument, out double start, out error) || !TryNumber(e, countArgument, out double count, out error))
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

    private static Operand Value(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var textArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        var value = e.ToValue(textArgument);
        return value.Kind switch
        {
            ExcelValueKind.Number => Operand.Of(value),
            ExcelValueKind.Error => Operand.Of(value),
            ExcelValueKind.Text when ExcelNumberText.TryParse(value.Text, e.Version, e.LocalNow.Year, out double number, out _) => Operand.Of(number),
            ExcelValueKind.Empty => Operand.Of(0.0),
            _ => Operand.Of(ExcelError.Value),
        };
    }

    // SEARCH: where one text first appears in another from a position, without regard to case (docs/Calculation.md).
    private static Operand Search(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (findArgument, withinArgument, startArgument) = arguments;
        if (!TryText(e, findArgument, out string find, out var error) || !TryText(e, withinArgument, out string within, out error))
        {
            return error;
        }

        double start = 1;
        if (startArgument.IsGiven() && !TryNumber(e, startArgument, out start, out error))
        {
            return error;
        }

        // The start must be a character of the text, so SEARCH("","abc",4) and SEARCH("","") are #VALUE! (`Search Empty`).
        int s = (int)Math.Truncate(start);
        if (s < 1 || s > within.Length)
        {
            return Operand.Of(ExcelError.Value);
        }

        // ? and * are wildcards, as in a criterion: SEARCH("*","abc") is 1 and SEARCH("?c","abc") 2 (`Search Empty`).
        if (find.AsSpan().IndexOfAny('?', '*') >= 0)
        {
            for (int i = s - 1; i < within.Length; i++)
            {
                if (WildcardMatch(within[i..], find, prefix: true))
                {
                    return Operand.Of(i + 1);
                }
            }

            return Operand.Of(ExcelError.Value);
        }

        int found = ExcelText.IndexOf(within, find, s - 1);
        return found < 0 ? Operand.Of(ExcelError.Value) : Operand.Of(found + 1);
    }

    /// <summary>
    /// TEXT (<c>43.00</c> in 1.00): the number in the format given as text, compiled without General or a fill, which
    /// make it #VALUE!, as are a date Excel cannot show and a result past 255 characters (docs/Calculation.md).
    /// </summary>
    private static Operand TextFunction(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        // The format must be text: Excel 1.00 takes no number for it (TEXT(1,5) is #VALUE!; 1.01 and later "5") and no
        // release a logical value. Up to Excel 1.04 TEXT formats only numbers, TRUE as 1 and text that reads as one;
        // Excel 1.5 formats text that reads as a number and gives other text and logical values back as text,
        // TEXT("abc","0") "abc" and TEXT(TRUE,"0") "TRUE" (`Calc Types`).
        var (valueArgument, formatArgument) = arguments;
        var value = e.ToValue(valueArgument);
        bool excel15 = e.Version >= ExcelVersion.Excel150;
        if (e.ToValue(formatArgument).Kind is var formatKind && (formatKind == ExcelValueKind.Boolean || formatKind == ExcelValueKind.Number && e.Version < ExcelVersion.Excel101))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryText(e, formatArgument, out string formatText, out var error))
        {
            return error;
        }

        if (excel15 && value.Kind == ExcelValueKind.Boolean)
        {
            return Operand.Of(value.Boolean ? "TRUE" : "FALSE");
        }

        if (!e.TryNumber(value, out double number, out var code))
        {
            return excel15 && value.Kind == ExcelValueKind.Text ? Operand.Of(value) : Operand.Of(code);
        }

        return e.Calculator.TextFormat(formatText, e.Version) is { } format && format.TryFormatForText(number, out string formatted)
            ? Operand.Of(formatted)
            : Operand.Of(ExcelError.Value);
    }

    // FIXED and DOLLAR: the number rounded to so many decimals and shown with commas, DOLLAR's with a dollar sign and a
    // negative in parentheses (docs/Calculation.md).
    private static Operand Format(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool dollar)
    {
        var (numberArgument, decimalsArgument) = arguments;
        if (!TryNumber(e, numberArgument, out double number, out var error))
        {
            return error;
        }

        double decimals = 2;
        if (decimalsArgument.IsGiven() && !TryNumber(e, decimalsArgument, out decimals, out error))
        {
            return error;
        }

        int places = Math.Clamp((int)Math.Truncate(decimals), -127, 127);
        string body = places > 0 ? "#,##0." + new string('0', places) : "#,##0";
        // Excel's function table gives FIXED and DOLLAR the built-in formats 4 and 6 (spec §7) with as many decimals as
        // asked; the French Excel 1.01's format 6 puts the symbol after a space and a minus sign before a negative, so
        // its DOLLAR(-100) is "-100.00 $" (`Calc Random 1.01 S7`).
        string text = !dollar ? body : e.Version == ExcelVersion.Excel101 ? $"{body} $;-{body} $" : $"${body};(${body})";
        var format = ExcelNumberFormat.Parse(text, ExcelVersion.Excel100);
        return Operand.Of(format.Format(RoundDecimal(number, places)));
    }

    // ---- References ---------------------------------------------------------------------------------------------

    private static Operand RowOrColumn(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool row)
    {
        var (reference, _) = arguments;
        if (!reference.IsGiven())
        {
            return Operand.Of((row ? e.Cell.Row : e.Cell.Column) + 1);
        }

        if (reference.Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        // An array of the rows (or columns) of a longer reference; one value takes its first (docs/Calculation.md).
        var area = reference.GetArea(0);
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

    // ROWS and COLUMNS: of a reference to several areas #REF! (`Typed Formats`: ROWS((F1:F2,G3))).
    private static Operand Dimension(in Operand operand, bool rows) => operand.Kind switch
    {
        OperandKind.Reference when operand.AreaCount > 1 => Operand.Of(ExcelError.Reference),
        OperandKind.Reference => Operand.Of(rows ? operand.GetArea(0).Rows : operand.GetArea(0).Columns),
        OperandKind.Array => Operand.Of(operand.Array!.GetLength(rows ? 0 : 1)),
        _ when operand.IsError => operand,

        // A single value has no rows or columns: ROWS(1+1) is #VALUE! (`Lookup Values`).
        _ => Operand.Of(ExcelError.Value),
    };

    private static Operand Type(FormulaEvaluator e, in Operand operand)
    {
        var value = e.ToValue(operand);
        var type = operand.Kind == OperandKind.Array ? ExcelValueTypes.Array : value.Kind switch
        {
            ExcelValueKind.Text => ExcelValueTypes.Text,
            ExcelValueKind.Boolean => ExcelValueTypes.Logical,
            ExcelValueKind.Error => ExcelValueTypes.Error,
            _ => ExcelValueTypes.Number,
        };
        return Operand.Of((int)type);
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

        // FindSorted over the cells of a single area, from what the area's document keeps.
        public bool TryFindSorted(bool down, int count, ExcelValue value, out int found)
        {
            found = -1;
            if (operand.Kind != OperandKind.Reference || operand.AreaCount != 1)
            {
                return false;
            }

            var area = operand.GetArea(0);
            return e.CalculatorOf(area).TryFindSorted(area.FirstRow, area.FirstColumn, count, down, value, out found);
        }

        public Operand Cell(int row, int column) => IsReference
            ? Operand.Of(CellArea.Of(operand.GetArea(0).FirstRow + row, operand.GetArea(0).FirstColumn + column) with { Source = operand.GetArea(0).Source })
            : Operand.Of(this[row, column]);
    }

    // INDEX: the cell or element at a row and column, counting from 1; outside its array #REF! (docs/Calculation.md).
    private static Operand Index(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (array, rowArgument, columnArgument) = arguments;
        if (array.IsError)
        {
            // An error in place of the array is the result (INDEX(MINVERSE(singular),2,3) is #NUM!, Excel 1.5).
            return array;
        }

        // A single value where the array goes is #VALUE!: the argument takes only a reference or an array (`Formula
        // Gaps`: INDEX(GET.WINDOW(13),2) of a frozen window's single value, Excel 1.5).
        if (array.Kind != OperandKind.Reference && !array.IsArrayLike)
        {
            return Operand.Of(ExcelError.Value);
        }

        var grid = new Grid(e, array);
        double row = 0, column = 0;
        if (rowArgument.IsGiven() && !TryNumber(e, rowArgument, out row, out var error))
        {
            return error;
        }

        if (columnArgument.IsGiven() && !TryNumber(e, columnArgument, out column, out error))
        {
            return error;
        }

        int r = (int)Math.Truncate(row), c = (int)Math.Truncate(column);
        if (grid.Rows == 1 && arguments.Length == 2)
        {
            (r, c) = (1, r);
        }

        if (r < 0 || c < 0 || r > grid.Rows || c > grid.Columns)
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (r > 0 && c > 0)
        {
            return grid.Cell(r - 1, c - 1);
        }

        // A row or column of 0 is every row or column: INDEX(D1:E4,0,2) is E1:E4 and INDEX({1,2;3,4},0,2) {2;4}, in every
        // release (`Index Zero`).
        int firstRow = r == 0 ? 0 : r - 1, rows = r == 0 ? grid.Rows : 1;
        int firstColumn = c == 0 ? 0 : c - 1, columns = c == 0 ? grid.Columns : 1;
        if (array.Kind == OperandKind.Reference)
        {
            var area = array.GetArea(0);
            return Operand.Of(new CellArea(area.FirstRow + firstRow, area.FirstRow + firstRow + rows - 1,
                area.FirstColumn + firstColumn, area.FirstColumn + firstColumn + columns - 1) { Source = area.Source });
        }

        var part = new ExcelValue[rows, columns];
        for (int i = 0; i < rows; i++)
        {
            for (int j = 0; j < columns; j++)
            {
                part[i, j] = grid[firstRow + i, firstColumn + j];
            }
        }

        return Operand.Of(part);
    }

    // The position of the last value not greater than the one looked up in a sorted vector, as LOOKUP, VLOOKUP and
    // HLOOKUP and MATCH's type 1 find it; -1 if every value is greater. Only values of the looked-up value's type take
    // part: empty cells and the other types are passed over, so LOOKUP("c",{"a",1,"b"}) is "b" and LOOKUP(TRUE,{1,2,3})
    // #N/A (`Calc Types`).
    private static int FindSorted(Grid grid, bool down, ExcelValue value)
    {
        int count = down ? grid.Rows : grid.Columns;
        if (grid.TryFindSorted(down, count, value, out int sorted))
        {
            return sorted;
        }

        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.Kind != value.Kind)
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

    // The value looked up: an empty cell is 0 (`COMMISSION TEMPLATE` looks up an empty code and finds 0's rate).
    private static ExcelValue LookupValue(FormulaEvaluator e, in Operand operand)
        => e.ToValue(operand) is { IsEmpty: false } value ? value : 0;

    private static bool IsTwoDimensional(Grid grid) => grid.Rows > 1 && grid.Columns > 1;

    // LOOKUP (docs/Calculation.md, "Lookups"): with two arguments, the first row of an array wider than tall (else its
    // first column) searched and the same place in the last row (or column) given back; with three, the place found in
    // the lookup vector taken in the result vector.
    private static Operand Lookup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (lookupValue, lookupVector, resultVector) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        var vector = new Grid(e, lookupVector);
        if (arguments.Length == 2)
        {
            bool down = vector.Rows >= vector.Columns;
            int i = FindSorted(vector, down, value);
            return i < 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(down ? vector[i, vector.Columns - 1] : vector[vector.Rows - 1, i]);
        }

        // The lookup vector is searched down its first column when it is at least as tall as it is wide, a single value
        // or element included, and otherwise along its first row (`Lookup Values`).
        bool vertical = vector.Rows >= vector.Columns;
        int found = FindSorted(vector, vertical, value);
        var result = new Grid(e, resultVector);
        if (found < 0 || IsTwoDimensional(result))
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        if (result.IsReference)
        {
            // The cell so far along the result's own row, or its column, even past its end: LOOKUP(3,E1:E3,D1:D2) is
            // D3 and LOOKUP(2,{1,2,3},D1) E1.
            int row = result.Rows == 1 ? 0 : found, column = result.Rows == 1 ? found : 0;
            var area = resultVector.GetArea(0);
            return area.FirstRow + row < ExcelCellGrid.MaxRows && area.FirstColumn + column < ExcelCellGrid.MaxColumns
                ? Operand.Of(result[row, column])
                : Operand.Of(ExcelError.Reference);
        }

        // An array is read along the lookup vector's direction. Across an array of one column, the first place gives its
        // second element (LOOKUP(1,{1,2},{5;6;7}) is 6) and every later place reads past its end (`Lookup Values`). After a lookup vector that is a reference, down
        // an array of one row (LOOKUP(1,{1},{5}), LOOKUP(2,{1;2;3},{10,20,30})) or past its end, Excel reads what is left
        // over in memory, and this gives #VALUE! there.
        if (vector.IsReference || (vertical && result.Rows == 1))
        {
            return Operand.Of(ExcelError.Value);
        }

        int r = vertical ? found : result.Rows > 1 ? found * result.Rows + 1 : 0, c = vertical || result.Rows > 1 ? 0 : found;
        return r < result.Rows && c < result.Columns ? Operand.Of(result[r, c]) : Operand.Of(ExcelError.Value);
    }

    // VLOOKUP and HLOOKUP: the search comes first, so a value not found is #N/A whatever the index; then an index
    // below 1 is #VALUE! and one past the table #REF!, a reference's included (`Calc Types`).
    private static Operand TableLookup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool vertical)
    {
        var (lookupValue, tableArgument, indexArgument) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        if (!TryNumber(e, indexArgument, out double index, out var error))
        {
            return error;
        }

        var table = new Grid(e, tableArgument);
        int found = FindSorted(table, vertical, value);
        if (found < 0)
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        int n = (int)Math.Truncate(index);
        if (n < 1 || n > (vertical ? table.Columns : table.Rows))
        {
            return Operand.Of(n < 1 ? ExcelError.Value : ExcelError.Reference);
        }

        return Operand.Of(vertical ? table[found, n - 1] : table[n - 1, found]);
    }

    // MATCH: type above 0 the last value not greater, 0 the first equal (ignoring case), below 0 the last not smaller,
    // among the values of the looked-up value's type; a table of more than one row and column is #N/A. Excel 1.00's type
    // 0 gives one more than the place of the last value of that type before the one found, not that one's own place, so
    // MATCH("x",{1,2,"x"},0) is 1; Excel 1.01 and later give 3 (`Calc Types`).
    private const ExcelVersion ExactMatchPlaceFixed = ExcelVersion.Excel101;

    private static Operand Match(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (lookupValue, lookupArray, matchType) = arguments;
        var value = LookupValue(e, lookupValue);
        if (value.Kind == ExcelValueKind.Error)
        {
            return Operand.Of(value);
        }

        double type = 1;
        if (matchType.IsGiven() && !TryNumber(e, matchType, out type, out var error))
        {
            return error;
        }

        var grid = new Grid(e, lookupArray);
        if (IsTwoDimensional(grid))
        {
            return Operand.Of(ExcelError.NotAvailable);
        }

        bool down = grid.Columns == 1;
        int count = down ? grid.Rows : grid.Columns;
        int found = -1;
        for (int i = 0; i < count; i++)
        {
            var candidate = down ? grid[i, 0] : grid[0, i];
            if (candidate.Kind != value.Kind)
            {
                continue;
            }

            if (type == 0)
            {
                // Text goes through the criteria's matcher, whole, so ? and * are wildcards (`Match Wildcards`). Empty
                // text matches empty text, and any other text as Excel usually leaves memory (docs/ExcelBugs.md).
                bool equal = value.Kind == ExcelValueKind.Text
                    ? value.Text!.Length == 0 || WildcardMatch(candidate.Text!, value.Text!, prefix: false)
                    : FormulaEvaluator.CompareValues(candidate, value) == 0;
                if (equal)
                {
                    found = e.Version >= ExactMatchPlaceFixed ? i : found + 1;
                    return Operand.Of(found + 1);
                }

                found = i;
                continue;
            }

            int order = FormulaEvaluator.CompareValues(candidate, value);
            if (type > 0 ? order <= 0 : order >= 0)
            {
                found = i;
            }
            else
            {
                break;
            }
        }

        return found < 0 || type == 0 ? Operand.Of(ExcelError.NotAvailable) : Operand.Of(found + 1);
    }

    // ---- Dates --------------------------------------------------------------------------------------------------

    private static Operand Date(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (yearArgument, monthArgument, dayArgument) = arguments;
        if (!TryNumber(e, yearArgument, out double y, out var error) || !TryNumber(e, monthArgument, out double m, out error) || !TryNumber(e, dayArgument, out double d, out error))
        {
            return error;
        }

        return ExcelDates.TryDate(y, m, d, e.Version, out double serial) ? Operand.Of(serial) : Operand.Of(ExcelError.Number);
    }

    // TIME: a negative part is #NUM!; the parts carry and the hours wrap at 24 (docs/Calculation.md).
    private static Operand Time(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (hourArgument, minuteArgument, secondArgument) = arguments;
        if (!TryNumber(e, hourArgument, out double h, out var error) || !TryNumber(e, minuteArgument, out double m, out error) || !TryNumber(e, secondArgument, out double s, out error))
        {
            return error;
        }

        return ExcelDates.TryTime(h, m, s, out double serial) ? Operand.Of(serial) : Operand.Of(ExcelError.Number);
    }

    // DAY, MONTH, YEAR, WEEKDAY, HOUR, MINUTE and SECOND: the serial to the nearest second, split as the Macintosh
    // splits seconds since 1904 (09.1b, 2f.10); Sunday is weekday 1.
    private static Operand DatePart(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, FunctionNumber number)
    {
        if (arguments is not [var serialArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, serialArgument, out double serial, out var error))
        {
            return error;
        }

        if (!ExcelDates.TryParts(serial, e.Version, out var parts))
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
    private static Operand Npv(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var rateArgument, ..])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, rateArgument, out double rate, out var error))
        {
            return error;
        }

        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[1..], numbers, out var code))
        {
            return Operand.Of(code);
        }

        // No numbers at all is 0, or #DIV/0! at a rate of -1 (`Calc Types`).
        return Settle(e, NetPresentValue(ref e.Arithmetic, rate, numbers));
    }

    private static double NetPresentValue(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
        => arithmetic.Divide(DiscountedSum(ref arithmetic, rate, numbers), arithmetic.Add(1, rate));

    // v₁ + v₂/g + v₃/g² + … with g = 1 + rate, the factor multiplied up by g for each value after the first (the
    // callbacks 20 and 12 of 12.02).
    private static double DiscountedSum(ref ExcelArithmetic arithmetic, double rate, List<double> numbers)
    {
        double g = arithmetic.Add(1, rate), factor = 1, total = numbers.Count == 0 ? 0 : numbers[0];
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
    private static Operand Annuity(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, FunctionNumber number)
    {
        Span<double> x = stackalloc double[5];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        return Settle(e, AnnuityValue(ref e.Arithmetic, number, x, hasFourth: arguments.Length >= 4, start: arguments.Length >= 5 && x[4] != 0));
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
        => e.Arithmetic.TakeError() is { } error ? Operand.Of(error) : Operand.Of(value);

    /// <summary>
    /// RATE (<c>4a.02</c>, <c>4a.04</c>): the rate at which FV(rate, nper, pmt, pv, type) comes to fv, found as IRR
    /// finds its rate. The guess defaults to 0.1.
    /// </summary>
    private static Operand Rate(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        // x is FV's arguments: the rate being tried, then nper, pmt, pv and type.
        Span<double> x = stackalloc double[5];
        x.Clear();
        var (periods, payment, presentValue, futureValue, type, guessArgument) = arguments;
        if (!TryNumberOr(e, periods, 0, out x[1], out var error) || !TryNumberOr(e, payment, 0, out x[2], out error)
            || !TryNumberOr(e, presentValue, 0, out x[3], out error) || !TryNumberOr(e, futureValue, 0, out double fv, out error)
            || !TryNumberOr(e, type, 0, out x[4], out error)
            || !TryNumberOr(e, guessArgument, arguments.Length > 5 ? 0 : 0.1, out double guess, out error))   // an empty guess is 0
        {
            return error;
        }

        bool start = type.IsGiven() && x[4] != 0;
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
    private static Operand Irr(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (values, guessArgument) = arguments;
        // A guess left out of IRR(values,) is 0, as in the annuity functions.
        double guess = arguments.Length > 1 ? 0 : 0.1;
        if (guessArgument.IsGiven() && !TryNumber(e, guessArgument, out guess, out var error))
        {
            return error;
        }

        // The values are read when the NPV is first worked out, after the guess is checked.
        if (NotAboveMinusOne(ref e.Arithmetic, guess))
        {
            return Operand.Of(ExcelError.Value);
        }

        // An error among the values, or none at all, is #VALUE! (4a.03), whatever the error.
        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[..1], numbers, out _) || numbers.Count == 0)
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
    private static Operand Mirr(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (values, financeRate, reinvestRate) = arguments;
        using var numbersLease = ScratchList<double>.Rent(out var numbers);
        if (!TryNumbers(e, arguments[..1], numbers, out var code))
        {
            return Operand.Of(code);
        }

        if (!TryNumber(e, financeRate, out double finance, out var error) || !TryNumber(e, reinvestRate, out double reinvest, out error))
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
