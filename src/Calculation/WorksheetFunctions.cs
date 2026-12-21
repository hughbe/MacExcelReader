using System.Globalization;
using MacExcelReader.Internal;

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
            FunctionNumber.Int when arguments is [_] => Number1(e, arguments[0], Floor),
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
            FunctionNumber.Relref when arguments is [_, _] => RelRef(e, arguments[0], arguments[1]),
            FunctionNumber.Deref when arguments is [_] => Deref(e, arguments[0]),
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

    // The values an argument stands for, cell by cell: a reference's cells, as far as the sheet has any, an array's elements, or the value itself.
    private static void Values(FormulaEvaluator e, in Operand operand, List<(ExcelValue Value, bool Direct)> values)
    {
        switch (operand.Kind)
        {
            case OperandKind.Reference:
                for (int i = 0; i < operand.AreaCount; i++)
                {
                    var area = operand.GetArea(i);
                    area = e.CalculatorOf(area).ClipToCells(area);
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

    // SUM starts from its first number and adds each after it in front of the total, so of zeros it keeps the first's:
    // SUM(-0) is -0 and SUM(0,-0) +0 (`Fuzz Questions 3`).
    private static Operand Sum(FormulaEvaluator e, List<double> numbers)
    {
        double total = numbers.Count == 0 ? 0 : numbers[0];
        for (int i = 1; i < numbers.Count; i++)
        {
            total = e.Arithmetic.Add(numbers[i], total);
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

                if (!FormulaEvaluator.TryBoolean(value, e.Language, out bool b, out var error))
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
        => FormulaEvaluator.TryBoolean(e.ToValue(logical), e.Language, out bool b, out var error) ? Operand.Of(!b) : Operand.Of(error);

    // ---- IF and CHOOSE ------------------------------------------------------------------------------------------

    private static Operand If(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (conditionArgument, whenTrue, whenFalse) = arguments;
        if (conditionArgument.IsArrayLike)
        {
            return IfEach(e, arguments);
        }

        if (!FormulaEvaluator.TryBoolean(e.ToValue(conditionArgument), e.Language, out bool condition, out var error))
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
                if (!FormulaEvaluator.TryBoolean(e.Element(conditionArgument, r, c), e.Language, out bool condition, out var error))
                {
                    result[r, c] = ExcelValue.FromErrorCode((byte)error);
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

        if (indexArgument.IsArrayLike)
        {
            return ChooseEach(e, arguments);
        }

        if (!TryNumber(e, indexArgument, out double index, out var error))
        {
            return error;
        }

        int i = (int)Math.Truncate(index);
        return i >= 1 && i < arguments.Length ? arguments[i] : Operand.Of(ExcelError.Value);
    }

    // CHOOSE with an array of indexes, as IF with an array of conditions: each element picks from the matching element
    // of its choice, one out of range #VALUE!, so SUM(CHOOSE({2,1},D1,D5)) is D5+D1 and CHOOSE({1},5,6) the array {5}
    // (`Index Row Choose`, Excel 1.00 and 1.5).
    private static Operand ChooseEach(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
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
                if (!e.TryNumber(e.Element(arguments[0], r, c), out double index, out var error))
                {
                    result[r, c] = ExcelValue.FromErrorCode((byte)error);
                    continue;
                }

                int i = (int)Math.Truncate(index);
                result[r, c] = i >= 1 && i < arguments.Length ? e.Element(arguments[i], r, c) : ExcelValue.FromError(ExcelError.Value);
            }
        }

        return Operand.Of(result);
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

        // ROUND never gives a negative zero: ROUND(-0.4,0) is +0 (`Fuzz Questions`).
        double rounded = RoundPlaces(x, places);
        return Operand.Of(rounded == 0 ? 0 : rounded);
    }

    // INT: the whole number at or below, where the negative zero of a -0 constant counts as below 0, so INT(-0) is -1
    // (`Fuzz Questions 2`).
    private static double Floor(double x) => x == 0 && double.IsNegative(x) ? -1 : Math.Floor(x);

    // ROUND's count of places as 2f.04 takes it: cut toward zero to a word, where 32768 or more overflows and stands for
    // 100 places, and -32768 or less leaves nothing; the digits kept, the places plus the number's decimal exponent, are a
    // word too, and when that wraps negative the result is 0, so ROUND(2.567,32767) is 0 and ROUND(2.567,32768) 2.567
    // (`Calc Sweep`).
    private static double RoundPlaces(double x, double places)
    {
        if (places >= -short.MinValue)
        {
            return RoundDecimal(x, OverflowedPlaces);
        }

        if (places <= short.MinValue)
        {
            return 0;
        }

        int count = (int)Math.Truncate(places);
        if (count > 0 && x != 0 && (short)(count + DecimalExponent(x)) < 0)
        {
            return 0;
        }

        return RoundDecimal(x, count);
    }

    private const int OverflowedPlaces = 100;

    // The number of digits before the decimal point of x's 14-digit decimal form, less than 1 for a number below 1.
    private static int DecimalExponent(double x)
    {
        DecimalDigits(x, out int exponent);
        return exponent + SignificantDigits;
    }

    // The 14 significant digits Excel's decimal conversion makes of a number, as a whole number to multiply by a power of
    // ten. It reads the exponent field 0x7FF as a number, so an infinity a file holds is 2^1024 and a NaN more
    // (docs/Calculation.md).
    private static long DecimalDigits(double x, out int exponent)
    {
        Span<char> text = stackalloc char[ExactDigits + 16];
        if (double.IsFinite(x))
        {
            Math.Abs(x).TryFormat(text, out int length, "E13", CultureInfo.InvariantCulture);
            exponent = int.Parse(text[(text[..length].IndexOf('E') + 1)..length], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture) - (SignificantDigits - 1);
            return (text[0] - '0') * LeadingDigit + long.Parse(text[2..(SignificantDigits + 1)], CultureInfo.InvariantCulture);
        }

        // Half the number, which a double holds, to more digits than are kept, then doubled.
        double half = BitConverter.Int64BitsToDouble((BitConverter.DoubleToInt64Bits(x) & long.MaxValue) - ExponentUnit);
        half.TryFormat(text, out int written, "E24", CultureInfo.InvariantCulture);
        decimal digits = 2 * decimal.Parse(text[..text[..written].IndexOf('E')], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture);
        int power = int.Parse(text[(text[..written].IndexOf('E') + 1)..written], NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
        if (digits >= 10)
        {
            digits /= 10;
            power++;
        }

        exponent = power - (SignificantDigits - 1);
        return (long)decimal.Round(digits * LeadingDigit, MidpointRounding.AwayFromZero);
    }

    // The double nearest digits × 10^exponent, one of 2^1024 or more with the exponent field 0x7FF Excel gives it.
    private static double FromDecimalDigits(long digits, int exponent, bool negative)
    {
        double value = Parse(digits, exponent);
        if (!double.IsFinite(value))
        {
            value = BitConverter.Int64BitsToDouble(BitConverter.DoubleToInt64Bits(Parse(digits * 5, exponent - 1)) + ExponentUnit);
        }

        return negative ? -value : value;

        static double Parse(long digits, int exponent)
            => double.Parse(string.Create(CultureInfo.InvariantCulture, $"{digits}E{exponent}"), NumberStyles.Float, CultureInfo.InvariantCulture);
    }

    private const int ExactDigits = 24;
    private const long LeadingDigit = 10_000_000_000_000, ExponentUnit = 1L << 52;

    internal static double RoundDecimal(double x, int places)
    {
        if (x == 0)
        {
            return x;
        }

        if (!(Math.Abs(x) < LargestDecimalRounding))
        {
            return RoundLarge(x, places);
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

    // Numbers from here up are beyond what a decimal's 96 bits hold once rounded.
    private const double LargestDecimalRounding = 1E+27;

    // A number too large for a decimal, rounded on its 14 significant digits m·10^e: digits below 10^-places are
    // dropped half away from zero, and nothing is dropped when the last of the 14 is above that.
    private static double RoundLarge(double x, int places)
    {
        long mantissa = DecimalDigits(x, out int exponent);
        int dropped = -places - exponent;
        if (dropped <= 0)
        {
            return FromDecimalDigits(mantissa, exponent, double.IsNegative(x));
        }

        if (dropped > SignificantDigits)
        {
            return 0;
        }

        long unit = 1;
        for (int i = 0; i < dropped; i++)
        {
            unit *= 10;
        }

        return FromDecimalDigits((mantissa + unit / 2) / unit, -places, double.IsNegative(x));
    }

    private const int SignificantDigits = 14;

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
        ref var arithmetic = ref e.Arithmetic;
        return Result(e, arithmetic.Subtract(arithmetic.Subtract(x, f * yh), f * yl));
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
}
