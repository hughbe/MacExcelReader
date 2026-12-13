using System.Text;
using MacExcelReader.Internal;

namespace MacExcelReader;

// The worksheet functions Excel 1.5 adds (docs/Calculation.md, checked against the `Functions 1.5` samples): text,
// information, depreciation and loans, matrices, and the population statistics with their database forms.
internal static partial class WorksheetFunctions
{
    // ---- Text ---------------------------------------------------------------------------------------------------

    // An argument Excel 1.5's function table types as text that the function reads as a number, as REPLACE's start
    // and SEARCH's do: the text, then its number, so TRUE and an empty cell are #VALUE! (`Calc Sweep`).
    private static bool TryNumberAsText(FormulaEvaluator e, in Operand operand, out double number, out Operand error)
    {
        number = 0;
        return TryText(e, operand, out string text, out error) && TryNumber(e, Operand.Of(text), out number, out error);
    }

    /// <summary>LEFT(text, n) and RIGHT(text, n): n characters (1 if left out, truncated), all of them past the end.</summary>
    private static Operand LeftOrRight(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool left)
    {
        var (textArgument, countArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error))
        {
            return error;
        }

        double count = 1;
        if (countArgument.IsGiven() && !TryNumber(e, countArgument, out count, out error))
        {
            return error;
        }

        if (count < 0)
        {
            // Any negative count, -0.5 among them, is #VALUE! (`Calc Sweep`).
            return Operand.Of(ExcelError.Value);
        }

        int n = (int)Math.Min(Math.Truncate(count), text.Length);
        return Operand.Of(left ? text[..n] : text[^n..]);
    }

    /// <summary>
    /// FIND(find, within, start): where the text first is, from start (1 if left out), matching case and accents
    /// exactly; empty text is found at start. A start below 1 or past the end, or text not found, is #VALUE!.
    /// </summary>
    private static Operand Find(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (findArgument, withinArgument, startArgument) = arguments;
        if (!TryText(e, findArgument, out string find, out var error) || !TryText(e, withinArgument, out string within, out error))
        {
            return error;
        }

        double start = 1;
        if (startArgument.IsGiven() && !TryNumberAsText(e, startArgument, out start, out error))
        {
            return error;
        }

        start = Math.Truncate(start);
        if (start < 1 || start > within.Length + 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        int found = within.IndexOf(find, (int)start - 1, StringComparison.Ordinal);
        return found < 0 ? Operand.Of(ExcelError.Value) : Operand.Of(found + 1.0);
    }

    /// <summary>
    /// REPLACE(old, start, n, new): n characters from start replaced by the new text; a start past the end appends it.
    /// A start below 1 or a negative count is #VALUE!.
    /// </summary>
    private static Operand Replace(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        // An error in any argument is the result, the first from the left, before a start or count that is not a number:
        // REPLACE("abcdef",FALSE,1,#NUM!) is #NUM! (`Fuzz Questions`).
        foreach (var argument in arguments)
        {
            if (e.ToValue(argument) is { Kind: ExcelValueKind.Error } failed)
            {
                return Operand.Of(failed);
            }
        }

        var (oldText, startArgument, countArgument, newText) = arguments;
        if (!TryText(e, oldText, out string old, out var error) || !TryNumberAsText(e, startArgument, out double start, out error)
            || !TryNumberAsText(e, countArgument, out double count, out error) || !TryText(e, newText, out string replacement, out error))
        {
            return error;
        }

        // Positions and counts are characters of a text, so past 255 they are #VALUE!, as is any negative count, -0.5
        // among them (`Calc Sweep`).
        start = Math.Truncate(start);
        if (start < 1 || start > MaxText || count < 0 || count >= MaxText + 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        int from = (int)Math.Min(start - 1, old.Length);
        int to = (int)Math.Min(from + count, old.Length);
        return TextResult(string.Concat(old.AsSpan(0, from), replacement, old.AsSpan(to)));
    }

    /// <summary>
    /// SUBSTITUTE(text, old, new, instance): each occurrence of the old text, left to right without overlapping, or
    /// only the instance'th (truncated), replaced, matching case exactly. Empty old text changes nothing; an instance
    /// below 1 is #VALUE!.
    /// </summary>
    private static Operand Substitute(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, oldText, newText, instanceArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryText(e, oldText, out string old, out error)
            || !TryText(e, newText, out string replacement, out error))
        {
            return error;
        }

        double instance = 0;
        if (instanceArgument.IsGiven())
        {
            if (!TryNumberAsText(e, instanceArgument, out instance, out error))
            {
                return error;
            }

            // 32766 passes and 32767 is #VALUE!, whatever the texts (`Substitute Instance`).
            instance = Math.Truncate(instance);
            if (instance < 1 || instance >= short.MaxValue)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        if (old.Length == 0)
        {
            return Operand.Of(text);
        }

        var result = new StringBuilder(text.Length);
        int at = 0, seen = 0;
        while (true)
        {
            int found = text.IndexOf(old, at, StringComparison.Ordinal);
            if (found < 0)
            {
                break;
            }

            seen++;
            result.Append(text, at, found - at);
            result.Append(instance == 0 || seen == instance ? replacement : old);
            at = found + old.Length;
        }

        result.Append(text, at, text.Length - at);
        return TextResult(result.ToString());
    }

    // Text is at most 255 characters: longer is cut short (`Functions 1.5 Edges`).
    private static Operand TextResult(string text) => Operand.Of(text.Length > 255 ? text[..255] : text);

    /// <summary>CODE(text): its first character's Mac Roman code; empty text is #VALUE!.</summary>
    private static Operand Code(string text)
    {
        if (text.Length == 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        Span<byte> code = stackalloc byte[1];
        MacRoman.GetBytes(text.AsSpan(0, 1), code);
        return Operand.Of((double)code[0]);
    }

    /// <summary>CHAR(n): the Mac Roman character n (truncated); outside 1 to 255 it is #VALUE!.</summary>
    private static Operand Char(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var codeArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, codeArgument, out double number, out var error))
        {
            return error;
        }

        number = Math.Truncate(number);
        if (number is < 1 or > 255)
        {
            return Operand.Of(ExcelError.Value);
        }

        ReadOnlySpan<byte> code = [(byte)number];
        return Operand.Of(MacRoman.GetString(code));
    }

    /// <summary>UPPER and LOWER: every letter's case changed, accented ones too (é and É).</summary>
    private static Operand Upper(string text) => ChangeCase(text, upper: true);

    private static Operand Lower(string text) => ChangeCase(text, upper: false);

    private static Operand ChangeCase(string text, bool upper)
        => Operand.Of(upper ? text.ToUpperInvariant() : text.ToLowerInvariant());

    /// <summary>PROPER: a letter after anything but a letter (digits too: 2Nd) in capitals, every other in small.</summary>
    private static Operand Proper(string text)
    {
        return Operand.Of(string.Create(text.Length, text, (span, t) =>
        {
            bool afterLetter = false;
            for (int i = 0; i < t.Length; i++)
            {
                char c = t[i];
                span[i] = afterLetter ? char.ToLowerInvariant(c) : char.ToUpperInvariant(c);
                afterLetter = char.IsLetter(c);
            }
        }));
    }

    /// <summary>TRIM: spaces before and after the text removed, and each run of them inside it made one; tabs stay.</summary>
    private static Operand Trim(string text)
    {
        var result = new StringBuilder(text.Length);
        bool space = false;
        foreach (char c in text.AsSpan().Trim(' '))
        {
            if (c == ' ')
            {
                if (!space)
                {
                    result.Append(c);
                }

                space = true;
            }
            else
            {
                result.Append(c);
                space = false;
            }
        }

        return Operand.Of(result.ToString());
    }

    /// <summary>CLEAN: the control characters, codes below 32, removed; DEL (127) stays.</summary>
    private static Operand Clean(string text)
    {
        var result = new StringBuilder(text.Length);
        foreach (char c in text)
        {
            if (c >= 32)
            {
                result.Append(c);
            }
        }

        return Operand.Of(result.ToString());
    }

    /// <summary>EXACT(text1, text2): whether the two texts are the same, case and accents included.</summary>
    private static Operand Exact(FormulaEvaluator e, in Operand first, in Operand second)
        => !TryText(e, first, out string left, out var error) || !TryText(e, second, out string right, out error)
            ? error
            : Operand.Of(string.Equals(left, right, StringComparison.Ordinal));

    /// <summary>T(value): text as it is, an error as it is, and anything else (numbers, TRUE, an empty cell) empty text.</summary>
    private static Operand T(FormulaEvaluator e, in Operand operand)
    {
        var value = FirstCellValue(e, operand);
        return value.Kind switch
        {
            ExcelValueKind.Text => Operand.Of(value),
            ExcelValueKind.Error => Operand.Of(value.Error),
            _ => Operand.Of(string.Empty),
        };
    }

    /// <summary>N(value): a number as it is, TRUE 1 and FALSE 0, an error as it is, and text or an empty cell 0.</summary>
    private static Operand N(FormulaEvaluator e, in Operand operand)
    {
        var value = FirstCellValue(e, operand);
        return value.Kind switch
        {
            ExcelValueKind.Number => Operand.Of(value),
            ExcelValueKind.Boolean => Operand.Of(value.Boolean ? 1.0 : 0.0),
            ExcelValueKind.Error => Operand.Of(value.Error),
            _ => Operand.Of(0.0),
        };
    }

    /// <summary>
    /// DATEVALUE(text) and TIMEVALUE(text): a date or time typed as FORMULA reads one (spec §15.4), its day or its
    /// fraction of a day; text that is neither is #VALUE!. A date with no year is in the clock's year.
    /// </summary>
    private static Operand DateOrTimeValue(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool date)
    {
        if (arguments is not [var textArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryText(e, textArgument, out string text, out var error))
        {
            return error;
        }

        if (!ExcelNumberText.TryParseDateValue(text, e.LocalNow.Year, e.Language.International, out double serial))
        {
            return Operand.Of(ExcelError.Value);
        }

        // The whole days and what is left, cut toward zero: DATEVALUE("-1:30") is -0 and TIMEVALUE("-1:30") -0.0625
        // (`Fuzz Questions 2`).
        double day = Math.Truncate(serial);
        return Operand.Of(date ? day : e.Arithmetic.Subtract(serial, day));
    }

    // ---- Numbers ------------------------------------------------------------------------------------------------

    /// <summary>LOG(x, base): LOG10 of x with no base, else LN(x)/LN(base); x not above 0 is #NUM!, a base of 0 or 1 #DIV/0!.</summary>
    private static Operand Log(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (xArgument, baseArgument) = arguments;
        if (!TryNumber(e, xArgument, out double x, out var error))
        {
            return error;
        }

        ref var arithmetic = ref e.Arithmetic;
        if (!baseArgument.IsGiven())
        {
            return Settle(e, ExcelMath.Log10(ref arithmetic, x));
        }

        if (!TryNumber(e, baseArgument, out double logBase, out error))
        {
            return error;
        }

        // A base of 0 or 1 divides by zero whatever x is (LOG(-1,1) is #DIV/0!); otherwise x or the base not above 0 is
        // #NUM! (LOG(0,10), LOG(10,-2); `Search Log`).
        if (logBase is 0 or 1)
        {
            return Operand.Of(ExcelError.DivideByZero);
        }

        double numerator = ExcelMath.Ln(ref arithmetic, x);
        if (arithmetic.Failed)
        {
            return Settle(e, numerator);
        }

        double denominator = ExcelMath.Ln(ref arithmetic, logBase);
        return arithmetic.Failed ? Settle(e, denominator) : Settle(e, arithmetic.Divide(numerator, denominator));
    }

    /// <summary>FACT(n): n × (n − 1) × … × 2 for n truncated, multiplied in that order; a negative n is #NUM!, and so is a product past the range.</summary>
    private static Operand Fact(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var numberArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, numberArgument, out double number, out var error))
        {
            return error;
        }

        // Any negative number, -0.5 among them, is #NUM! (`Calc Sweep`).
        if (number < 0)
        {
            return Operand.Of(ExcelError.Number);
        }

        ref var arithmetic = ref e.Arithmetic;
        double product = 1;
        for (double i = Math.Truncate(number); i >= 2 && !arithmetic.Failed; i--)
        {
            product = arithmetic.Multiply(product, i);
        }

        return Settle(e, product);
    }

    /// <summary>SLN(cost, salvage, life): (cost − salvage) / life.</summary>
    private static Operand Sln(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        Span<double> x = stackalloc double[3];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        ref var arithmetic = ref e.Arithmetic;
        return Settle(e, arithmetic.Divide(arithmetic.Subtract(x[0], x[1]), x[2]));
    }

    // SYD's and DDB's arguments (2f.18 in 1.5): a salvage of at least 0, a life above 0, and a period above 0 and no more
    // than the life; anything else is #NUM!.
    private static bool DepreciationArguments(ReadOnlySpan<double> x) => x[1] >= 0 && x[2] > 0 && x[3] > 0 && x[3] - x[2] <= 0;

    /// <summary>
    /// SYD(cost, salvage, life, period) (2f.19 in 1.5): (cost − salvage) × ((life + 1) − period) / ((life + 1) × life / 2).
    /// </summary>
    private static Operand Syd(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        Span<double> x = stackalloc double[4];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        if (!DepreciationArguments(x))
        {
            return Operand.Of(ExcelError.Number);
        }

        ref var arithmetic = ref e.Arithmetic;
        double lifePlusOne = arithmetic.Add(x[2], 1);
        double divisor = arithmetic.Divide(arithmetic.Multiply(lifePlusOne, x[2]), 2);
        double remaining = arithmetic.Subtract(lifePlusOne, x[3]);
        return Settle(e, arithmetic.Divide(arithmetic.Multiply(arithmetic.Subtract(x[0], x[1]), remaining), divisor));
    }

    /// <summary>
    /// DDB(cost, salvage, life, period) (2f.1a in 1.5): double-declining balance at a rate of 2 / life. The book value is
    /// cost × (1 − rate)^(period − 1) (cost while period − 1 is not above 0), and the period's depreciation the book
    /// value times the rate, or the book value less the salvage when that is no more, and 0 when it is negative.
    /// </summary>
    private static Operand Ddb(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        Span<double> x = stackalloc double[4];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        if (!DepreciationArguments(x))
        {
            return Operand.Of(ExcelError.Number);
        }

        ref var arithmetic = ref e.Arithmetic;
        double rate = arithmetic.Divide(2, x[2]);
        double factor = 1;
        double elapsed = arithmetic.Subtract(x[3], 1);
        if (elapsed > 0)
        {
            factor = arithmetic.Power(arithmetic.Subtract(1, rate), elapsed);
        }

        double book = arithmetic.Multiply(x[0], factor);
        double depreciation = arithmetic.Multiply(book, rate);
        double aboveSalvage = arithmetic.Subtract(book, x[1]);
        double result = arithmetic.Subtract(aboveSalvage, depreciation) <= 0 ? aboveSalvage : depreciation;
        return Settle(e, result < 0 ? 0 : result);
    }

    /// <summary>
    /// IPMT(rate, period, periods, pv, fv, type) (2f.1b in 1.5): FV, over period − 1 periods (period − 2 with payments at
    /// the start, and 0 in the first period then), of PMT's payment and pv, times the rate. A period below 1, or whose
    /// period − 1 is not below the periods, is #NUM!. PPMT (2f.1c) is the payment less IPMT.
    /// </summary>
    private static Operand InterestOrPrincipal(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, bool interest)
    {
        Span<double> x = stackalloc double[6];
        if (!TryNumbers(e, arguments, x, out var error))
        {
            return error;
        }

        ref var arithmetic = ref e.Arithmetic;
        double rate = x[0], periods = x[2], pv = x[3], fv = x[4];
        bool start = arguments.Length >= 6 && x[5] != 0;
        double elapsed = arithmetic.Subtract(x[1], 1);
        if (elapsed < 0 || arithmetic.Subtract(elapsed, periods) >= 0)
        {
            return Operand.Of(ExcelError.Number);
        }

        Span<double> pmtArguments = [rate, periods, pv, fv];
        double payment = AnnuityValue(ref arithmetic, FunctionNumber.Pmt, pmtArguments, hasFourth: arguments.Length >= 5, start);
        double paid = 0;
        if (start)
        {
            elapsed = arithmetic.Subtract(elapsed, 1);
        }

        if (elapsed >= 0)
        {
            Span<double> fvArguments = [rate, elapsed, payment, pv];
            paid = arithmetic.Multiply(AnnuityValue(ref arithmetic, FunctionNumber.Fv, fvArguments, hasFourth: true, start), rate);
        }

        // PPMT in the first period with payments at the start: Excel 1.5 takes the payment from where IPMT leaves it,
        // which this IPMT has not filled, so it gives an earlier formula's payment (Excel bugs); this is the payment.
        return Settle(e, interest ? paid : arithmetic.Subtract(payment, paid));
    }

    // The numbers a fixed list of arguments gives, left-out trailing ones 0.
    private static bool TryNumbers(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, Span<double> x, out Operand error)
    {
        error = default;
        x.Clear();
        for (int i = 0; i < arguments.Length && i < x.Length; i++)
        {
            if (arguments[i].IsGiven() && !TryNumber(e, arguments[i], out x[i], out error))
            {
                return false;
            }
        }

        return true;
    }

    // ---- Matrices -------------------------------------------------------------------------------------------------

    // A matrix argument (4b.00 in 1.5): an area's cells or an array's elements, every one a number; anything else, a
    // single number too (MDETERM(7)), is #VALUE!, and an error is itself.
    private static bool TryMatrix(FormulaEvaluator e, in Operand operand, out double[,] matrix, out Operand error)
    {
        matrix = new double[0, 0];
        error = Operand.Of(ExcelError.Value);
        switch (operand.Kind)
        {
            case OperandKind.Reference when !operand.IsArrayClass:
            {
                // A range compiled in value class is a single value, its cell in the formula's row or column, which is no
                // matrix (Functions 1.5 Math, compiled by an earlier library).
                var value = e.ToValue(operand);
                error = value.Kind == ExcelValueKind.Error ? Operand.Of(value.Error) : error;
                return false;
            }

            case OperandKind.Reference when operand.AreaCount == 1 && operand.GetArea(0) is { Rows: > 1 } or { Columns: > 1 }:
            {
                // A single cell is no matrix: MDETERM(D1) is #VALUE! where MDETERM({5}) is 5 (`Calc Sweep`).
                var area = operand.GetArea(0);
                matrix = new double[area.Rows, area.Columns];
                for (int r = 0; r < area.Rows; r++)
                {
                    for (int c = 0; c < area.Columns; c++)
                    {
                        var value = e.CellValue(area, area.FirstRow + r, area.FirstColumn + c);
                        if (value.Kind != ExcelValueKind.Number)
                        {
                            return false;
                        }

                        matrix[r, c] = value.Number;
                    }
                }

                return true;
            }

            case OperandKind.Array:
            {
                var array = operand.Array!;
                matrix = new double[array.GetLength(0), array.GetLength(1)];
                for (int r = 0; r < matrix.GetLength(0); r++)
                {
                    for (int c = 0; c < matrix.GetLength(1); c++)
                    {
                        if (array[r, c].Kind != ExcelValueKind.Number)
                        {
                            return false;
                        }

                        matrix[r, c] = array[r, c].Number;
                    }
                }

                return true;
            }

            case OperandKind.Value when operand.IsError:
                error = operand;
                return false;
            default:
                return false;
        }
    }

    /// <summary>
    /// MDETERM (4b.00 in 1.5): the matrix reduced by Gaussian elimination (4b.01), then its diagonal multiplied from the
    /// top left, negated after an odd number of row swaps. A matrix that is not square is #VALUE!; an overflow or a
    /// division by zero on the way is #NUM!.
    /// </summary>
    private static Operand Mdeterm(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var matrixArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryMatrix(e, matrixArgument, out var matrix, out var error))
        {
            return error;
        }

        int n = matrix.GetLength(0);
        if (n != matrix.GetLength(1))
        {
            return Operand.Of(ExcelError.Value);
        }

        ref var arithmetic = ref e.Arithmetic;
        bool odd = Eliminate(ref arithmetic, matrix, n);
        double determinant = matrix[0, 0];
        for (int i = 1; i < n; i++)
        {
            determinant = arithmetic.Multiply(determinant, matrix[i, i]);
        }

        if (odd)
        {
            determinant = ExcelArithmetic.Negate(determinant);
        }

        return MatrixResult(ref arithmetic, Operand.Of(determinant));
    }

    /// <summary>
    /// MINVERSE (4b.00 in 1.5): the matrix with the identity beside it reduced by the same elimination, then each column
    /// of the identity solved from the bottom row up (4b.02). A singular matrix divides by zero there: #NUM!.
    /// </summary>
    private static Operand Minverse(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var matrixArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryMatrix(e, matrixArgument, out var matrix, out var error))
        {
            return error;
        }

        int n = matrix.GetLength(0);
        if (n != matrix.GetLength(1))
        {
            return Operand.Of(ExcelError.Value);
        }

        var augmented = new double[n, 2 * n];
        for (int r = 0; r < n; r++)
        {
            for (int c = 0; c < n; c++)
            {
                augmented[r, c] = matrix[r, c];
            }

            augmented[r, n + r] = 1;
        }

        ref var arithmetic = ref e.Arithmetic;
        Eliminate(ref arithmetic, augmented, n);
        for (int c = n; c < 2 * n; c++)
        {
            augmented[n - 1, c] = arithmetic.Divide(augmented[n - 1, c], augmented[n - 1, n - 1]);
            for (int i = n - 2; i >= 0; i--)
            {
                double sum = augmented[i, c];
                for (int j = i + 1; j < n; j++)
                {
                    sum = arithmetic.Add(ExcelArithmetic.Negate(arithmetic.Multiply(augmented[i, j], augmented[j, c])), sum);
                }

                augmented[i, c] = arithmetic.Divide(sum, augmented[i, i]);
            }
        }

        var inverse = new ExcelValue[n, n];
        for (int r = 0; r < n; r++)
        {
            for (int c = 0; c < n; c++)
            {
                inverse[r, c] = augmented[r, n + c];
            }
        }

        return MatrixResult(ref arithmetic, Operand.Of(inverse));
    }

    /// <summary>
    /// MMULT (4b.00 in 1.5): each element the sum, in order, of the row's elements times the column's. The first's
    /// columns must be the second's rows, or it is #VALUE!.
    /// </summary>
    private static Operand Mmult(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (leftArgument, rightArgument) = arguments;
        if (!TryMatrix(e, leftArgument, out var left, out var error) || !TryMatrix(e, rightArgument, out var right, out error))
        {
            return error;
        }

        int rows = left.GetLength(0), inner = left.GetLength(1), columns = right.GetLength(1);
        if (inner != right.GetLength(0))
        {
            return Operand.Of(ExcelError.Value);
        }

        ref var arithmetic = ref e.Arithmetic;
        var product = new ExcelValue[rows, columns];
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                double sum = 0;
                for (int k = 0; k < inner; k++)
                {
                    sum = arithmetic.Add(arithmetic.Multiply(left[r, k], right[k, c]), sum);
                }

                product[r, c] = sum;
            }
        }

        return MatrixResult(ref arithmetic, Operand.Of(product));
    }

    // Any flag raised while working out a matrix function makes it #NUM!.
    private static Operand MatrixResult(ref ExcelArithmetic arithmetic, Operand result)
    {
        if (!arithmetic.Failed)
        {
            return result;
        }

        arithmetic = default;
        return Operand.Of(ExcelError.Number);
    }

    // Gaussian elimination over the first n rows (4b.01 in 1.5): for each column the row below with the largest
    // magnitude, if strictly larger, is swapped in from that column on; then each row below with a non-zero element there
    // takes f = that element / the pivot and has −(pivot row × f) added to its later columns. True after an odd number
    // of swaps.
    private static bool Eliminate(ref ExcelArithmetic arithmetic, double[,] matrix, int n)
    {
        int columns = matrix.GetLength(1);
        bool odd = false;
        for (int k = 0; k < n - 1; k++)
        {
            int pivot = k;
            for (int r = k + 1; r < n; r++)
            {
                if (arithmetic.Subtract(Math.Abs(matrix[r, k]), Math.Abs(matrix[pivot, k])) > 0)
                {
                    pivot = r;
                }
            }

            if (pivot != k)
            {
                odd = !odd;
                for (int c = k; c < columns; c++)
                {
                    (matrix[k, c], matrix[pivot, c]) = (matrix[pivot, c], matrix[k, c]);
                }
            }

            for (int r = k + 1; r < n; r++)
            {
                if (matrix[r, k] == 0)
                {
                    continue;
                }

                double f = arithmetic.Divide(matrix[r, k], matrix[k, k]);
                for (int c = k + 1; c < columns; c++)
                {
                    matrix[r, c] = arithmetic.Add(ExcelArithmetic.Negate(arithmetic.Multiply(matrix[k, c], f)), matrix[r, c]);
                }
            }
        }

        return odd;
    }

    // ---- Information ----------------------------------------------------------------------------------------------

    /// <summary>
    /// CELL(type, reference): of the reference's first cell (the window's active cell with none): "address" its absolute
    /// reference, "col" and "row", "contents" its value (0 when empty), "format" its number format's code, "prefix" the
    /// alignment mark of text, "protect" 1 when locked, "type" b (empty), l (text) or v, "width" its column's width in
    /// whole characters. Any other type is #VALUE!.
    /// </summary>
    private static Operand Cell(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, referenceArgument) = arguments;
        if (!TryText(e, typeArgument, out string type, out var error))
        {
            return error;
        }

        CellArea area;
        if (referenceArgument.IsGiven())
        {
            if (referenceArgument.Kind != OperandKind.Reference)
            {
                return referenceArgument.IsError ? referenceArgument : Operand.Of(ExcelError.Value);
            }

            area = referenceArgument.GetArea(0);
        }
        else if (e.Calculator.Document.Windows is [var window, ..])
        {
            area = CellArea.Of(window.ActiveRow, window.ActiveColumn);
        }
        else
        {
            area = CellArea.Of(0, 0);
        }

        var source = area.Source ?? e.Calculator;
        var document = source.Document;
        var cell = document.Cells.Find(area.FirstRow, area.FirstColumn);
        var value = source.GetCellValue(area.FirstRow, area.FirstColumn);
        switch (type.ToLowerInvariant())
        {
            case "address":
                return Operand.Of(CommandSession.Absolute(CellArea.Of(area.FirstRow, area.FirstColumn)));
            case "col":
                return Operand.Of(area.FirstColumn + 1.0);
            case "row":
                return Operand.Of(area.FirstRow + 1.0);
            case "contents":
                return Operand.Of(value.IsEmpty ? 0 : value);
            case "protect":
                return Operand.Of(cell?.IsLocked ?? true ? 1.0 : 0.0);
            case "type":
                return Operand.Of(value.IsEmpty ? "b" : value.Kind == ExcelValueKind.Text ? "l" : "v");
            case "width":
                return Operand.Of(document.State.GetColumnWidthInCharacters(area.FirstColumn));
            case "format":
            {
                return document.GetNumberFormat(cell?.NumberFormat ?? 0, e.Language) is { } format
                    ? Operand.Of(FormatCode(format.ToText(e.Calculator.Version, e.Language)))
                    : Operand.Of(ExcelError.Value);
            }

            case "prefix":
                return Operand.Of(value.Kind != ExcelValueKind.Text ? string.Empty : (cell?.Alignment ?? ExcelAlignment.General) switch
                {
                    ExcelAlignment.Center => "^",
                    ExcelAlignment.Right => "\"",
                    ExcelAlignment.Fill => "\\",
                    _ => "'",
                });
            default:
                return Operand.Of(ExcelError.Value);
        }
    }

    // CELL("format")'s code for a number format (Functions 1.5 Edges): G for General; D1 to D9 for the built-in dates
    // and times; otherwise P for a percentage, S for scientific, C for currency or F, then the first section's decimal
    // places (`#,##0` is F0, `0.000` F3). Null for a date or time format Excel 1.5 has no code for here.
    private static string FormatCode(string format)
    {
        switch (format)
        {
            case "General":
                return "G";
            case "d-mmm-yy":
                return "D1";
            case "d-mmm":
                return "D2";
            case "mmm-yy":
                return "D3";
            case "m/d/yy" or "m/d/yy h:mm":
                return "D4";
            case "h:mm:ss AM/PM":
                return "D6";
            case "h:mm AM/PM":
                return "D7";
            case "h:mm:ss":
                return "D8";
            case "h:mm":
                return "D9";
        }

        // Any other date or time format, and one with no digit placeholder (`@`), is G; a comma changes nothing (`Formula
        // Gaps`: `yyyy`, `mmmm d, yyyy` and `@` G, `#,##0` F0, `0.0;(0.0)` F1).
        string section = format.Split(';')[0];
        if (section.AsSpan().IndexOfAny("dmyhs") >= 0 || section.AsSpan().IndexOfAny("0#") < 0)
        {
            return "G";
        }

        int point = section.IndexOf('.');
        int decimals = 0;
        for (int i = point + 1; point >= 0 && i < section.Length && section[i] is '0' or '#'; i++)
        {
            decimals++;
        }

        char letter = section.Contains('%') ? 'P' : section.Contains('E') ? 'S' : section.Contains('$') ? 'C' : 'F';
        return letter + decimals.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    // ---- Statistics ---------------------------------------------------------------------------------------------

    /// <summary>PRODUCT: the numbers multiplied as SUM adds them; none is 0.</summary>
    private static Operand Product(FormulaEvaluator e, List<double> numbers)
    {
        if (numbers.Count == 0)
        {
            return Operand.Of(0.0);
        }

        ref var arithmetic = ref e.Arithmetic;
        double product = 1;
        foreach (double number in numbers)
        {
            product = arithmetic.Multiply(product, number);
        }

        return Settle(e, product);
    }

    /// <summary>COUNTA: the values among the arguments, everything but an empty cell (text, errors, empty text too).</summary>
    private static Operand CountAll(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        using var valuesLease = ScratchList<(ExcelValue Value, bool Direct)>.Rent(out var values);
        int count = 0;
        foreach (var argument in arguments)
        {
            values.Clear();
            Values(e, argument, values);
            foreach (var (value, direct) in values)
            {
                if (direct ? argument.Kind != OperandKind.Missing : !value.IsEmpty)
                {
                    count++;
                }
            }
        }

        return Operand.Of(count);
    }

    /// <summary>VARP: VAR's sums over n rather than n − 1; no values is #DIV/0!.</summary>
    private static Operand PopulationVariance(FormulaEvaluator e, List<double> numbers)
    {
        if (numbers.Count == 0)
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
        return Operand.Of(arithmetic.Divide(spread < 0 ? 0 : spread, numbers.Count));
    }

    // STDEVP: the square root of VARP.
    private static Operand PopulationStandardDeviation(FormulaEvaluator e, List<double> numbers)
    {
        var variance = PopulationVariance(e, numbers);
        return variance.IsError ? variance : Operand.Of(ExcelMath.Sqrt(ref e.Arithmetic, variance.Value.Number));
    }
}
