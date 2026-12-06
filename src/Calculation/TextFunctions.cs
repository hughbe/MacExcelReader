namespace MacExcelReader;

// The text functions: LEN, MID, SEARCH, VALUE, TEXT and the rest.
internal static partial class WorksheetFunctions
{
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
}
