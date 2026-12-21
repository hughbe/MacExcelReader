namespace MacExcelReader;

// The text functions: LEN, MID, SEARCH, VALUE, TEXT and the rest.
internal static partial class WorksheetFunctions
{
    private static Operand Text1(FormulaEvaluator e, in Operand textArgument, Func<string, Operand> function)
        => TryText(e, textArgument, out string text, out var error) ? function(text) : error;

    // The longest text Excel holds.
    private const int MaxText = 255;

    // REPT: at most 255 characters (docs/Calculation.md).
    private static Operand Rept(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, timesArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryNumber(e, timesArgument, out double times, out error))
        {
            return error;
        }

        if (!TryTextCount(times, out int n))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (text.Length == 0 || n == 0)
        {
            return Operand.Of(string.Empty);
        }

        int length = Math.Min(MaxText, text.Length * Math.Min(n, MaxText + 1));
        return Operand.Of(string.Create(length, text, (span, t) =>
        {
            for (int i = 0; i < span.Length; i++)
            {
                span[i] = t[i % t.Length];
            }
        }));
    }

    // A count or position of characters, as MID and REPT take one: a whole number in 16 bits, cut toward zero, where any
    // negative number, -0.5 among them, and 32768 or more are #VALUE! (`Calc Sweep`).
    private static bool TryTextCount(double x, out int count)
    {
        count = x is >= 0 and < 32768 ? (int)x : -1;
        return count >= 0;
    }

    // MID from position 0 or with a negative length is #VALUE!; past the end it is empty (docs/Calculation.md).
    private static Operand Mid(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, startArgument, countArgument) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryNumber(e, startArgument, out double start, out error) || !TryNumber(e, countArgument, out double count, out error))
        {
            return error;
        }

        if (!TryTextCount(start, out int s) || !TryTextCount(count, out int n) || s < 1)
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

        // A number is made text first, as its argument's type takes it, and read back, so VALUE(1/3) is 0.33333333333333
        // (`Fuzz Questions`).
        var value = e.ToValue(textArgument);
        if (value.Kind == ExcelValueKind.Number && e.TryText(value, out string text, out _))
        {
            value = text;
        }

        return value.Kind switch
        {
            ExcelValueKind.Error => Operand.Of(value),
            ExcelValueKind.Text when ExcelNumberText.TryParse(value.Text, e.Version, e.Language.International, e.LocalNow.Year, out double number, out _) => Operand.Of(number),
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

        // The start's type is text (spec §15.3), so it is read as text and then as a number: TRUE is #VALUE! (`Calc Sweep`).
        double start = 1;
        if (startArgument.IsGiven() && !TryNumberAsText(e, startArgument, out start, out error))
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
        // The format is text, a number as its text (TEXT(1234.5,0) is 1235, and TEXT(1,5) #VALUE! in 1.00 only because its
        // format compiler refuses the 5, `Calc Sweep`); no release takes a logical value. Up to Excel 1.04 TEXT formats only numbers, TRUE as 1 and text that reads as one;
        // Excel 1.5 formats text that reads as a number and gives other text and logical values back as text,
        // TEXT("abc","0") "abc" and TEXT(TRUE,"0") "TRUE" (`Calc Types`).
        var (valueArgument, formatArgument) = arguments;
        var value = e.ToValue(valueArgument);
        if (value.Kind == ExcelValueKind.Error)
        {
            // The value is read first, so its error comes before anything wrong with the format (`Calc Fuzz S9`).
            return Operand.Of(value.Error);
        }

        bool excel15 = e.Version >= ExcelVersion.Excel150;
        if (e.ToValue(formatArgument).Kind is var formatKind && (formatKind == ExcelValueKind.Boolean))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryText(e, formatArgument, out string formatText, out var error))
        {
            return error;
        }

        if (excel15 && value.Kind == ExcelValueKind.Boolean)
        {
            return Operand.Of(e.Language.BooleanText(value.Boolean));
        }

        if (!e.TryNumber(value, out double number, out var code))
        {
            return excel15 && value.Kind == ExcelValueKind.Text ? Operand.Of(value) : Operand.Of(code);
        }

        // An infinity or a NaN a file holds has no text in a format (`NaN Rounding`).
        return double.IsFinite(number) && e.Calculator.TextFormat(formatText, e.Version) is { } format && format.TryFormatForText(number, e.Language.International, out string formatted)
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

        if (!double.IsFinite(number))
        {
            return Operand.Of(ExcelError.Value);
        }

        int places = Math.Clamp((int)Math.Truncate(decimals), -127, MaxText);
        // The format text is in the System's characters, as the format's own text is (Calculation.md).
        char point = e.Language.FormatCharacters[ExcelLanguage.FormatDecimalIndex];
        char thousands = e.Language.FormatCharacters[ExcelLanguage.FormatThousandsIndex];
        string body = places > 0 ? $"#{thousands}##0{point}{new string('0', places)}" : $"#{thousands}##0";
        // Excel's function table gives FIXED and DOLLAR the built-in formats 4 and 6 (spec §7) with as many decimals as
        // asked. Format 6 is the language's, each section without the space that ends it: $1,234.57 and ($1,234.57) in
        // English, and in the French 1.01, whose format 6 puts the symbol after a space and a minus sign before a
        // negative, -100.00 $ (`Calc Random 1.01 S7`).
        string text = !dollar ? body : CurrencyFormat(e.Language, body);
        // Past 255 characters the result is #VALUE!, as TEXT's is: FIXED(1E+300,1) and FIXED(1234.567,255) (`Calc Sweep`).
        var format = ExcelNumberFormat.Parse(text, ExcelVersion.Excel100, e.Language);
        string result = format.Format(RoundDecimal(number, places), e.Language);
        return result.Length > MaxText ? Operand.Of(ExcelError.Value) : Operand.Of(result);
    }

    // The language's currency format, built-in format 6, with body in place of its digits.
    private static string CurrencyFormat(ExcelLanguage language, string body)
    {
        const int Currency = 6;
        string[] sections = language.BuiltInFormats[Currency].ToText(ExcelVersion.Excel100, language).Split(';');
        string digits = $"#{language.FormatCharacters[ExcelLanguage.FormatThousandsIndex]}##0{language.FormatCharacters[ExcelLanguage.FormatDecimalIndex]}00";
        for (int i = 0; i < sections.Length; i++)
        {
            sections[i] = sections[i].Replace(digits, body).TrimEnd(' ');
        }

        return string.Join(';', sections);
    }
}
