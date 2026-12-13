using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Formats values the way Excel 1.x displays them, through the tokens of their number format (spec §7,
/// docs/Display.md). Dates use the 1904 date system: serial 0 is 1 January 1904.
/// </summary>
public static class ExcelValueFormatter
{
    private static readonly DateTime s_epoch = new(1904, 1, 1);

    /// <summary>
    /// Gets whether a format index is a date format the way Excel decides it (<c>34.04</c> in 1.00;
    /// docs/Display.md): one of the built-in date and time formats 10–18, or a user-defined format of
    /// <paramref name="document"/> that shows a date (<see cref="ExcelNumberFormat.IsDate"/>).
    /// </summary>
    public static bool IsDateFormat(int index, ExcelDocument? document = null)
        => index is >= 10 and <= 18
            || (index >= ExcelNumberFormat.BuiltInCount && document?.GetNumberFormat(index)?.IsDate == true);

    /// <summary>
    /// Converts a 1904-system serial number to a date and time.
    /// </summary>
    public static DateTime ToDateTime(double serial) => s_epoch.AddDays(serial);

    /// <summary>
    /// Converts a date and time to a 1904-system serial number.
    /// </summary>
    public static double ToSerial(DateTime value) => (value - s_epoch).TotalDays;

    /// <summary>
    /// Formats a number with the format a cell's format index refers to. User-defined formats (index 19 and up)
    /// need the document that defines them; without it, or past its last format, the number is shown as General.
    /// </summary>
    public static string Format(double value, int formatIndex, ExcelDocument? document = null)
        => Format(value, formatIndex, document, ExcelVersion.Excel100);

    /// <summary>
    /// Formats a number with a format index as a given release shows it: the French 1.01 (<see cref="ExcelVersion.Excel101"/>)
    /// has its own built-in currency and date formats.
    /// </summary>
    public static string Format(double value, int formatIndex, ExcelDocument? document, ExcelVersion version, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.For(version);
        return FindFormat(formatIndex, document, language)?.Format(value, language) ?? FormatGeneral(value, language.International.DecimalSeparator);
    }

    /// <summary>
    /// Formats a number as <see cref="Format(double, int, ExcelDocument?)"/> does into <paramref name="destination"/>
    /// without allocating.
    /// </summary>
    /// <param name="value">The number.</param>
    /// <param name="formatIndex">The cell's number format index.</param>
    /// <param name="document">The document whose user-defined formats the index is into.</param>
    /// <param name="destination">Where the text goes.</param>
    /// <param name="charsWritten">How many characters were written.</param>
    /// <param name="language">The language whose built-in formats the index is into; null for English.</param>
    /// <returns>False if the text does not fit in <paramref name="destination"/>.</returns>
    public static bool TryFormat(double value, int formatIndex, ExcelDocument? document, Span<char> destination, out int charsWritten, ExcelLanguage? language = null)
    {
        if (FindFormat(formatIndex, document, language ?? ExcelLanguage.English) is { } format)
        {
            return format.TryFormat(value, destination, out charsWritten, language);
        }

        bool written = ExcelValue.FromNumber(value).TryFormat(destination, out charsWritten);
        if (language is { International.DecimalSeparator: not '.' and var point })
        {
            destination[..charsWritten].Replace('.', point);
        }

        return written;
    }

    /// <summary>
    /// Formats a cell's value for display as <see cref="FormatCell(ExcelCellRef, ExcelDocument?, ExcelLanguage?)"/> does, into
    /// <paramref name="destination"/> without allocating: text is copied straight from the file.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="document">The document whose user-defined formats the cell's index is into.</param>
    /// <param name="destination">Where the text goes.</param>
    /// <param name="charsWritten">How many characters were written.</param>
    /// <param name="language">The language of the built-in formats, TRUE, FALSE and the errors; null for English.</param>
    /// <returns>False if the text does not fit in <paramref name="destination"/>.</returns>
    public static bool TryFormatCell(ExcelCellRef cell, ExcelDocument? document, Span<char> destination, out int charsWritten, ExcelLanguage? language = null)
    {
        switch (cell.Type)
        {
            case ExcelCellType.Integer or ExcelCellType.Number:
                cell.TryGetNumber(out double number);
                return TryFormat(number, cell.NumberFormat, document, destination, out charsWritten, language);
            case ExcelCellType.Text when document?.GetNumberFormat(cell.NumberFormat) is not { SectionCount: 4 }:
                return cell.TryGetText(destination, out charsWritten);
            case ExcelCellType.Formula when document?.GetNumberFormat(cell.NumberFormat) is not { SectionCount: 4 }
                && cell.TryGetRawFormulaText(out var text):
                charsWritten = text.Length <= destination.Length ? MacRoman.GetChars(text, destination) : 0;
                return charsWritten == text.Length;
            default:
                return TryFormatValue(cell.Value, cell.NumberFormat, document, destination, out charsWritten, language);
        }
    }

    /// <summary>
    /// Formats a cell's value for display as <see cref="FormatCell(ExcelCell, ExcelDocument?, ExcelLanguage?)"/> does, into
    /// <paramref name="destination"/>.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="document">The document whose user-defined formats the cell's index is into.</param>
    /// <param name="destination">Where the text goes.</param>
    /// <param name="charsWritten">How many characters were written.</param>
    /// <param name="language">The language of the built-in formats, TRUE, FALSE and the errors; null for English.</param>
    /// <returns>False if the text does not fit in <paramref name="destination"/>.</returns>
    public static bool TryFormatCell(ExcelCell cell, ExcelDocument? document, Span<char> destination, out int charsWritten, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(cell);
        return TryFormatValue(cell.Value, cell.NumberFormat, document, destination, out charsWritten, language);
    }

    private static bool TryFormatValue(ExcelValue value, int numberFormat, ExcelDocument? document, Span<char> destination, out int charsWritten, ExcelLanguage? language)
    {
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                return TryFormat(value.Number, numberFormat, document, destination, out charsWritten, language);
            case ExcelValueKind.Text when document?.GetNumberFormat(numberFormat) is { SectionCount: 4 } format:
                string text = format.Format(value.Text, language);
                charsWritten = text.TryCopyTo(destination) ? text.Length : 0;
                return charsWritten == text.Length;
            case ExcelValueKind.Boolean or ExcelValueKind.Error when language is not null:
                string shown = language.ValueText(value);
                charsWritten = shown.TryCopyTo(destination) ? shown.Length : 0;
                return charsWritten == shown.Length;
            default:
                return value.TryFormat(destination, out charsWritten);
        }
    }

    private static ExcelNumberFormat? FindFormat(int formatIndex, ExcelDocument? document, ExcelLanguage language)
        => formatIndex < 0 ? null
            : document is not null ? document.GetNumberFormat(formatIndex, language)
            : formatIndex < ExcelNumberFormat.BuiltInCount ? language.BuiltInFormats[formatIndex] : null;

    /// <summary>
    /// Formats a number the way the General format does when Excel turns a number into text (as <c>""&amp;A1</c>
    /// does): rounded to 14 significant digits, written out in full from 1E-18 up to just below 1E+20 and with an
    /// exponent outside that range (docs/Display.md). This is General with room for 20 characters.
    /// </summary>
    public static string FormatGeneral(double value) => FormatGeneral(value, 20);

    // General with the System's decimal point.
    internal static string FormatGeneral(double value, char decimalPoint) => FormatGeneral(value, 20, decimalPoint);

    internal static string FormatGeneral(double value, int width, char decimalPoint)
    {
        string text = FormatGeneral(value, width);
        return decimalPoint == '.' ? text : text.Replace('.', decimalPoint);
    }

    /// <summary>
    /// Formats a number the way the General format shows it in a column with room for <paramref name="width"/>
    /// characters, not counting a minus sign (docs/Display.md, <c>19.0c</c> in Excel 1.00): as many digits as fit,
    /// switching to an exponent when the number does not fit written out. A negative number that rounds to nothing
    /// shows as <c>0</c>, without its sign (<c>19.0d</c>).
    /// </summary>
    public static string FormatGeneral(double value, int width)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(width);
        int size = GeneralSize(width);
        char[]? rented = size > 256 ? System.Buffers.ArrayPool<char>.Shared.Rent(size) : null;
        Span<char> buffer = rented ?? stackalloc char[256];
        try
        {
            return new string(buffer[..FormatGeneral(value, width, buffer)]);
        }
        finally
        {
            if (rented is not null)
            {
                System.Buffers.ArrayPool<char>.Shared.Return(rented);
            }
        }
    }

    // The most characters General can write with room for `width`: a sign, the digits written out with a point
    // and leading zeros, or a mantissa and an exponent.
    internal static int GeneralSize(int width) => width + 32;

    /// <summary>
    /// Formats a number as <see cref="FormatGeneral(double, int)"/> does into <paramref name="destination"/>, which
    /// must hold <see cref="GeneralSize"/> characters, and returns the number written.
    /// </summary>
    internal static int FormatGeneral(double value, int width, Span<char> destination, char decimalPoint)
    {
        int length = FormatGeneral(value, width, destination);
        if (decimalPoint != '.')
        {
            destination[..length].Replace('.', decimalPoint);
        }

        return length;
    }

    internal static int FormatGeneral(double value, int width, Span<char> destination)
    {
        int n = 0;
        Span<char> buffer = stackalloc char[15];
        int length;
        int exponent;
        if (double.IsFinite(value))
        {
            if (value < 0)
            {
                destination[n++] = '-';
            }

            length = Num2Str(Math.Abs(value), buffer, out exponent);
        }
        else
        {
            // Excel never makes an infinity or a NaN, but shows one it finds in a file as the number its decimal
            // conversion makes of the exponent field 0x7FF: ±1.7976931348623E+308 for ±infinity and
            // -2.6965397022935E+308 for a NaN of either sign (Excel 1.00, `NaN Cells`).
            if (double.IsNaN(value) || value < 0)
            {
                destination[n++] = '-';
            }

            (double.IsNaN(value) ? "26965397022935" : "17976931348623").CopyTo(buffer);
            length = 14;
            exponent = 309;
        }
        Span<char> digits = buffer[..length];

        // exponent counts the digits before the point: the value is 0.digits × 10^exponent.
        bool narrow = exponent is >= -3 and < 5 && width < 5;
        bool scientific;
        if (exponent > width)
        {
            scientific = !narrow;
        }
        else
        {
            int room = width + exponent - 2;
            scientific = room <= 0 || (exponent < -3 && room < digits.Length)
                ? width > 4 && !narrow
                : false;
        }

        if (!scientific)
        {
            int keep = exponent == 0 && width == 1 ? 0 : width;
            if (!(exponent == 0 && width == 1) && exponent < keep)
            {
                keep--;
                if (exponent <= 0)
                {
                    keep += exponent - 1;
                }
            }

            if (keep < digits.Length)
            {
                digits = buffer[..Round(buffer, digits.Length, ref exponent, keep)];
                // Rounding up can carry past the width, but rounding to nothing never turns scientific: a negative
                // number then shows as 0 (19.0d), even with room for no digits.
                if (exponent > width && !narrow && digits.Length > 0)
                {
                    scientific = true;
                }
            }

            if (!scientific)
            {
                if (digits.Length == 0)
                {
                    // Rounded to nothing: Excel writes 0 over the minus sign (19.0d).
                    destination[0] = '0';
                    return 1;
                }

                return n + Fixed(digits, exponent, destination[n..]);
            }
        }

        int mantissa = width <= 6 ? 1 : width - 6 + (exponent is > -100 and < 100 ? 1 : 0);
        if (mantissa < digits.Length)
        {
            digits = buffer[..Round(buffer, digits.Length, ref exponent, mantissa)];
        }

        if (digits.Length == 0)
        {
            buffer[0] = '0';
            digits = buffer[..1];
        }

        destination[n++] = digits[0];
        if (digits.Length > 1)
        {
            destination[n++] = '.';
            digits[1..].CopyTo(destination[n..]);
            n += digits.Length - 1;
        }

        int shown = exponent - 1;
        destination[n++] = 'E';
        destination[n++] = shown < 0 ? '-' : '+';
        Math.Abs(shown).TryFormat(destination[n..], out int written, Math.Abs(shown) >= 100 ? "000" : "00", System.Globalization.CultureInfo.InvariantCulture);
        return n + written;
    }

    // The digits written out: 1234, 12.34 or 0.001234.
    private static int Fixed(ReadOnlySpan<char> digits, int exponent, Span<char> destination)
    {
        if (digits.Length == 0)
        {
            destination[0] = '0';
            return 1;
        }

        if (exponent >= digits.Length)
        {
            digits.CopyTo(destination);
            destination[digits.Length..exponent].Fill('0');
            return exponent;
        }

        if (exponent > 0)
        {
            digits[..exponent].CopyTo(destination);
            destination[exponent] = '.';
            digits[exponent..].CopyTo(destination[(exponent + 1)..]);
            return digits.Length + 1;
        }

        destination[0] = '0';
        destination[1] = '.';
        destination.Slice(2, -exponent).Fill('0');
        digits.CopyTo(destination[(2 - exponent)..]);
        return 2 - exponent + digits.Length;
    }

    // Excel's decimal conversion: at most 14 significant digits, trailing zeros dropped, and the exponent that makes
    // the value 0.digits × 10^exponent. A tie at the 14th digit rounds down (99999999999999.5 gives 99999999999999).
    // Writes the digits to `result` and returns how many there are.
    internal static int Num2Str(double magnitude, Span<char> result, out int exponent)
    {
        exponent = 1;
        if (magnitude == 0)
        {
            return 0;
        }

        // Most numbers in sheets are decimals of a few digits, and a decimal of at most 14 digits that rounds to a
        // number is the number's 14-digit rounding: the number is within half a unit in its last place of the decimal,
        // far less than half a unit in the 14th digit. (A number exactly on a 15-digit tie is no such decimal.)
        if (TryShortDecimal(magnitude, result, out int count, out exponent))
        {
            return count;
        }

        // .NET gives the first 17 significant digits correctly rounded: d.dddd…E±x. They settle the 14 Excel keeps,
        // unless the 15th starts an apparent tie, 5 and then zeros, which the exact conversion has to decide. (A
        // value just below a tie rounds up to one at 17 digits, so it takes the exact path too.)
        Span<char> text = stackalloc char[32];
        magnitude.TryFormat(text, out int length, "E16", System.Globalization.CultureInfo.InvariantCulture);
        Span<char> digits = stackalloc char[17];
        digits[0] = text[0];
        text.Slice(2, 16).CopyTo(digits[1..]);
        if (digits[14] == '5' && !digits[15..].ContainsAnyExcept('0'))
        {
            var (exact, exactExponent) = Num2StrExact(magnitude);
            exact.CopyTo(result);
            exponent = exactExponent;
            return exact.Length;
        }

        exponent = int.Parse(text[19..length], System.Globalization.CultureInfo.InvariantCulture) + 1;
        long kept = long.Parse(digits[..14], System.Globalization.CultureInfo.InvariantCulture);
        if (digits[14] >= '5')
        {
            kept++;
            if (kept == 100_000_000_000_000)
            {
                kept = 10_000_000_000_000;
                exponent++;
            }
        }

        kept.TryFormat(result, out _, default, System.Globalization.CultureInfo.InvariantCulture);
        return result[..14].TrimEnd('0').Length;
    }

    // The digits of a number that is a decimal of at most 14 digits, n / 10^k for the fewest places k, and its exponent
    // (0.ddd × 10^exponent): n / 10^k, both exact, divides to the double nearest that decimal, so it is the number
    // exactly when the decimal rounds to it.
    private static bool TryShortDecimal(double magnitude, Span<char> result, out int count, out int exponent)
    {
        count = 0;
        exponent = 0;
        if (!TryShortDecimal(magnitude, out long whole, out int places))
        {
            return false;
        }

        whole.TryFormat(result, out int length, default, System.Globalization.CultureInfo.InvariantCulture);
        exponent = length - places;
        count = result[..length].TrimEnd('0').Length;
        return true;
    }

    /// <summary>
    /// Finds a positive number as a decimal of at most 14 significant digits, whole / 10^places for the fewest places,
    /// when it is one; that decimal is the number's 14-digit rounding.
    /// </summary>
    internal static bool TryShortDecimal(double magnitude, out long whole, out int places)
    {
        whole = 0;
        places = 0;
        if (!(magnitude >= MinShortDecimal && magnitude < MaxShortDecimal))
        {
            return false;
        }

        for (; places < s_powersOfTen.Length; places++)
        {
            double scaled = magnitude * s_powersOfTen[places];
            if (scaled >= MaxShortDecimal)
            {
                return false;
            }

            double rounded = Math.Round(scaled);
            if (rounded != 0 && rounded / s_powersOfTen[places] == magnitude)
            {
                whole = (long)rounded;
                return true;
            }
        }

        return false;
    }

    // The range the decimals are looked for in: 14 digits whole, and down to where 14 places still say something.
    private const double MinShortDecimal = 1e-5, MaxShortDecimal = 1e14;

    private static readonly double[] s_powersOfTen = [1, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14];

    // The same conversion done exactly, for a value whose 15th digit may be an exact tie.
    private static (string Digits, int Exponent) Num2StrExact(double magnitude)
    {
        long bits = BitConverter.DoubleToInt64Bits(magnitude);
        int binaryExponent = (int)((bits >> 52) & 0x7FF);
        long mantissa = bits & 0xFFFFFFFFFFFFFL;
        if (binaryExponent == 0)
        {
            binaryExponent = 1;
        }
        else
        {
            mantissa |= 1L << 52;
        }

        binaryExponent -= 1075;
        System.Numerics.BigInteger numerator = mantissa, denominator = 1;
        if (binaryExponent >= 0)
        {
            numerator <<= binaryExponent;
        }
        else
        {
            denominator <<= -binaryExponent;
        }

        // The exact decimal digits: scale so that the quotient has at least 15 digits.
        int scale = 0;
        while (numerator / denominator < System.Numerics.BigInteger.Pow(10, 14))
        {
            numerator *= 10;
            scale++;
        }

        while (numerator / denominator >= System.Numerics.BigInteger.Pow(10, 15))
        {
            denominator *= 10;
            scale--;
        }

        var quotient = System.Numerics.BigInteger.DivRem(numerator, denominator, out var remainder);
        string fifteen = quotient.ToString(System.Globalization.CultureInfo.InvariantCulture);
        int exponent = 15 - scale;
        var kept = System.Numerics.BigInteger.Parse(fifteen[..14], System.Globalization.CultureInfo.InvariantCulture);
        int next = fifteen[14] - '0';
        if (next > 5 || (next == 5 && !remainder.IsZero))
        {
            kept++;
        }

        string digits = kept.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (digits.Length > 14)
        {
            digits = digits[..14];
            exponent++;
        }

        return (digits.TrimEnd('0'), exponent);
    }

    // Rounds the digits in `digits` to `keep` significant digits, half up, as Excel's General does, and returns how
    // many are left once trailing zeros are dropped.
    private static int Round(Span<char> digits, int length, ref int exponent, int keep)
    {
        if (keep <= 0)
        {
            if (keep == 0 && length > 0 && digits[0] >= '5')
            {
                digits[0] = '1';
                exponent++;
                return 1;
            }

            exponent = 1;
            return 0;
        }

        if (digits[keep] >= '5')
        {
            int i = keep - 1;
            while (i >= 0 && digits[i] == '9')
            {
                digits[i--] = '0';
            }

            if (i < 0)
            {
                digits[0] = '1';
                exponent++;
                return 1;
            }

            digits[i]++;
        }

        return digits[..keep].TrimEnd('0').Length;
    }

    /// <summary>
    /// Formats a cell's value for display using its number format; TRUE, FALSE and errors show as they are. Pass the
    /// document to use its user-defined formats, including Excel 1.5's text sections, and a language for a translated
    /// release's built-in formats, TRUE, FALSE and errors (<c>VRAI</c> in French); null for English.
    /// </summary>
    public static string FormatCell(ExcelCell cell, ExcelDocument? document = null, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(cell);
        return FormatValue(cell.Value, cell.NumberFormat, document, language ?? ExcelLanguage.English);
    }

    /// <summary>
    /// Formats a cell's value for display, as <see cref="FormatCell(ExcelCell, ExcelDocument?, ExcelLanguage?)"/> does, without
    /// creating the cell.
    /// </summary>
    public static string FormatCell(ExcelCellRef cell, ExcelDocument? document = null, ExcelLanguage? language = null)
        => FormatValue(cell.Value, cell.NumberFormat, document, language ?? ExcelLanguage.English);

    /// <summary>
    /// Gets the text Excel gives a number entered as a constant, as its formula bar shows it, GET.FORMULA gives it and a
    /// window showing formulas shows it: General, but from Excel 1.03 (`Intl Probe 2`; 1.04 <b>(inferred)</b>), where the
    /// number's format is a date or time format, whatever the System's date order,
    /// its date as m/d/yyyy, its time as h:mm:ss AM/PM, or both two spaces apart: the date when the number has whole
    /// days or no fraction, the time when it has a fraction (<c>1/2/1984  1:30:00 PM</c>, <c>12:00:30 PM</c>,
    /// <c>1/1/1904</c> for 0). A negative number has a minus sign before its magnitude's text (<c>-1/6/1904</c>), and one
    /// past the dates Excel can show is General (<c>Formula Gaps</c>, <c>Text Constants</c>).
    /// </summary>
    /// <param name="value">The number.</param>
    /// <param name="formatIndex">The cell's number format index.</param>
    /// <param name="document">The document whose formats the index is into.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language and System, for the decimal point; null for the release's own.</param>
    public static string FormatEntry(double value, int formatIndex, ExcelDocument? document, ExcelVersion version, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.For(version);
        bool date = version >= ExcelVersion.Excel103 && FindFormat(formatIndex, document, language)?.ShowsDateOrTime == true;
        if (date)
        {
            double magnitude = Math.Abs(value);
            double days = Math.Floor(magnitude);
            bool time = magnitude != days;
            var entry = days != 0 || !time ? (time ? s_entryDateTime : s_entryDate) : s_entryTime;
            if (entry.TryFormatForText(value, language.International, out string text))
            {
                return text;
            }
        }

        return FormatGeneral(value, language.International.DecimalSeparator);
    }

    private static readonly ExcelNumberFormat s_entryDate = ExcelNumberFormat.Parse("m/d/yyyy", ExcelVersion.Excel150);
    private static readonly ExcelNumberFormat s_entryTime = ExcelNumberFormat.Parse("h:mm:ss AM/PM", ExcelVersion.Excel150);
    private static readonly ExcelNumberFormat s_entryDateTime = ExcelNumberFormat.Parse("m/d/yyyy  h:mm:ss AM/PM", ExcelVersion.Excel150);

    /// <summary>
    /// Gets what a cell shows when its window shows formulas (docs/Display.md, "Formulas shown"), and what the text
    /// export then writes for it: a formula's text, as
    /// <see cref="ExcelFormula.ToDisplayText(ExcelDocument, ExcelCellAddress, ExcelReferenceStyle, ExcelLanguage?)"/> gives it, a
    /// number in General, and text, TRUE, FALSE and errors as they are. An empty cell shows nothing.
    /// </summary>
    public static string FormatFormulaView(ExcelCellRef cell, ExcelDocument document)
        => FormatFormulaView(cell, document, ExcelVersion.Excel100);

    /// <summary>
    /// Gets what a cell shows when its window shows formulas, as <see cref="FormatFormulaView(ExcelCellRef, ExcelDocument)"/>
    /// does, a number as <see cref="FormatEntry"/> gives it for the release: Excel 1.5 shows a date as m/d/yyyy.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="document">The document the cell is in.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language formulas, logical values and errors show in; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public static string FormatFormulaView(ExcelCellRef cell, ExcelDocument document, ExcelVersion version, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        language ??= ExcelLanguage.For(version);
        return cell.Type switch
        {
            ExcelCellType.Empty => string.Empty,
            ExcelCellType.Formula or ExcelCellType.NumericFormula
                => cell.GetCell().Formula!.ToDisplayText(document, new ExcelCellAddress(cell.Row, cell.Column), document.State.ReferenceStyle, language),
            _ => cell.Value.Kind == ExcelValueKind.Number ? FormatEntry(cell.Value.Number, cell.NumberFormat, document, version, language) : language.ValueText(cell.Value),
        };
    }
    /// <summary>
    /// Formats a cell's value as Excel shows it in its column (docs/Display.md): General fits the column, fills repeat
    /// across it, and a number, TRUE, FALSE or error too wide for it shows as a row of <c>#</c>. Text is returned
    /// whole, since Excel lets it run into the next cells (<see cref="LayoutCell"/>). Excel measures in pixels with
    /// the sheet's standard font, from <see cref="ExcelDocument.Fonts"/> or Excel 1.00's System, where a family the
    /// System lacks is Geneva at the same size; only with fonts that have neither Geneva nor Chicago does every
    /// character count as one cached digit width (<see cref="ExcelSheetState.DigitWidth"/>). Excel 1.00 and 1.5 draw
    /// alike; pass <see cref="ExcelVersion.Excel103"/> for Excel 1.03, which differs in font sizes the System has no
    /// bitmap for.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="document">The document the cell is in.</param>
    /// <param name="column">The cell's column.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language logical values, errors and built-in formats show in; null for the release's
    /// own (<see cref="ExcelLanguage.For"/>).</param>
    public static string FormatCell(ExcelCell cell, ExcelDocument document, int column, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(cell);
        ArgumentNullException.ThrowIfNull(document);
        return Fit(cell.Value, cell.NumberFormat, cell.Bold, cell.Italic, document, column, version, language ?? ExcelLanguage.For(version)).Text;
    }

    // A value as Excel shows it in a cell's column, the cell (if any) giving its format and style: what FormatCell gives
    // for a value a macro holds apart from the cell's record.
    internal static string FormatInColumn(ExcelValue value, ExcelCell? cell, ExcelDocument document, int column, ExcelVersion version, ExcelLanguage language)
        => Fit(value, cell?.NumberFormat ?? 0, cell?.Bold ?? false, cell?.Italic ?? false, document, column, version, language).Text;

    /// <summary>
    /// Formats a cell's value as Excel shows it in its column, as
    /// <see cref="FormatCell(ExcelCell, ExcelDocument, int, ExcelVersion, ExcelLanguage?)"/> does, without creating the cell.
    /// </summary>
    public static string FormatCell(ExcelCellRef cell, ExcelDocument document, int column, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        return Fit(cell.Value, cell.NumberFormat, cell.Bold, cell.Italic, document, column, version, language ?? ExcelLanguage.For(version)).Text;
    }

    /// <summary>
    /// Works out how Excel draws a cell (docs/Display.md), as 1.00 and 1.5 do, the French 1.01 (VRAI and FAUX) with
    /// <see cref="ExcelVersion.Excel101"/>, or 1.03 with <see cref="ExcelVersion.Excel103"/>: the text it shows, where
    /// it starts and the stretch of the row it is clipped to, in pixels from the left edge of column A. Returns null
    /// for a cell with no value, in a hidden column or in the margin column past IV (column 256), which Excel never
    /// draws.
    /// </summary>
    /// <param name="document">The document.</param>
    /// <param name="row">The cell's row.</param>
    /// <param name="column">The cell's column.</param>
    /// <param name="version">The release whose rules to follow.</param>
    /// <param name="language">The language logical values, errors and built-in formats show in; null for the release's
    /// own (<see cref="ExcelLanguage.For"/>).</param>
    public static ExcelCellDisplay? LayoutCell(ExcelDocument document, int row, int column, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(column, ExcelCellGrid.MaxColumns);
        int left = 0;
        for (int c = 0; c < column; c++)
        {
            left += document.State.GetColumnWidth(c);
        }

        return Layout(document, row, column, left, version, language ?? ExcelLanguage.For(version));
    }

    // LayoutCell for a cell whose column starts `left` pixels from column A's left edge. The cell is read through its
    // table entry, so no ExcelCell is created.
    internal static ExcelCellDisplay? Layout(ExcelDocument document, int row, int column, int left, ExcelVersion version, ExcelLanguage language, bool boldDigits = false)
    {
        if (LayOut(document, row, column, left, version, language, boldDigits) is not { } display)
        {
            return null;
        }

        // Excel 1.5 draws a value in its format section's colour (spec §7).
        if (version < ExcelVersion.Excel150)
        {
            return display;
        }

        var cell = document.Cells;
        cell.GetWords(row, column, out ushort word0, out ushort word1, out ushort word2);
        var reference = new ExcelCellRef(cell, row, column, word0, word1, word2);
        var format = reference.NumberFormat == 0 ? null : document.GetNumberFormat(reference.NumberFormat, language);
        var value = reference.Value;
        var color = format is null ? null
            : value.Kind == ExcelValueKind.Number ? format.GetColor(value.Number)
            : value.Kind == ExcelValueKind.Text ? format.GetTextColor()
            : null;
        return color is null ? display : display with { Color = color };
    }

    private static ExcelCellDisplay? LayOut(ExcelDocument document, int row, int column, int left, ExcelVersion version, ExcelLanguage language, bool boldDigits)
    {
        var grid = document.Cells;
        var state = document.State;
        int width = ColumnWidth(state, column);
        if ((uint)row >= (uint)grid.RowCount || (uint)column >= (uint)grid.ColumnCount || width == 0)
        {
            return null;
        }

        grid.GetWords(row, column, out ushort word0, out ushort word1, out ushort word2);
        var cell = new ExcelCellRef(grid, row, column, word0, word1, word2);
        if (cell.Type == ExcelCellType.Empty)
        {
            return null;
        }

        int right = left + width;
        var value = cell.Value;
        var (text, measure, italicExtra, hashes, tail) = Fit(value, cell.NumberFormat, cell.Bold, cell.Italic, document, column, version, language, boldDigits);
        var alignment = hashes ? ExcelAlignment.Center : cell.Alignment;
        if (alignment == ExcelAlignment.General)
        {
            // General puts text on the left, numbers on the right and TRUE, FALSE and errors in the middle (19.0e).
            alignment = value.Kind switch
            {
                ExcelValueKind.Text => ExcelAlignment.Left,
                ExcelValueKind.Number => ExcelAlignment.Right,
                _ => ExcelAlignment.Center,
            };
        }

        if (alignment == ExcelAlignment.Fill)
        {
            // A fill runs on over the following blank cells that are Fill aligned, and hidden columns (19.06), and
            // repeats its text as many whole times as fit, at least once (19.0b).
            int last = column;
            int runRight = right;
            for (int c = column + 1; c < ExcelCellGrid.MaxColumns; c++)
            {
                int w = state.GetColumnWidth(c);
                if (w != 0 && !(document.Cells.GetCellType(row, c) == ExcelCellType.Empty && document.Cells.GetAlignment(row, c) == ExcelAlignment.Fill))
                {
                    break;
                }

                last = c;
                runRight += w;
            }

            int once = measure.Width(text);
            int count = once == 0 ? 0 : Math.Max(1, (runRight - left - 2 - italicExtra) / once);
            var repeated = new System.Text.StringBuilder(text.Length * count);
            for (int i = 0; i < count; i++)
            {
                repeated.Append(text);
            }

            text = repeated.ToString();
            return new ExcelCellDisplay(text, alignment, left + 2, once * count + italicExtra, left, runRight - 1);
        }

        int textWidth = measure.Width(text) + italicExtra;
        int x = alignment switch
        {
            ExcelAlignment.Right => right - 2 - textWidth,
            ExcelAlignment.Center => (left + right - textWidth) >> 1,
            _ => left + 2,
        };

        int clipLeft = left;
        int clipRight = right - 1;
        if (value.Kind == ExcelValueKind.Text)
        {
            // Text runs into blank neighbours, on the side it is aligned away from, until a cell with a value
            // (19.07, 19.04, 19.05). Formatting alone does not stop it, and hidden columns let it through, even
            // with a value in them.
            if (alignment != ExcelAlignment.Right)
            {
                for (int c = column + 1; x + textWidth > clipRight && c < ExcelCellGrid.MaxColumns && Passes(document, row, c); c++)
                {
                    clipRight += state.GetColumnWidth(c);
                }
            }

            if (alignment != ExcelAlignment.Left)
            {
                for (int c = column - 1; x < clipLeft && c >= 0 && Passes(document, row, c); c--)
                {
                    clipLeft -= state.GetColumnWidth(c);
                }
            }
        }

        // A value with a fill fills the room whatever its alignment: Excel draws it up to the end of the fill from the
        // left of the room and the rest against the right of the room (19.08).
        if (tail >= 0 && !hashes)
        {
            int tailWidth = measure.Width(text.AsSpan(tail));
            return new ExcelCellDisplay(text, ExcelAlignment.Left, left + 2, textWidth, clipLeft, clipRight, tail, right - 2 - tailWidth);
        }

        return new ExcelCellDisplay(text, alignment, x, textWidth, clipLeft, clipRight);
    }

    // Whether text running on passes over a cell: a blank one, or any in a hidden column.
    private static bool Passes(ExcelDocument document, int row, int column)
        => document.State.GetColumnWidth(column) == 0 || document.Cells.GetCellType(row, column) == ExcelCellType.Empty;

    /// <summary>
    /// Gets the height of every row of a sheet, and how far below a row's top its text sits, in pixels
    /// (docs/Display.md): the standard font's ascent + descent + 1, with the baseline one ascent down. 13 and 10 in
    /// Geneva 10. With fonts that have neither the family nor Geneva or Chicago, the cached values in the sheet state
    /// are used.
    /// </summary>
    public static (int Height, int Baseline) GetRowMetrics(ExcelDocument document)
    {
        ArgumentNullException.ThrowIfNull(document);
        var state = document.State;
        return document.StandardFontMetrics is { } font
            ? (font.RowHeight, font.Ascent)
            : (state.CachedRowHeight, state.CachedAscent);
    }

    // A column's width in pixels. The table's margin column, one past IV (spec §6.1), is never drawn: it has no width,
    // like a hidden column.
    private static int ColumnWidth(ExcelSheetState state, int column)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(column, ExcelCellGrid.MaxColumns);
        return column < ExcelCellGrid.MaxColumns ? state.GetColumnWidth(column) : 0;
    }

    // A value as Excel 1.00 fits it into its column (19.0a, 19.0e): the text, how it was measured, the room italic
    // takes, and whether it became a row of #s.
    private static (string Text, TextMeasure Measure, int ItalicExtra, bool Hashes, int Tail) Fit(
        ExcelValue value, int numberFormat, bool bold, bool italic, ExcelDocument document, int column, ExcelVersion version, ExcelLanguage language, bool boldDigits = false)
    {
        var state = document.State;
        var font = document.StandardFontMetrics;
        var measure = font is not null
            ? TextMeasure.Pixels(font, bold, version)
            : TextMeasure.Fixed(bold ? state.BoldDigitWidth : state.DigitWidth);

        // After a bold text, boolean or error cell, Excel 1.00 divides by the bold digit width until the next redraw
        // (docs/Display.md, Excel bugs).
        if (boldDigits && !bold)
        {
            measure = measure.WithDigitWidth(font is not null ? TextMeasure.Pixels(font, true, version).DigitWidth : state.BoldDigitWidth);
        }
        int italicExtra = !italic ? 0 : font?.ItalicExtra ?? state.HalfAscent;

        // The room is the column less 2 pixels each side and the italic allowance.
        int room = ColumnWidth(state, column) - 4 - italicExtra;
        var (text, hashes, tail) = FitRoom(value, numberFormat, document, room, measure, language);
        return (text, measure, italicExtra, hashes, tail);
    }

    // A value fitted into so much room measured so (19.0e): its text, whether it became a row of #s, and where a
    // format's fill ends.
    internal static (string Text, bool Hashes, int Tail) FitRoom(ExcelValue value, int numberFormat, ExcelDocument document, int room, TextMeasure measure, ExcelLanguage language)
    {
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
            {
                double number = value.Number;
                var format = document.GetNumberFormat(numberFormat, language);
                string text;
                int tail = -1;
                if (format is null && numberFormat != 0)
                {
                    // A format index past the document's formats: Excel 1.00 draws nothing (docs/Display.md).
                    text = string.Empty;
                }
                else if (format is null || numberFormat == 0)
                {
                    // General: as many characters as there are digit widths, less a minus sign (19.0d).
                    int digits = (room - (number < 0 ? measure.Width('-') : 0)) / measure.DigitWidth;
                    text = FormatGeneral(number, Math.Max(0, digits), language.International.DecimalSeparator);
                }
                else
                {
                    text = format.Format(number, room, measure, language.International, out tail);
                    if (text.Length > 0 && !text.AsSpan().ContainsAnyExcept('#'))
                    {
                        return (text, true, -1);
                    }
                }

                return measure.FitWidth(text) > room
                    ? (ExcelNumberFormat.Hashes(room, measure), true, -1)
                    : (text, false, tail);
            }

            case ExcelValueKind.Text:
                return (document.GetNumberFormat(numberFormat)?.Format(value.Text, language) ?? value.Text, false, -1);
            case ExcelValueKind.Empty:
                return (string.Empty, false, -1);
            default:
            {
                // TRUE, FALSE and errors show as they are, whatever the cell's format, or as #s (19.0e), in the
                // language's words: VRAI, FAUX and #NOM? in the French 1.01 (`Render Basics 1.01`, `French Entry`).
                string text = language.ValueText(value);
                return measure.FitWidth(text) > room
                    ? (ExcelNumberFormat.Hashes(room, measure), true, -1)
                    : (text, false, -1);
            }
        }
    }

    private static string FormatValue(ExcelValue value, int numberFormat, ExcelDocument? document, ExcelLanguage language)
    {
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                return Format(value.Number, numberFormat, document, ExcelVersion.Excel100, language);
            case ExcelValueKind.Text:
                // Excel 1.5's text section, when the format has one.
                return document?.GetNumberFormat(numberFormat)?.Format(value.Text, language) ?? value.Text;
            case ExcelValueKind.Empty:
                return string.Empty;
            default:
                // TRUE, FALSE and errors show as they are, whatever the cell's format, in the language's words.
                return language.ValueText(value);
        }
    }
}
