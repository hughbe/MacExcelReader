using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The Macintosh's international settings, which a System keeps in its <c>INTL</c> resources 0 and 1: the decimal point,
/// the thousands and list separators, the currency symbol and its layout, the order and separators of dates and times,
/// and the names of the months and days. From Excel 1.01 the formulas, values and formats Excel reads and writes follow
/// them, so the same Excel reads <c>1,5</c> as one and a half on a French System and as 15 on an American one
/// (docs/Calculation.md, "The System's settings"). Excel 1.00 reads none of them.
/// </summary>
/// <remarks>
/// Give a language the settings of the System a release runs on with <see cref="ExcelLanguage.WithSystem"/>. Build them
/// from a System file's resource fork with <see cref="FromResources"/>, take <see cref="UnitedStates"/>, or change
/// them with <c>with</c>.
/// </remarks>
public sealed record ExcelInternational
{
    private const int DayCount = 7, MonthCount = 12, SuffixCount = 8, LongDateSeparatorCount = 5;

    private string[] _dayNames = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
    private string[] _monthNames =
        ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
    private string[] _timeSuffixes = ["", "", "", "", "", "", "", ""];
    private string[] _longDateSeparators = ["", ", ", " ", ", ", ""];
    private string _currencySymbol = "$";
    private string _currencyWord = "$";
    private bool _currencySpaceBefore, _currencySpaceAfter;

    /// <summary>
    /// Gets the settings of an American System, which every English release's own <c>INTL</c> resource also holds:
    /// <c>.</c>, <c>,</c> and <c>;</c>, a leading <c>$</c> with negative amounts in parentheses, dates month first
    /// with <c>/</c>, times with <c>:</c>, AM and PM, and the English names.
    /// </summary>
    public static ExcelInternational UnitedStates { get; } = new();

    /// <summary>Gets the decimal point: <c>.</c> in the United States.</summary>
    public char DecimalSeparator { get; init; } = '.';

    /// <summary>Gets the character between groups of thousands: <c>,</c> in the United States.</summary>
    public char ThousandsSeparator { get; init; } = ',';

    /// <summary>
    /// Gets the list separator the System gives: <c>;</c> in the United States. Excel puts it between the arguments of
    /// a function except in the countries it keeps the comma for (<see cref="ExcelLanguage.ListSeparator"/>).
    /// </summary>
    public char ListSeparator { get; init; } = ';';

    /// <summary>
    /// Gets the currency symbol, at most three characters and as the System holds it, with any space that keeps it
    /// apart from the number: <c>$</c> in the United States, <c>F</c> or <c> F</c> on a French System.
    /// </summary>
    public string CurrencySymbol
    {
        get => _currencySymbol;
        init
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            if (value.Length > 3)
            {
                throw new ArgumentException("A currency symbol is at most three characters.", nameof(value));
            }

            _currencySymbol = value;
            _currencyWord = SplitCurrency(value, out _currencySpaceBefore, out _currencySpaceAfter);
        }
    }

    /// <summary>Gets how amounts of money are written: <see cref="ExcelCurrencyFormat.UnitedStates"/> in the United States.</summary>
    public ExcelCurrencyFormat CurrencyFormat { get; init; } = ExcelCurrencyFormat.UnitedStates;

    /// <summary>Gets the order of the day, month and year in a date typed with three numbers.</summary>
    public ExcelDateOrder DateOrder { get; init; } = ExcelDateOrder.MonthDayYear;

    /// <summary>Gets the character between the parts of a date: <c>/</c> in the United States.</summary>
    public char DateSeparator { get; init; } = '/';

    /// <summary>Gets the character between the parts of a time: <c>:</c> in the United States.</summary>
    public char TimeSeparator { get; init; } = ':';

    /// <summary>Gets the text after a morning time, at most four characters: <c> AM</c> in the United States.</summary>
    public string MorningText { get; init; } = " AM";

    /// <summary>Gets the text after an afternoon time, at most four characters: <c> PM</c> in the United States.</summary>
    public string EveningText { get; init; } = " PM";

    /// <summary>
    /// Gets the eight suffixes a time may take, such as <c>h</c> after the hours; all empty in the United States. Excel
    /// reads past them in a typed time.
    /// </summary>
    public IReadOnlyList<string> TimeSuffixes
    {
        get => _timeSuffixes;
        init => _timeSuffixes = Exactly(value, SuffixCount, "time suffixes");
    }

    /// <summary>
    /// Gets whether the System measures in centimetres, which Excel's Page Setup shows its margins in.
    /// </summary>
    public bool IsMetric { get; init; }

    /// <summary>
    /// Gets the System's country code (the high byte of <c>intl0Vers</c>): 0 for the United States, 1 France, 2 Britain,
    /// 11 French Canada, 14 Japan, 15 Australia. Excel saves it in each document (<see cref="ExcelDocument.SystemCode"/>)
    /// and warns when it opens one saved under another.
    /// </summary>
    public byte Country { get; init; }

    /// <summary>Gets the names of the days, Sunday first, as dates show them.</summary>
    public IReadOnlyList<string> DayNames
    {
        get => _dayNames;
        init => _dayNames = Exactly(value, DayCount, "day names");
    }

    /// <summary>Gets the names of the months, January first, as dates show them and typed dates read them.</summary>
    public IReadOnlyList<string> MonthNames
    {
        get => _monthNames;
        init => _monthNames = Exactly(value, MonthCount, "month names");
    }

    /// <summary>
    /// Gets whether a long date puts the month before the day, as in <c>January 5, 1984</c>; true in the United States.
    /// </summary>
    public bool LongDateMonthFirst { get; init; } = true;

    /// <summary>
    /// Gets the five separators of a long date (<c>st0</c> to <c>st4</c>), at most four characters each: in the United
    /// States none before the date, a comma and space after the day of the week, a space after the month, a comma and
    /// space after the day, and none after the year. A typed date reads the last three.
    /// </summary>
    public IReadOnlyList<string> LongDateSeparators
    {
        get => _longDateSeparators;
        init => _longDateSeparators = Exactly(value, LongDateSeparatorCount, "long date separators");
    }

    // The currency symbol as Excel uses it: one space before it and one after are taken off, and remembered for the
    // formats Excel builds.
    internal string CurrencyWord => _currencyWord;

    internal bool CurrencySpaceBefore => _currencySpaceBefore;

    internal bool CurrencySpaceAfter => _currencySpaceAfter;

    private static string SplitCurrency(string currencySymbol, out bool spaceBefore, out bool spaceAfter)
    {
        var symbol = currencySymbol.AsSpan();
        spaceBefore = symbol.Length > 1 && symbol[0] == ' ';
        if (spaceBefore)
        {
            symbol = symbol[1..];
        }

        spaceAfter = symbol.Length > 1 && symbol[^1] == ' ';
        if (spaceAfter)
        {
            symbol = symbol[..^1];
        }

        return symbol.Length == currencySymbol.Length ? currencySymbol : symbol.ToString();
    }

    /// <summary>Gets whether two sets of settings are the same, their names and separators compared item by item.</summary>
    public bool Equals(ExcelInternational? other)
        => other is not null
            && (DecimalSeparator, ThousandsSeparator, ListSeparator, CurrencyFormat, DateOrder, DateSeparator, TimeSeparator, IsMetric, Country, LongDateMonthFirst)
                == (other.DecimalSeparator, other.ThousandsSeparator, other.ListSeparator, other.CurrencyFormat, other.DateOrder, other.DateSeparator,
                    other.TimeSeparator, other.IsMetric, other.Country, other.LongDateMonthFirst)
            && (_currencySymbol, MorningText, EveningText) == (other._currencySymbol, other.MorningText, other.EveningText)
            && _dayNames.AsSpan().SequenceEqual(other._dayNames) && _monthNames.AsSpan().SequenceEqual(other._monthNames)
            && _timeSuffixes.AsSpan().SequenceEqual(other._timeSuffixes) && _longDateSeparators.AsSpan().SequenceEqual(other._longDateSeparators);

    /// <inheritdoc/>
    public override int GetHashCode()
        => HashCode.Combine(DecimalSeparator, ThousandsSeparator, ListSeparator, _currencySymbol, DateOrder, Country, _monthNames[0], _dayNames[0]);

    /// <summary>
    /// Reads the settings from the resource fork of a System file: <c>INTL</c> 0 and 1, the resources the Macintosh's
    /// international routines read. A resource the fork lacks leaves the American settings.
    /// </summary>
    /// <exception cref="ExcelFormatException">A resource is too short.</exception>
    public static ExcelInternational FromResources(ReadOnlySpan<byte> resourceFork)
    {
        byte[]? numbers = null, names = null;
        ResourceFork.ForEach(resourceFork, ResourceFork.Type("INTL"u8), (id, data) =>
        {
            switch (id)
            {
                case NumbersId:
                    numbers = data.ToArray();
                    break;
                case NamesId:
                    names = data.ToArray();
                    break;
            }
        });

        var international = UnitedStates;
        if (numbers is not null)
        {
            international = international.WithNumbers(numbers);
        }

        if (names is not null)
        {
            international = international.WithNames(names);
        }

        return international;
    }

    /// <summary>
    /// Reads the settings from the bytes of the two resources: <c>INTL</c> 0 (<c>Intl0Rec</c>, 32 bytes) and, if given,
    /// <c>INTL</c> 1 (<c>Intl1Rec</c>, 332 bytes).
    /// </summary>
    /// <exception cref="ExcelFormatException">A resource is too short.</exception>
    public static ExcelInternational FromIntl(ReadOnlySpan<byte> intl0, ReadOnlySpan<byte> intl1 = default)
    {
        var international = UnitedStates.WithNumbers(intl0);
        return intl1.IsEmpty ? international : international.WithNames(intl1);
    }

    // INTL 0 and 1, and the fields of Intl0Rec and Intl1Rec (Inside Macintosh I-497).
    private const short NumbersId = 0, NamesId = 1;
    private const int NumbersLength = 32, NamesLength = 332, NameLength = 16, ShortStringLength = 4;
    private const int CurrencyAt = 3, CurrencyFormatAt = 6, DateOrderAt = 7, DateSeparatorAt = 9, MorningAt = 12,
        EveningAt = 16, TimeSeparatorAt = 20, SuffixesAt = 21, MetricAt = 29, VersionAt = 30;
    private const int MonthsAt = DayCount * NameLength, LongDateFormatAt = 305, LongDateSeparatorsAt = 308;

    private ExcelInternational WithNumbers(ReadOnlySpan<byte> data)
    {
        if (data.Length < NumbersLength)
        {
            throw new ExcelFormatException($"INTL 0 is {NumbersLength} bytes, not {data.Length}.");
        }

        var suffixes = new string[SuffixCount];
        for (int i = 0; i < SuffixCount; i++)
        {
            suffixes[i] = Characters(data.Slice(SuffixesAt + i, 1));
        }

        return this with
        {
            DecimalSeparator = MacRoman.GetChar(data[0]),
            ThousandsSeparator = MacRoman.GetChar(data[1]),
            ListSeparator = MacRoman.GetChar(data[2]),
            CurrencySymbol = Characters(data.Slice(CurrencyAt, 3)) is { Length: > 0 } symbol ? symbol : "$",
            CurrencyFormat = (ExcelCurrencyFormat)data[CurrencyFormatAt],
            DateOrder = (ExcelDateOrder)data[DateOrderAt],
            DateSeparator = MacRoman.GetChar(data[DateSeparatorAt]),
            MorningText = Characters(data.Slice(MorningAt, ShortStringLength)),
            EveningText = Characters(data.Slice(EveningAt, ShortStringLength)),
            TimeSeparator = MacRoman.GetChar(data[TimeSeparatorAt]),
            TimeSuffixes = suffixes,
            IsMetric = data[MetricAt] != 0,
            Country = data[VersionAt],
        };
    }

    private ExcelInternational WithNames(ReadOnlySpan<byte> data)
    {
        if (data.Length < NamesLength)
        {
            throw new ExcelFormatException($"INTL 1 is {NamesLength} bytes, not {data.Length}.");
        }

        var days = new string[DayCount];
        for (int i = 0; i < DayCount; i++)
        {
            days[i] = PascalString(data.Slice(i * NameLength, NameLength));
        }

        var months = new string[MonthCount];
        for (int i = 0; i < MonthCount; i++)
        {
            months[i] = PascalString(data.Slice(MonthsAt + i * NameLength, NameLength));
        }

        var separators = new string[LongDateSeparatorCount];
        for (int i = 0; i < LongDateSeparatorCount; i++)
        {
            separators[i] = Characters(data.Slice(LongDateSeparatorsAt + i * ShortStringLength, ShortStringLength));
        }

        return this with
        {
            DayNames = days,
            MonthNames = months,
            LongDateMonthFirst = data[LongDateFormatAt] != 0,
            LongDateSeparators = separators,
        };
    }

    // Characters padded with NULs, up to the first.
    private static string Characters(ReadOnlySpan<byte> bytes)
    {
        int end = bytes.IndexOf((byte)0);
        return MacRoman.GetString(end < 0 ? bytes : bytes[..end]);
    }

    // A Str15: a length byte and its characters.
    private static string PascalString(ReadOnlySpan<byte> bytes) => MacRoman.GetString(bytes.Slice(1, Math.Min(bytes[0], bytes.Length - 1)));

    private static string[] Exactly(IReadOnlyList<string> value, int count, string what)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Count != count)
        {
            throw new ArgumentException($"There are {count} {what}.", nameof(value));
        }

        return [.. value];
    }
}

/// <summary>How the System writes amounts of money (<c>currFmt</c> in <c>INTL</c> 0).</summary>
[Flags]
public enum ExcelCurrencyFormat : byte
{
    /// <summary>None of the flags: the symbol after the number, negatives in parentheses.</summary>
    None = 0,

    /// <summary>The symbol comes before the number, as in <c>$5</c>; otherwise after it, as in <c>5 F</c>.</summary>
    SymbolFirst = 0x10,

    /// <summary>A negative amount has a minus sign; otherwise it is in parentheses.</summary>
    MinusSign = 0x20,

    /// <summary>Zeros follow the decimal point (not read by Excel).</summary>
    TrailingZeros = 0x40,

    /// <summary>A zero comes before the decimal point of an amount under one.</summary>
    LeadingZero = 0x80,

    /// <summary>The United States: a leading zero, trailing zeros and the symbol first.</summary>
    UnitedStates = LeadingZero | TrailingZeros | SymbolFirst,
}

/// <summary>The order of a date's parts (<c>dateOrder</c> in <c>INTL</c> 0).</summary>
public enum ExcelDateOrder : byte
{
    /// <summary>Month, day, year, as in the United States.</summary>
    MonthDayYear = 0,

    /// <summary>Day, month, year.</summary>
    DayMonthYear = 1,

    /// <summary>Year, month, day.</summary>
    YearMonthDay = 2,

    /// <summary>Month, year, day; Excel reads no date of three numbers in this order.</summary>
    MonthYearDay = 3,

    /// <summary>Day, year, month; Excel reads no date of three numbers in this order.</summary>
    DayYearMonth = 4,

    /// <summary>Year, day, month; Excel reads no date of three numbers in this order.</summary>
    YearDayMonth = 5,
}
