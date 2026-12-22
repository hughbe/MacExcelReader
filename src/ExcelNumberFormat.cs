using System.Globalization;
using System.Text;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>A section of a number format (spec §7).</summary>
public enum ExcelNumberFormatSection
{
    /// <summary>Negative numbers.</summary>
    Negative = 0,

    /// <summary>Zero.</summary>
    Zero = 1,

    /// <summary>Positive numbers.</summary>
    Positive = 2,

    /// <summary>Text: Excel 1.5's fourth section, present only in version-18 files.</summary>
    Text = 3,
}

/// <summary>
/// A tokenised number format: a descriptor giving each section's offset and length within the body, then the body
/// (spec §7). User-defined formats are stored in the document; the 19 built-in ones are in <see cref="BuiltIn"/>.
/// </summary>
/// <param name="Descriptor">The section offsets, the section lengths and the single-section byte: 7 bytes with three
/// sections, or 9 with Excel 1.5's text section.</param>
/// <param name="Body">The tokens.</param>
/// <exception cref="ArgumentException">The descriptor is not 7 or 9 bytes long, or gives a section outside the body.</exception>
public sealed record ExcelNumberFormat(byte[] Descriptor, byte[] Body)
{
    /// <summary>Gets the section offsets, the section lengths and the single-section byte.</summary>
    public byte[] Descriptor { get; } = Descriptor;

    /// <summary>Gets the tokens.</summary>
    public byte[] Body { get; } = Checked(Descriptor, Body);

    // The body, once every section the descriptor gives is known to be inside it.
    private static byte[] Checked(byte[] descriptor, byte[] body)
    {
        ArgumentNullException.ThrowIfNull(descriptor);
        ArgumentNullException.ThrowIfNull(body);
        if (descriptor.Length is not (7 or 9))
        {
            throw new ArgumentException("A number format's descriptor is 7 or 9 bytes long.", nameof(descriptor));
        }

        int sections = descriptor.Length / 2;
        for (int i = 0; i < sections; i++)
        {
            if (descriptor[i] + descriptor[sections + i] > body.Length)
            {
                throw new ArgumentException("A number format's section is outside its body.", nameof(descriptor));
            }
        }

        return body;
    }

    /// <summary>
    /// Compares two formats by their bytes: formats that compile to the same descriptor and body are equal.
    /// </summary>
    public bool Equals(ExcelNumberFormat? other)
        => other is not null && Descriptor.AsSpan().SequenceEqual(other.Descriptor) && Body.AsSpan().SequenceEqual(other.Body);

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.AddBytes(Descriptor);
        hash.AddBytes(Body);
        return hash.ToHashCode();
    }

    /// <summary>The number of built-in formats, numbered 0–18; a document's own formats are numbered from 19.</summary>
    public const int BuiltInCount = 19;

    // Excel 1.5's colour names (STR# 263), in the order of their numbers in a colour token (spec §7).
    internal static readonly string[] ColorNames = ["black", "white", "red", "green", "blue", "yellow", "magenta", "cyan"];

    // The bodies of Excel 1.00's FRMT 256 resource, in index order.
    private static readonly ExcelNumberFormat[] s_builtIn =
    [
        Create("00000001010101", "01"),
        Create("00000006060601", "030100000601"),
        Create("00000009090901", "030102020601050602"),
        Create("00000009090901", "030400000704030601"),
        Create("0000000C0C0C01", "030402020704030601050602"),
        Create("0C00000E0C0C00", "0304000022070403060102200304000002282207040306010229"),
        Create("0F0000110F0F00", "0304020222070403060105060202200304020202282207040306010506020229"),
        Create("00000008080801", "0301000206010225"),
        Create("0000000B0B0B01", "0301020406010506020225"),
        Create("0000000F0F0F01", "1C010202060105060202451D020602"),
        Create("00000007070701", "0F022F0B022F19"),
        Create("00000007070701", "0B022D11022D19"),
        Create("00000004040401", "0B022D11"),
        Create("00000004040401", "11022D19"),
        Create("0000000D0D0D01", "1F023A160220210202414D504D"),
        Create("00000010101001", "1F023A16023A180220210202414D504D"),
        Create("00000004040401", "13023A16"),
        Create("00000007070701", "13023A16023A18"),
        Create("0000000D0D0D01", "0F022F0B022F19022013023A16"),
    ];

    // The French Excel 1.01's FRMT 256: 1.00's, but for the currency formats 5 and 6 (#,##0 $;-#,##0 $, the symbol
    // after the number) and the dates 10 and 18 (d/m/yy, d/m/yy h:mm). The descriptors are 1.00's.
    private static readonly ExcelNumberFormat[] s_builtIn101 =
    [
        .. s_builtIn[..5],
        Create("0C00000E0C0C00", "03040000070403060102202203040000022D0704030601022022"),
        Create("0F0000110F0F00", "03040202070403060105060202202203040202022D0704030601050602022022"),
        .. s_builtIn[7..10],
        Create("00000007070701", "0B022F0F022F19"),
        .. s_builtIn[11..18],
        Create("0000000D0D0D01", "0B022F0F022F19022013023A16"),
    ];

    /// <summary>
    /// Gets Excel's 19 built-in formats, by index, as Excel 1.00's <c>FRMT</c> 256 resource holds them. Files store
    /// only the index (spec §7).
    /// </summary>
    public static IReadOnlyList<ExcelNumberFormat> BuiltIn => s_builtIn;

    // The French 1.01's built-in formats, which ExcelLanguage.French holds.
    internal static IReadOnlyList<ExcelNumberFormat> FrenchBuiltIn => s_builtIn101;

    /// <summary>
    /// Reads the built-in formats from an application's <c>FRMT</c> 256 resource: the bodies' total length (a word) and
    /// the number of formats (a byte), the bodies one after another, then for each format its body's length (a byte)
    /// and its descriptor, and a byte that pads the resource to an even length.
    /// </summary>
    internal static ExcelNumberFormat[] ReadBuiltInResource(ReadOnlySpan<byte> data)
    {
        const int header = 3;
        if (data.Length < header)
        {
            throw new ExcelFormatException("A FRMT resource is at least three bytes long.");
        }

        int size = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(data);
        int count = data[2];
        int entries = data.Length - header - size;
        if (count == 0 || entries < count * 2 || (entries - entries % 2) % count != 0)
        {
            throw new ExcelFormatException("A FRMT resource's formats do not fit its length.");
        }

        int entry = (entries - entries % 2) / count;
        var bodies = data.Slice(header, size);
        var table = data[(header + size)..];
        var formats = new ExcelNumberFormat[count];
        int start = 0;
        for (int i = 0; i < count; i++)
        {
            var record = table.Slice(i * entry, entry);
            int length = record[0];
            if (start + length > size)
            {
                throw new ExcelFormatException("A FRMT resource's bodies run past their length.");
            }

            formats[i] = new ExcelNumberFormat(record[1..].ToArray(), bodies.Slice(start, length).ToArray());
            start += length;
        }

        return formats;
    }

    /// <summary>
    /// Compiles format text, such as <c>#,##0.00;(#,##0.00)</c>, as the given release's Format Number command does
    /// (spec §7). Releases before 1.5 follow Excel 1.00's compiler and give the three-section form of a version-17
    /// file; <see cref="ExcelVersion.Excel150"/> follows Excel 1.5's, which adds text sections, <c>@</c>, colours
    /// and scaling commas, and gives the four-section form of a version-18 file. Letters, quotes and separators are
    /// the language's: the US ones when none is given.
    /// </summary>
    /// <exception cref="FormatException">The text is not a format the release accepts.</exception>
    /// <param name="text">The format text.</param>
    /// <param name="version">The release whose compiler to follow.</param>
    /// <param name="language">The language whose General word and letters the text uses; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public static ExcelNumberFormat Parse(string text, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
        => Parse(text, version, language ?? ExcelLanguage.For(version), textSection: version >= ExcelVersion.Excel150);

    /// <summary>
    /// Compiles format text for a document of the given format version: as <see cref="Parse(string, ExcelVersion, ExcelLanguage?)"/>, but in a version-17
    /// file Excel 1.5's formats keep only their first three sections, as its Save does (spec §7).
    /// </summary>
    internal static ExcelNumberFormat Parse(string text, ExcelVersion version, ExcelLanguage language, bool textSection)
        => NumberFormatCompiler.Compile(text, version, language, textSection && version >= ExcelVersion.Excel150);

    /// <summary>
    /// Gets whether only Excel 1.5 can read the format, so a document holding it must be saved as version 18 (spec
    /// §2.1): it uses <c>@</c> or a colour, scales by trailing commas, or has a text section of its own.
    /// </summary>
    public bool RequiresVersion18
    {
        get
        {
            if (SectionCount == 4 && HasOwnTextSection())
            {
                return true;
            }

            for (int s = 0; s < SectionCount; s++)
            {
                foreach (var token in Tokens((ExcelNumberFormatSection)s))
                {
                    if (token.Code is 0x23 or 0x24 || (token.Code is 0x03 or 0x1C && token.Operands.Length == 3 && HeaderExtra(token.Operands) < 0))
                    {
                        return true;
                    }
                }
            }

            return false;
        }
    }

    /// <summary>Gets the number of sections: 3, or 4 with Excel 1.5's text section.</summary>
    public int SectionCount => Descriptor.Length == 9 ? 4 : 3;

    /// <summary>
    /// Gets the format in the form a file of the other format version stores (spec §7): with Excel 1.5's text slot
    /// for version 18, where a format without a text section gets General (<c>01</c>) there, or the first three slots
    /// for version 17, as Excel 1.5's Save keeps them.
    /// </summary>
    internal ExcelNumberFormat ForSlotCount(int slots)
    {
        if (slots == SectionCount)
        {
            return this;
        }

        if (slots == 3)
        {
            byte[] three = [Descriptor[0], Descriptor[1], Descriptor[2], Descriptor[4], Descriptor[5], Descriptor[6], Descriptor[8]];
            int length = 0;
            for (int i = 0; i < 3; i++)
            {
                length = Math.Max(length, three[i] + three[3 + i]);
            }

            return new ExcelNumberFormat(three, Body.AsSpan(0, length).ToArray());
        }

        // A positive section that is only General doubles as the text section; otherwise General is appended.
        var positive = GetSection(ExcelNumberFormatSection.Positive);
        bool shared = positive.Length == 1 && positive[0] == 0x01;
        byte textOffset = shared ? Descriptor[2] : checked((byte)Body.Length);
        byte[] four = [Descriptor[0], Descriptor[1], Descriptor[2], textOffset, Descriptor[3], Descriptor[4], Descriptor[5], 1, Descriptor[6]];
        return new ExcelNumberFormat(four, shared ? Body : [.. Body, 0x01]);
    }

    /// <summary>Gets whether the format has a single section: every slot is the same bytes at offset 0.</summary>
    public bool IsSingleSection => Descriptor[^1] != 0;

    // Whether the positive section has any date or time token: Excel 1.5's formula bar shows a number in such a format
    // as a date or time (`Formula Gaps`: h:mm:ss gives 12:00:30 PM).
    internal bool ShowsDateOrTime
    {
        get
        {
            foreach (var token in Tokens(ExcelNumberFormatSection.Positive))
            {
                if (IsDateToken(token))
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>
    /// Gets whether the format shows a date: its positive section has a day, month or year token. Hours, minutes,
    /// seconds and AM/PM do not count, as in Excel's own test (<c>07.18</c> in 1.00; docs/Display.md).
    /// </summary>
    public bool IsDate
    {
        get
        {
            foreach (var token in Tokens(ExcelNumberFormatSection.Positive))
            {
                if (token.Code is (>= 0x0B and <= 0x12) or 0x19 or 0x1A)
                {
                    return true;
                }
            }

            return false;
        }
    }

    /// <summary>Gets the tokens of one section, or an empty span for a text section the format does not have.</summary>
    public ReadOnlySpan<byte> GetSection(ExcelNumberFormatSection section)
    {
        int count = SectionCount;
        int index = (int)section;
        if (index >= count)
        {
            return [];
        }

        return Body.AsSpan(Descriptor[index], Descriptor[count + index]);
    }

    /// <summary>
    /// Gets the format as text, the way Excel's Format Number dialog shows it (spec §7): the positive section, then
    /// the negative, zero and text sections, separated by <c>;</c>, leaving out those that repeat the positive one.
    /// </summary>
    /// <param name="version">
    /// The release whose rule to follow. Excel 1.00 to 1.06 (<c>07.16</c> in 1.00) write the negative section unless
    /// the format is single-section, and leave out a zero section with the positive section's offset and length,
    /// even an empty one: <c>;;</c> comes back as <c>;</c>. Excel 1.5 (<c>0d.19</c>) leaves out a negative or zero
    /// section that repeats a non-empty positive one, and writes <c>;;</c> back as it is. A format with Excel 1.5's
    /// text section always follows 1.5, and one with only a text section, such as <c>@</c>, is written as that alone.
    /// </param>
    /// <param name="language">The language whose General word and letters to write; null for the release's own
    /// (<see cref="ExcelLanguage.For"/>).</param>
    public string ToText(ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
        => ToText(version, language ?? ExcelLanguage.For(version), export: false);

    // Excel 1.5's export form (the SYLK writer sets g3100 through 79.14) escapes every literal character and quotes
    // the currency symbol: "$"#,##0\ ;\("$"#,##0\).
    internal string ToText(ExcelVersion version, ExcelLanguage language, bool export)
    {
        var text = new StringBuilder();
        int count = SectionCount;
        int Offset(ExcelNumberFormatSection s) => Descriptor[(int)s];
        int Length(ExcelNumberFormatSection s) => Descriptor[count + (int)s];
        bool SameBytes(ExcelNumberFormatSection s)
            => Offset(s) == Offset(ExcelNumberFormatSection.Positive) && Length(s) == Length(ExcelNumberFormatSection.Positive);

        // Excel 1.5 writes a format whose text section comes before the General its compiler appended (@ alone,
        // or "pre"@"post") as the text section alone (0d.19).
        if (count == 4 && HasOwnTextSection() && Offset(ExcelNumberFormatSection.Text) < Offset(ExcelNumberFormatSection.Positive))
        {
            AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Text), export);
            return text.ToString();
        }

        AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Positive), export);
        if (version < ExcelVersion.Excel150 && count == 3)
        {
            if (!IsSingleSection)
            {
                text.Append(';');
                AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Negative), export);
                if (!SameBytes(ExcelNumberFormatSection.Zero))
                {
                    text.Append(';');
                    AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Zero), export);
                }
            }

            return text.ToString();
        }

        bool SameAsPositive(ExcelNumberFormatSection s) => SameBytes(s) && Length(s) != 0;
        if (!SameAsPositive(ExcelNumberFormatSection.Negative))
        {
            text.Append(';');
            AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Negative), export);
            if (!SameAsPositive(ExcelNumberFormatSection.Zero))
            {
                text.Append(';');
                AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Zero), export);
            }
        }

        if (count == 4 && HasOwnTextSection())
        {
            text.Append(';');
            AppendSectionText(text, language, GetSection(ExcelNumberFormatSection.Text), export);
        }

        return text.ToString();
    }

    /// <summary>
    /// Formats a number with this format, with the decimal point, thousands separator, currency symbol and month and day
    /// names of <paramref name="language"/>'s System (<see cref="ExcelLanguage.International"/>; the United States'
    /// when null).
    /// </summary>
    public string Format(double value, ExcelLanguage? language = null) => Format(value, null, TextMeasure.Characters, SystemOf(language));

    /// <summary>
    /// Formats a number as Excel shows it in a column with room for <paramref name="width"/> characters (docs/Display.md,
    /// <c>19.0d</c> and <c>19.0e</c> in Excel 1.00): General gets the characters the rest of the text leaves, a fill
    /// repeats into the room left, and text that does not fit becomes a row of <c>#</c>. Excel measures in pixels;
    /// this counts every character as one digit width, an approximation. For the pixel-exact result use
    /// <see cref="ExcelValueFormatter.FormatCell(ExcelCell, ExcelDocument, int, ExcelVersion, ExcelLanguage?)"/> (docs/Display.md).
    /// </summary>
    public string Format(double value, int width, ExcelLanguage? language = null) => Format(value, width, TextMeasure.Characters, SystemOf(language));

    /// <summary>
    /// Formats a number with this format into <paramref name="destination"/>, as <see cref="Format(double, ExcelLanguage?)"/> does,
    /// without allocating.
    /// </summary>
    /// <returns>False if the text does not fit in <paramref name="destination"/>.</returns>
    public bool TryFormat(double value, Span<char> destination, out int charsWritten, ExcelLanguage? language = null)
    {
        var text = new TextBuffer(stackalloc char[128]);
        try
        {
            Format(value, null, TextMeasure.Characters, SystemOf(language), ref text, out _);
            return text.TryCopyTo(destination, out charsWritten);
        }
        finally
        {
            text.Dispose();
        }
    }

    // Formats into a room of `width` units of `measure`: characters, or pixels of the sheet's font (19.0d, 19.0e).
    internal string Format(double value, int? width, TextMeasure measure, ExcelInternational system) => Format(value, width, measure, system, out _);

    private static ExcelInternational SystemOf(ExcelLanguage? language) => language?.International ?? ExcelInternational.UnitedStates;

    // The same, with where the text after a fill starts (-1 without one): Excel draws that part on its own, against
    // the right of the room (19.08; docs/Display.md).
    internal string Format(double value, int? width, TextMeasure measure, ExcelInternational system, out int tail)
    {
        var text = new TextBuffer(stackalloc char[128]);
        try
        {
            Format(value, width, measure, system, ref text, out tail);
            return text.ToString();
        }
        finally
        {
            text.Dispose();
        }
    }

    internal void Format(double value, int? width, TextMeasure measure, ExcelInternational system, ref TextBuffer text, out int tail)
        => TryFormat(value, width, measure, system, ref text, out tail);

    /// <summary>
    /// Formats a number as the TEXT function does (<c>43.00</c> in 1.00): false, for #VALUE!, where the section a
    /// value takes is a date Excel cannot show or the result passes 255 characters.
    /// </summary>
    internal bool TryFormatForText(double value, ExcelInternational system, out string result)
    {
        var text = new TextBuffer(stackalloc char[256]);
        try
        {
            bool shown = TryFormat(value, null, TextMeasure.Characters, system, ref text, out _) && text.Length <= 255;
            result = shown ? text.ToString() : string.Empty;
            return shown;
        }
        finally
        {
            text.Dispose();
        }
    }

    // Formats a number; false where its section is a date Excel cannot show, which a cell shows as #s and TEXT as
    // #VALUE!.
    private bool TryFormat(double value, int? width, TextMeasure measure, ExcelInternational system, ref TextBuffer text, out int tail)
    {
        tail = -1;
        if (width <= 0)
        {
            return true;
        }

        int start = text.Length;

        // Excel never makes an infinity or a NaN, but one in a file shows in General as the number its decimal
        // conversion makes of it (spec §12.1), and as a row of # in any other format (`NaN Wide`, Excel 1.00).
        if (!double.IsFinite(value))
        {
            if (GetSection(ExcelNumberFormatSection.Positive) is [0x01])
            {
                text.Append(GeneralMark);
                Resolve(ref text, start, value, width, measure, system, out tail);
            }
            else if (width is { } room)
            {
                AppendHashes(ref text, room, measure);
            }
            else
            {
                AppendGeneral(ref text, value, 20, system.DecimalSeparator);
            }

            return true;
        }

        var section = SectionFor(value, out double magnitude);
        if (!FormatSection(Tokens(section), magnitude, system, ref text))
        {
            // A date Excel cannot show: TEXT gives #VALUE!, and a cell a row of #.
            text.Remove(start, text.Length - start);
            if (width is { } columns)
            {
                AppendHashes(ref text, columns, measure);
            }
            else
            {
                AppendGeneral(ref text, value, 20, system.DecimalSeparator);
            }

            return false;
        }

        // A single-section format shows a negative number as a minus sign and the format of its magnitude, dates
        // included: -1234.567 in m/d/yy is -5/19/07. The sign comes first even when the section shows nothing:
        // TEXT(-1,"") is "-" (19.0d in 1.00).
        if (value < 0 && section == ExcelNumberFormatSection.Positive)
        {
            text.Insert(start, "-");
        }

        Resolve(ref text, start, magnitude, width, measure, system, out tail);
        return true;
    }

    // Excel picks the section by sign, and uses the zero section for a value that rounds to zero in the section it
    // would otherwise use: 0.001234 in 0.0" N";0.0" S";0 shows 0.
    private ExcelNumberFormatSection SectionFor(double value, out double magnitude)
    {
        var section = value > 0 ? ExcelNumberFormatSection.Positive
            : value < 0 && !IsSingleSection ? ExcelNumberFormatSection.Negative
            : value < 0 ? ExcelNumberFormatSection.Positive
            : ExcelNumberFormatSection.Zero;
        magnitude = Math.Abs(value);
        if (section != ExcelNumberFormatSection.Zero && RoundsToZero(Tokens(section), magnitude))
        {
            section = ExcelNumberFormatSection.Zero;
            magnitude = 0;
        }

        return section;
    }

    /// <summary>
    /// Gets the colour Excel 1.5 shows a number in with this format: the colour (<c>[red]</c>) of the section the
    /// number takes, or null for a section without one (spec §7).
    /// </summary>
    public ExcelColor? GetColor(double value) => double.IsFinite(value) ? SectionColor(SectionFor(value, out _)) : null;

    /// <summary>
    /// Gets the colour Excel 1.5 shows text in with this format: the colour of its own text section, or null where it
    /// has none or the section has no colour.
    /// </summary>
    public ExcelColor? GetTextColor() => SectionCount == 4 && HasOwnTextSection() ? SectionColor(ExcelNumberFormatSection.Text) : null;

    private ExcelColor? SectionColor(ExcelNumberFormatSection section)
    {
        foreach (var token in Tokens(section))
        {
            if (token.Code == ColorToken && token.Operands is [var colour])
            {
                return (ExcelColor)colour;
            }
        }

        return null;
    }

    // The header that starts a number section, and where its count of decimal places is: two more for each percent sign, and
    // three fewer for each of Excel 1.5's trailing commas (spec §7).
    private const byte NumberHeader = 0x03;
    private const int HeaderPlacesOffset = 3;

    /// <summary>
    /// Rounds a number as Excel does with precision as displayed (docs/Calculation.md, "Precision as displayed"): to 14
    /// significant digits, and then, half away from zero, to the decimal places the section for its sign shows. A
    /// section that is General, scientific, a date or only text rounds to the 14 digits alone, and so does one scaled by
    /// trailing commas to fewer than no places, such as <c>#,##0,</c>.
    /// </summary>
    /// <returns>The rounded number, 0 without a sign for one that rounds to 0; an infinity or a NaN as it is.</returns>
    public double RoundAsDisplayed(double value)
    {
        if (!double.IsFinite(value))
        {
            return value;
        }

        if (value == 0)
        {
            return 0;
        }

        Span<char> digits = stackalloc char[ExcelDecimal.MaxDigits];
        int count = ExcelValueFormatter.Num2Str(Math.Abs(value), digits, out int exponent);
        var section = GetSection(value < 0 ? ExcelNumberFormatSection.Negative : ExcelNumberFormatSection.Positive);
        if (section.Length > HeaderPlacesOffset && section[0] == NumberHeader)
        {
            // The value is 0.digits × 10^exponent, so this many of the digits stay. Excel reads the places as unsigned, so
            // a negative count leaves every digit (`Precision Grid 1.5`).
            int kept = section[HeaderPlacesOffset] + exponent;
            if (kept < count)
            {
                count = RoundDigits(digits, kept, ref exponent);
            }
        }

        Span<byte> shown = stackalloc byte[ExcelDecimal.MaxDigits];
        for (int i = 0; i < count; i++)
        {
            shown[i] = (byte)(digits[i] - '0');
        }

        double rounded = ExcelDecimal.ToDouble(shown[..count], exponent);
        return value < 0 && rounded != 0 ? -rounded : rounded;
    }

    // Rounds decimal digits half up to the first `kept` and returns how many are left without trailing zeros (11.0c in
    // 1.00): none for a number that rounds to 0, and a 1 one place up when a carry runs off the front.
    private static int RoundDigits(Span<char> digits, int kept, ref int exponent)
    {
        if (kept < 0)
        {
            return 0;
        }

        bool up = digits[kept] >= '5';
        int count = kept;
        if (up)
        {
            while (count > 0 && digits[count - 1] == '9')
            {
                count--;
            }

            if (count == 0)
            {
                digits[0] = '1';
                exponent++;
                return 1;
            }

            digits[count - 1]++;
            return count;
        }

        while (count > 0 && digits[count - 1] == '0')
        {
            count--;
        }

        return count;
    }

    // Excel 1.5's colour token: [name], its operand the colour's number (spec §7).
    private const byte ColorToken = 0x24;

    // Stand-ins for a General token and a fill, resolved once the rest of the text is known.
    private const char GeneralMark = '\uE000';
    private const char FillMark = '\uE001';

    // Puts General's digits and the fill into the text from `start`, and turns it into #s if it does not fit.
    private static void Resolve(ref TextBuffer text, int start, double magnitude, int? width, TextMeasure measure, ExcelInternational system, out int tail)
    {
        tail = -1;
        var shown = text.AsSpan()[start..];
        int fill = shown.IndexOf(FillMark);
        char fillChar = fill >= 0 && fill + 1 < shown.Length ? shown[fill + 1] : ' ';
        if (fill >= 0)
        {
            text.Remove(start + fill, Math.Min(2, shown.Length - fill));
        }

        shown = text.AsSpan()[start..];
        int general = shown.IndexOf(GeneralMark);
        if (general >= 0)
        {
            // General gets the room the rest of the text leaves, in digit widths (19.0d).
            int left = 20;
            if (width is { } columns)
            {
                int rest = measure.Width(shown[..general]) + measure.Width(shown[(general + 1)..]);
                left = Math.Max(0, (columns - rest) / measure.DigitWidth);
            }

            text.Remove(start + general, 1);
            int at = start + general;
            var digits = new TextBuffer(stackalloc char[64]);
            try
            {
                AppendGeneral(ref digits, magnitude, left, system.DecimalSeparator);
                text.Insert(at, digits.AsSpan());
                if (fill > general)
                {
                    fill += digits.Length - 1;
                }
            }
            finally
            {
                digits.Dispose();
            }
        }

        if (width is not { } room)
        {
            return;
        }

        if (fill >= 0)
        {
            // The fill repeats into what is left, less a pixel, up to 255 characters in all (19.0d).
            shown = text.AsSpan()[start..];
            int count = (room - 1 - measure.Width(shown)) / Math.Max(1, measure.Width(fillChar));
            count = Math.Clamp(count, 0, Math.Max(0, 255 - shown.Length));
            Span<char> repeated = stackalloc char[255];
            repeated = repeated[..count];
            repeated.Fill(fillChar);
            text.Insert(start + Math.Min(fill, shown.Length), repeated);
            // Excel splits the text there only when something comes before it (19.08 tests for 0).
            tail = Math.Min(fill, shown.Length) + count;
            if (tail == 0)
            {
                tail = -1;
            }
        }

        // Text wider than the room shows as #s (19.0e).
        if (measure.FitWidth(text.AsSpan()[start..]) > room)
        {
            text.Remove(start, text.Length - start);
            AppendHashes(ref text, room, measure);
            tail = -1;
        }
    }

    // General with room for `width` characters, written into the text.
    private static void AppendGeneral(ref TextBuffer text, double value, int width, char decimalPoint)
    {
        int size = ExcelValueFormatter.GeneralSize(width);
        char[]? rented = size > 256 ? System.Buffers.ArrayPool<char>.Shared.Rent(size) : null;
        Span<char> buffer = rented ?? stackalloc char[256];
        try
        {
            text.Append(buffer[..ExcelValueFormatter.FormatGeneral(value, width, buffer, decimalPoint)]);
        }
        finally
        {
            if (rented is not null)
            {
                System.Buffers.ArrayPool<char>.Shared.Return(rented);
            }
        }
    }

    // As many #s as fit in the room (19.0e).
    internal static string Hashes(int room, TextMeasure measure)
        => new('#', Math.Max(0, room / measure.HashWidth));

    private static void AppendHashes(ref TextBuffer text, int room, TextMeasure measure)
        => text.Append('#', Math.Max(0, room / measure.HashWidth));

    private static bool RoundsToZero(List<Token> tokens, double magnitude)
    {
        int header = tokens.FindIndex(t => t.Code == 0x03);
        if (header < 0 || tokens.Exists(IsDateToken))
        {
            return false;
        }

        byte[] h = tokens[header].Operands;
        int extra = HeaderExtra(h);
        Span<char> converted = stackalloc char[15];
        int length = ExcelValueFormatter.Num2Str(magnitude, converted, out int point);
        point += extra;
        Span<char> rounded = stackalloc char[15];
        return RoundDigits(converted[..length], point + h[1], rounded, ref point) == 0;
    }

    // A number header's c − b: two per % sign, or (Excel 1.5) minus three per trailing comma. Both are bytes and
    // Excel works the difference out in 8 bits, so a format with 128 decimal places or more (b = c = 0x80) has
    // none of either: Excel 1.00 compiles and shows it as plain decimals (`Many Decimals`).
    private static int HeaderExtra(ReadOnlySpan<byte> header) => (sbyte)(byte)(header[2] - header[1]);

    private static bool IsDateToken(Token token) => token.Code is (>= 0x0B and <= 0x1A) or 0x1F or 0x20 or 0x21;

    /// <summary>
    /// Formats text with this format: through Excel 1.5's text section when the format has one of its own (where
    /// <c>@</c> stands for the text), and otherwise as it is.
    /// </summary>
    public string Format(string value, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(value);
        var system = SystemOf(language);
        if (SectionCount < 4 || !HasOwnTextSection())
        {
            return value;
        }

        var text = new TextBuffer(stackalloc char[128]);
        try
        {
            foreach (var token in Tokens(ExcelNumberFormatSection.Text))
            {
                if (token.Code == 0x23)
                {
                    text.Append(value);
                }
                else
                {
                    AppendDisplayLiteral(ref text, token, system);
                }
            }

            return text.ToString();
        }
        finally
        {
            text.Dispose();
        }
    }

    // Excel 1.5's decompiler writes the text section when it is not General and is not the positive section's
    // bytes (0d.19 in 1.5).
    private bool HasOwnTextSection()
    {
        var textSection = GetSection(ExcelNumberFormatSection.Text);
        if (textSection.Length == 1 && textSection[0] == 0x01)
        {
            return false;
        }

        return Descriptor[(int)ExcelNumberFormatSection.Text] != Descriptor[(int)ExcelNumberFormatSection.Positive]
            || Descriptor[4 + (int)ExcelNumberFormatSection.Text] != Descriptor[4 + (int)ExcelNumberFormatSection.Positive]
            || textSection.Length == 0;
    }

    private static ExcelNumberFormat Create(string descriptor, string body)
        => new(Convert.FromHexString(descriptor), Convert.FromHexString(body));

    private readonly record struct Token(byte Code, byte[] Operands);

    // The tokens of each section, worked out on first use: formatting a value would otherwise tokenise its format
    // every time. A format's bytes are treated as fixed once it is made (a `with` gets a cache of its own).
    private List<Token>?[]? _tokens;

    private ExcelNumberFormat(ExcelNumberFormat original)
    {
        Descriptor = original.Descriptor;
        Body = original.Body;
    }

    // Built-in formats are shared by every document, so threads formatting at once may tokenise a section together:
    // each array is published with a compare-and-swap and never changed after, so they all keep the first.
    private List<Token> Tokens(ExcelNumberFormatSection section)
    {
        var cache = _tokens ?? (Interlocked.CompareExchange(ref _tokens, new List<Token>?[4], null) ?? _tokens!);
        ref var slot = ref cache[(int)section];
        if (slot is { } tokens)
        {
            return tokens;
        }

        tokens = Tokenize(GetSection(section));
        return Interlocked.CompareExchange(ref slot, tokens, null) ?? tokens;
    }

    private static List<Token> Tokenize(ReadOnlySpan<byte> section)
    {
        // A section has at most one token per byte, so one array of that size never grows.
        var tokens = new List<Token>(section.Length);
        int i = 0;
        while (i < section.Length)
        {
            byte code = section[i++];
            int length = code switch
            {
                0x02 or 0x04 or 0x06 or 0x0A or 0x1D or 0x1E or 0x24 => 1,
                0x03 or 0x1C => 3,
                0x09 => i < section.Length ? 1 + section[i] : 0,
                0x21 => i + 1 < section.Length ? 2 + section[i] + section[i + 1] : 0,
                _ => 0,
            };
            if (length > section.Length - i)
            {
                throw new ExcelFormatException($"Number-format token 0x{code:X2} runs past the end of its section.");
            }

            tokens.Add(new Token(code, section.Slice(i, length).ToArray()));
            i += length;
        }

        return tokens;
    }

    // Characters a literal can show without a backslash: those at positions 6–14 of Excel 1.5's format-character
    // string (spec §7).
    // A literal the format text leaves bare: one whose first place among the format characters is the thousands
    // separator's or one of the eight after it (the separators of times and dates, space, - + ( ) and the 14th), as
    // the format decompiler tests (07.17 in 1.01). With the American characters: , : / space - + ( ) and the point.
    private static bool IsUnescaped(char c, string characters)
        => characters.AsSpan(0, UnescapedEnd).IndexOf(c) is >= ExcelLanguage.FormatThousandsIndex and < UnescapedEnd;

    private const int UnescapedEnd = 14;

    private static void AppendSectionText(StringBuilder text, ExcelLanguage language, ReadOnlySpan<byte> section, bool export)
    {
        string characters = language.FormatCharacters;
        char thousandsSeparator = characters[ExcelLanguage.FormatThousandsIndex];
        var tokens = Tokenize(section);
        int integerLeft = 0;
        int digitsLeft = 0;
        int scale = 0;
        int percents = 0;
        bool thousands = false;
        bool afterPoint = false;
        // The compiler writes 07 where it meets the first comma: after whatever precedes the first digit run when
        // that run has the comma, and straight after the header when a later run has it. So 07 before a literal
        // that comes before the first run means the comma was in a later run (\#00+##,##0 is 03 07 02 23 06 02 …).
        int header = tokens.FindIndex(static t => t.Code is 0x03 or 0x1C);
        int firstRun = tokens.FindIndex(static t => t.Code is 0x04 or 0x06);
        int commaLeftOut = header >= 0 && header + 1 < tokens.Count && tokens[header + 1].Code == 0x07 && firstRun > header + 2
            ? firstRun : -1;
        bool commaPending = commaLeftOut >= 0;
        for (int t = 0; t < tokens.Count; t++)
        {
            var token = tokens[t];
            byte[] op = token.Operands;
            switch (token.Code)
            {
                case 0x01:
                    text.Append(language.General);
                    break;
                case 0x02 when op.Length == 1:
                    char c = (char)op[0];
                    bool beforeExponent = t + 1 < tokens.Count && tokens[t + 1].Code is 0x1D or 0x1E;
                    if (c == '%' && percents > 0)
                    {
                        percents--;
                    }
                    else if (!beforeExponent && (export || !IsUnescaped(c, characters)))
                    {
                        text.Append('\\');
                    }

                    text.Append(MacText.GetString([op[0]]));
                    break;
                case 0x03 or 0x1C when op.Length == 3:
                    integerLeft = op[0];
                    digitsLeft = op[0] + op[1];
                    int extra = HeaderExtra(op);
                    percents = extra > 0 ? extra / 2 : 0;
                    scale = extra < 0 ? -extra / 3 : 0;
                    thousands = false;
                    afterPoint = false;
                    break;
                case 0x04 or 0x06 when op.Length == 1:
                    char digit = token.Code == 0x04 ? '#' : '0';
                    int runStart = text.Length;
                    for (int n = 0; n < op[0]; n++)
                    {
                        text.Append(digit);
                        integerLeft--;
                        digitsLeft--;
                        if (!afterPoint && thousands && integerLeft > 0 && integerLeft % 3 == 0 && t != commaLeftOut)
                        {
                            text.Append(thousandsSeparator);
                            commaPending = false;
                        }
                    }

                    // The comma left out of the first run goes in the next integer run, after its first placeholder.
                    if (commaPending && t > commaLeftOut && !afterPoint)
                    {
                        text.Insert(runStart + 1, thousandsSeparator);
                        commaPending = false;
                    }

                    if (digitsLeft == 0)
                    {
                        for (; scale > 0; scale--)
                        {
                            text.Append(thousandsSeparator);
                        }
                    }

                    break;
                case 0x05:
                    text.Append(characters[ExcelLanguage.FormatDecimalIndex]);
                    afterPoint = true;
                    break;
                case 0x07:
                    thousands = true;
                    break;
                case 0x1D or 0x1E when op.Length == 1:
                    text.Append(token.Code == 0x1D ? '+' : '-');
                    integerLeft = op[0];
                    digitsLeft = op[0];
                    afterPoint = false;
                    thousands = false;
                    break;
                case 0x09 or 0x0A or 0x22 or 0x23 or 0x24 or 0x21:
                case >= 0x0B and <= 0x1A:
                case 0x1F or 0x20:
                    if (export && token.Code == 0x22)
                    {
                        text.Append("\"$\"");
                    }
                    else
                    {
                        AppendLiteral(text, token, language);
                    }

                    break;
            }
        }
    }

    private static void AppendLiteral(StringBuilder text, Token token, ExcelLanguage language)
    {
        byte[] op = token.Operands;
        switch (token.Code)
        {
            case 0x02 when op.Length == 1:
                text.Append(MacText.GetString([op[0]]));
                break;
            case 0x09 when op.Length >= 1:
                text.Append('"').Append(MacText.GetString(op.AsSpan(1))).Append('"');
                break;
            case 0x0A when op.Length == 1:
                text.Append('*').Append(MacText.GetString([op[0]]));
                break;
            case 0x22:
                text.Append(language.International.CurrencyWord);
                break;
            case 0x23:
                text.Append('@');
                break;
            case 0x24 when op.Length == 1:
                text.Append('[').Append(op[0] < ColorNames.Length ? ColorNames[op[0]] : op[0].ToString(CultureInfo.InvariantCulture)).Append(']');
                break;
            case 0x21 when op.Length >= 2 && op.Length >= 2 + op[0] + op[1]:
                text.Append(MacText.GetString(op.AsSpan(2, op[0]))).Append('/').Append(MacText.GetString(op.AsSpan(2 + op[0], op[1])));
                break;
            default:
                var (letter, count) = token.Code switch
                {
                    >= 0x0B and <= 0x0E => (language.DayLetter, token.Code - 0x0A),
                    >= 0x0F and <= 0x12 => ('m', token.Code - 0x0E),
                    0x13 or 0x1F => ('h', 1),
                    0x14 or 0x20 => ('h', 2),
                    0x15 or 0x16 => ('m', token.Code - 0x14),
                    0x17 or 0x18 => ('s', token.Code - 0x16),
                    0x19 => (language.YearLetter, 2),
                    0x1A => (language.YearLetter, 4),
                    _ => ('\0', 0),
                };
                text.Append(letter, count);
                break;
        }
    }

    // Formats a non-negative magnitude with one section into the text, or returns false for a date Excel cannot show.
    private static bool FormatSection(List<Token> tokens, double magnitude, ExcelInternational system, ref TextBuffer text)
    {
        if (tokens.Count == 0)
        {
            return true;
        }

        if (tokens.Exists(IsDateToken))
        {
            return FormatDate(tokens, magnitude, system, ref text);
        }

        int header = tokens.FindIndex(static t => t.Code is 0x03 or 0x1C);
        if (header < 0)
        {
            foreach (var token in tokens)
            {
                if (token.Code == 0x01)
                {
                    text.Append(GeneralMark);
                }
                else if (token.Code == 0x05)
                {
                    // A point with no digits to place still prints: TEXT(1234.5,2.5) is "2.5" in Excel 1.5 (`Calc Sweep`).
                    text.Append(system.DecimalSeparator);
                }
                else
                {
                    AppendDisplayLiteral(ref text, token, system);
                }
            }

            return true;
        }

        FormatNumber(tokens, header, magnitude, system, ref text);
        return true;
    }

    // Shows a number through its section's tokens one by one, as Excel 1.00's display routine does (19.0d, native
    // code; docs/Display.md). The number is a run of decimal digits with `point` of them before the decimal point
    // (negative for leading zeros after it); `positions` counts the integer placeholders still to come.
    //   * Integer runs: placeholders beyond the digits still to show give 0 (for 0) or nothing (for #); the run
    //     that reaches the digits shows every digit that does not fit in the placeholders after it.
    //   * A point shows any integer digits no run took, then '.'; a second '.' only prints.
    //   * Decimal runs: leading zeros, then the digits that are left, then 0s for the rest of a 0 run only.
    //   * An exponent sign starts over with the exponent's digits as an integer of `n` positions (its operand).
    //   * A comma turns on separators for the integer digits after it; a header or an exponent turns them off.
    private static void FormatNumber(List<Token> tokens, int header, double magnitude, ExcelInternational system, ref TextBuffer text)
    {
        _ = header;
        Span<char> converted = stackalloc char[15];
        Span<char> digits = stackalloc char[16];
        int count = 0, next = 0, point = 0, positions = 0, exponent = 0;
        bool afterPoint = false, thousands = false;
        foreach (var token in tokens)
        {
            switch (token.Code)
            {
                case 0x03 when token.Operands.Length == 3:
                {
                    // The digits rounded half up to the decimal places, the point moved two places per percent sign
                    // (or back three per scaling comma in 1.5).
                    byte[] h = token.Operands;
                    int length = ExcelValueFormatter.Num2Str(magnitude, converted, out point);
                    point += HeaderExtra(h);
                    count = length == 0 ? 0 : RoundDigits(converted[..length], point + h[1], digits, ref point);
                    if (count == 0)
                    {
                        point = 0;
                    }

                    next = 0;
                    positions = h[0];
                    afterPoint = thousands = false;
                    break;
                }

                case 0x1C when token.Operands.Length == 3:
                {
                    // Scientific: as many integer digits as there are integer placeholders, the digits rounded to
                    // those and the decimal places and without trailing zeros. Percent signs do not move the point.
                    byte[] h = token.Operands;
                    int integers = h[0];
                    int length = ExcelValueFormatter.Num2Str(magnitude, converted, out point);
                    count = 0;
                    if (length == 0)
                    {
                        point = integers;
                    }
                    else
                    {
                        count = RoundDigits(converted[..length], integers + h[1], digits, ref point);
                        while (count > 0 && digits[count - 1] == '0')
                        {
                            count--;
                        }
                    }

                    exponent = point - integers;
                    point = positions = integers;
                    next = 0;
                    afterPoint = thousands = false;
                    break;
                }

                case 0x04 or 0x06 when token.Operands.Length == 1:
                {
                    int run = token.Operands[0];
                    bool zeros = token.Code == 0x06;
                    if (afterPoint)
                    {
                        if (point < 0)
                        {
                            int leading = Math.Min(-point, run);
                            text.Append('0', leading);
                            point += leading;
                            run -= leading;
                        }

                        int shown = Math.Min(count - next, run);
                        text.Append(digits.Slice(next, shown));
                        next += shown;
                        run -= shown;
                        if (zeros)
                        {
                            text.Append('0', run);
                        }

                        break;
                    }

                    int spare = positions - point;
                    if (spare > 0)
                    {
                        int empty = Math.Min(spare, run);
                        run -= empty;
                        for (int i = 0; i < empty; i++)
                        {
                            positions--;
                            if (zeros)
                            {
                                text.Append('0');
                                AppendSeparator(ref text, positions, thousands, system);
                            }
                        }
                    }
                    else
                    {
                        run -= spare;
                        positions = point;
                    }

                    AppendIntegerDigits(ref text, run, digits[..count], ref next, ref point, ref positions, thousands, system);
                    break;
                }

                case 0x05:
                    if (point > 0)
                    {
                        positions = point;
                        AppendIntegerDigits(ref text, point, digits[..count], ref next, ref point, ref positions, thousands, system);
                    }

                    afterPoint = true;
                    text.Append(system.DecimalSeparator);
                    break;
                case 0x07:
                    thousands = true;
                    break;
                case 0x1D or 0x1E when token.Operands.Length == 1:
                {
                    if (exponent < 0)
                    {
                        text.Append('-');
                    }
                    else if (token.Code == 0x1D)
                    {
                        text.Append('+');
                    }

                    Math.Abs(exponent).TryFormat(digits, out count, default, CultureInfo.InvariantCulture);
                    next = 0;
                    point = count;
                    positions = token.Operands[0];
                    afterPoint = thousands = false;
                    break;
                }

                default:
                    AppendDisplayLiteral(ref text, token, system);
                    break;
            }
        }
    }

    // Shows the next `run` integer digits (0 once they run out), with a separator before every third position from
    // the right while separators are on.
    private static void AppendIntegerDigits(ref TextBuffer text, int run, scoped ReadOnlySpan<char> digits, ref int next, ref int point, ref int positions, bool thousands, ExcelInternational system)
    {
        for (int i = 0; i < run; i++)
        {
            text.Append(next < digits.Length ? digits[next++] : '0');
            point--;
            positions--;
            AppendSeparator(ref text, positions, thousands, system);
        }
    }

    private static void AppendSeparator(ref TextBuffer text, int positions, bool thousands, ExcelInternational system)
    {
        if (thousands && positions > 0 && positions % 3 == 0)
        {
            text.Append(system.ThousandsSeparator);
        }
    }

    // Rounds the digits of 0.digits × 10^point half up to the first `keep` of them, moving the point when a carry
    // adds a digit (0.999 to 0.1 × 10^(point + 1)). Returns how many digits are left: 0 when the value rounds to 0.
    private static int RoundDigits(ReadOnlySpan<char> digits, int keep, Span<char> result, ref int point)
    {
        if (keep >= digits.Length)
        {
            digits.CopyTo(result);
            return digits.Length;
        }

        if (keep < 0 || (keep == 0 && digits[0] < '5'))
        {
            return 0;
        }

        digits[..keep].CopyTo(result);
        if (digits[keep] < '5')
        {
            return keep;
        }

        for (int i = keep - 1; i >= 0; i--)
        {
            if (result[i] != '9')
            {
                result[i]++;
                return i + 1;
            }
        }

        result[0] = '1';
        point++;
        return 1;
    }

    // A token as it shows in a formatted value: strings without their quotes, and fills (which need a column
    // width) and colours as nothing.
    private static void AppendDisplayLiteral(ref TextBuffer text, Token token, ExcelInternational system)
    {
        byte[] op = token.Operands;
        switch (token.Code)
        {
            case 0x02 when op.Length == 1:
                text.Append(MacText.GetChar(op[0]));
                break;
            case 0x09 when op.Length >= 1:
                text.AppendMacRoman(op.AsSpan(1), escapeQuotes: false);
                break;
            case 0x22:
                // The System's currency symbol from Excel 1.01, without a space before or after it (1.00: always $).
                text.Append(system.CurrencyWord);
                break;
            case 0x0A when op.Length == 1:
                text.Append(FillMark);
                text.Append(MacText.GetChar(op[0]));
                break;
        }
    }

    private static ReadOnlySpan<char> Abbreviated(string name) => name.AsSpan(0, Math.Min(name.Length, AbbreviationLength));

    private const int AbbreviationLength = 3;

    // Excel converts the serial to seconds since 1904, rounded, and gives up past the Macintosh clock's last second,
    // 2^32 - 1 (6 February 2040, serial 49710.27): TEXT gives #VALUE! there (Excel 1.00, "Dates" run).
    private static bool FormatDate(List<Token> tokens, double serial, ExcelInternational system, ref TextBuffer text)
    {
        double seconds = Math.Round(serial * 86400, MidpointRounding.AwayFromZero);
        if (seconds > uint.MaxValue)
        {
            return false;
        }

        var date = new DateTime(1904, 1, 1).AddSeconds(seconds);
        int hour12 = date.Hour % 12 == 0 ? 12 : date.Hour % 12;
        foreach (var token in tokens)
        {
            switch (token.Code)
            {
                case 0x0B: text.AppendFormatted(date.Day, default); break;
                case 0x0C: text.AppendFormatted(date.Day, "00"); break;
                // Names come from the System: the whole name, or its first three letters (whatever its abbreviation
                // length says).
                case 0x0D: text.Append(Abbreviated(system.DayNames[(int)date.DayOfWeek])); break;
                case 0x0E: text.Append(system.DayNames[(int)date.DayOfWeek]); break;
                case 0x0F: text.AppendFormatted(date.Month, default); break;
                case 0x10: text.AppendFormatted(date.Month, "00"); break;
                case 0x11: text.Append(Abbreviated(system.MonthNames[date.Month - 1])); break;
                case 0x12: text.Append(system.MonthNames[date.Month - 1]); break;
                // 13 and 14 are 24-hour even beside AM/PM: the compiler makes only the hour just before an AM/PM a
                // 12-hour 1F or 20 (07.09 in 1.00), so h:mm h:mm A/P shows 1 as 0:00 12:00 A.
                case 0x13: text.AppendFormatted(date.Hour, default); break;
                case 0x14: text.AppendFormatted(date.Hour, "00"); break;
                case 0x1F: text.AppendFormatted(hour12, default); break;
                case 0x20: text.AppendFormatted(hour12, "00"); break;
                case 0x15: text.AppendFormatted(date.Minute, default); break;
                case 0x16: text.AppendFormatted(date.Minute, "00"); break;
                case 0x17: text.AppendFormatted(date.Second, default); break;
                case 0x18: text.AppendFormatted(date.Second, "00"); break;
                case 0x19: text.AppendFormatted(date.Year % 100, "00"); break;
                case 0x1A: text.AppendFormatted(date.Year, default); break;
                // A decimal point among a date's parts shows as itself: d.m.yy on a System whose decimal point is a
                // point (`Intl Probe`).
                case 0x05: text.Append(system.DecimalSeparator); break;
                case 0x21 when token.Operands.Length >= 2:
                    byte[] op = token.Operands;
                    text.AppendMacRoman(date.Hour < 12 ? op.AsSpan(2, op[0]) : op.AsSpan(2 + op[0], op[1]), escapeQuotes: false);
                    break;
                default:
                    AppendDisplayLiteral(ref text, token, system);
                    break;
            }
        }

        return true;
    }
}
