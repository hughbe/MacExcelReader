using System.Buffers.Binary;
using System.Globalization;
using MacExcelReader.Internal;

namespace MacExcelReader.Charts;

/// <summary>
/// A series record (spec §16.9): a copy of the plotted data together with its references.
/// </summary>
public sealed class ChartSeries
{
    /// <summary>The size of the series header.</summary>
    public const int HeaderSize = 98;

    /// <summary>
    /// Creates a series from a raw header.
    /// </summary>
    public ChartSeries(byte[] header)
    {
        ArgumentNullException.ThrowIfNull(header);
        if (header.Length != HeaderSize)
        {
            throw new ArgumentException($"A series header is {HeaderSize} bytes.", nameof(header));
        }

        Data = header;
    }

    /// <summary>
    /// Creates a numeric series as Excel writes one: its values, and where they come from. Excel 1.x plots only data
    /// from a document, so a series names its source document and the references to the values and, optionally, the
    /// categories on it, in R1C1 form without a leading "=" (spec §16.9).
    /// </summary>
    /// <param name="name">The series name.</param>
    /// <param name="values">The values, which the chart file keeps a copy of.</param>
    /// <param name="document">The source document, such as "Sales".</param>
    /// <param name="valuesReference">The values' reference on that document, such as "R2C1:R2C3".</param>
    /// <param name="categoriesReference">The categories' reference, or null for none (categories are 1, 2, 3…).</param>
    /// <param name="categories">The category values, or null for 1, 2, 3….</param>
    public static ChartSeries Create(string name, IEnumerable<double> values, string document, string valuesReference, string? categoriesReference = null, IEnumerable<double>? categories = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(document);
        ArgumentException.ThrowIfNullOrEmpty(valuesReference);
        var header = new byte[HeaderSize];
        // Series type 1 (numbers), bits 11 and 7, and bit 10: in the first list, the main chart's. Without bit 10
        // Excel 1.00 draws nothing of the chart (spec §16.9).
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(0), 0x2C80);
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(2), 0x4000 | (2 << 10) | 0x10);
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(4), 0x4000 | (2 << 10));
        header[6] = header[7] = 10;
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(8), 60);
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(10), 60);
        // Bits 15–14: 3, a reference held as formula text; 2, literal text (an empty categories reference).
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(14), categoriesReference is null ? (ushort)0x8000 : (ushort)0xC000);
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(16), 0xC000);
        for (int i = 0; i < 4; i++)
        {
            MicrosoftDecimal.FromDouble(1).WriteTo(header.AsSpan(26 + 8 * i));
        }

        header[65] = header[66] = 1;
        for (int i = 0; i < 11; i++)
        {
            BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(68 + 2 * i), 2);
        }

        // Excel writes each label as the series name and "." (spec §16.9).
        var series = new ChartSeries(header)
        {
            Name = name,
            FirstLabel = name + ".",
            SecondLabel = name + ".",
            SourceDocument = document,
            CategoriesReference = categoriesReference ?? string.Empty,
            ValuesReference = valuesReference,
        };
        series.Values.AddRange(values.Select(MicrosoftDecimal.FromDouble));
        var x = categories?.ToList() ?? Enumerable.Range(1, series.Values.Count).Select(i => (double)i).ToList();
        series.CategoryValues.AddRange(x.Select(MicrosoftDecimal.FromDouble));
        return series;
    }

    /// <summary>Gets the raw 98-byte header.</summary>
    internal byte[] Data { get; }

    // The number of points as stored, twice, in header words 60 and 62.
    internal int StoredPointCount => BinaryPrimitives.ReadUInt16BigEndian(Data.AsSpan(60));

    // The header to save, with the number of points the series now has.
    internal byte[] HeaderWithPointCount(ushort count)
    {
        var header = (byte[])Data.Clone();
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(60), count);
        BinaryPrimitives.WriteUInt16BigEndian(header.AsSpan(62), count);
        return header;
    }

    /// <summary>Gets the series header's bytes, read-only; its fields are the properties below.</summary>
    public ReadOnlySpan<byte> Header => Data;

    /// <summary>Gets or sets the series type: what its categories are (bits 15–13 of header word 0, spec §16.9).</summary>
    public ChartSeriesType SeriesType
    {
        get => (ChartSeriesType)(Data[0] >> 5);
        set => Data[0] = (byte)((Data[0] & 0x1F) | (((int)value & 7) << 5));
    }

    /// <summary>Gets or sets how the categories' reference is held (bits 15–14 of header word 14, spec §16.9).</summary>
    public ChartReferenceKind CategoriesHeldAs { get => (ChartReferenceKind)(Data[14] >> 6); set => Data[14] = (byte)((Data[14] & 0x3F) | (((int)value & 3) << 6)); }

    /// <summary>Gets or sets how the values' reference is held (bits 15–14 of header word 16).</summary>
    public ChartReferenceKind ValuesHeldAs { get => (ChartReferenceKind)(Data[16] >> 6); set => Data[16] = (byte)((Data[16] & 0x3F) | (((int)value & 3) << 6)); }

    /// <summary>Gets or sets the categories' Excel number-format index as stored (bits 13–8 of header word 14).</summary>
    public int CategoryFormatIndex { get => Data[14] & 0x3F; set => Data[14] = (byte)((Data[14] & 0xC0) | (value & 0x3F)); }

    /// <summary>Gets or sets the values' Excel number-format index as stored (bits 13–8 of header word 16).</summary>
    public int ValueFormatIndex { get => Data[16] & 0x3F; set => Data[16] = (byte)((Data[16] & 0xC0) | (value & 0x3F)); }

    /// <summary>Gets or sets the categories' Microsoft Chart format class (bits 12–10 of header word 2).</summary>
    public int CategoryFormatClass { get => GetField(2, 10, 3); set => SetField(2, 10, 3, value); }

    /// <summary>Gets or sets the categories' Microsoft Chart format sub-code (bits 9–6 of header word 2).</summary>
    public int CategoryFormatSubCode { get => GetField(2, 6, 4); set => SetField(2, 6, 4, value); }

    /// <summary>Gets or sets the values' Microsoft Chart format class (bits 12–10 of header word 4).</summary>
    public int ValueFormatClass { get => GetField(4, 10, 3); set => SetField(4, 10, 3, value); }

    /// <summary>Gets or sets the values' Microsoft Chart format sub-code (bits 9–6 of header word 4).</summary>
    public int ValueFormatSubCode { get => GetField(4, 6, 4); set => SetField(4, 6, 4, value); }

    /// <summary>Gets or sets the date flags of a date series, header byte 66, from which older files take its format.</summary>
    public byte DateFlags { get => Data[66]; set => Data[66] = value; }

    /// <summary>
    /// Gets the Excel number-format index of the categories (the first array) as Excel 1.00 opens the series: the
    /// stored index when the chart version has bit 3 set, otherwise derived from Microsoft Chart's format class and
    /// sub-code, or for dates from <see cref="DateFlags"/> (spec §16.9).
    /// </summary>
    public int GetCategoryFormat(int version)
    {
        if ((version & 8) != 0)
        {
            return CategoryFormatIndex;
        }

        return SeriesType switch
        {
            ChartSeriesType.Text => 0,
            ChartSeriesType.Numbers or ChartSeriesType.NumbersAlternate => FormatFromClass(CategoryFormatClass, CategoryFormatSubCode),
            _ => (DateFlags & 13) == 13 ? (GetField(2, 4, 2) == 0 ? 10 : 11)
                : (DateFlags & 12) == 12 ? 12
                : (DateFlags & 5) == 5 ? 13
                : 10,
        };
    }

    /// <summary>
    /// Gets the Excel number-format index of the values (the second array) as Excel 1.00 opens the series: the stored
    /// index when the chart version has bit 3 set, otherwise derived from the format class and sub-code (spec §16.9).
    /// </summary>
    public int GetValueFormat(int version) => (version & 8) != 0 ? ValueFormatIndex : FormatFromClass(ValueFormatClass, ValueFormatSubCode);

    /// <summary>
    /// Gets the series' source document as Excel opens it: the stored name for a file from Excel (version bit 3), and
    /// for a Microsoft Chart file only when the series is marked as a <see cref="MultiplanLink"/>, otherwise none
    /// (spec §16.9).
    /// </summary>
    public string GetSourceDocument(int version) => IsFromExcel(version) || MultiplanLink ? SourceDocument : string.Empty;

    /// <summary>
    /// Gets how the categories' reference is held as Excel opens the series: as stored for a file from Excel (version
    /// bit 3); for a Microsoft Chart file worked out from the reference text (spec §16.9).
    /// </summary>
    public ChartReferenceKind GetCategoriesHeldAs(int version) => IsFromExcel(version) ? CategoriesHeldAs : HeldAsInChartFile(CategoriesReference);

    /// <summary>Gets how the values' reference is held as Excel opens the series (<see cref="GetCategoriesHeldAs"/>).</summary>
    public ChartReferenceKind GetValuesHeldAs(int version) => IsFromExcel(version) ? ValuesHeldAs : HeldAsInChartFile(ValuesReference);

    private static bool IsFromExcel(int version) => (version & 8) != 0;

    // A Microsoft Chart file's reference is the chart's own data unless the series is a Multiplan link and the
    // reference is there; then it is formula text when it reads as an R1C1 reference, otherwise literal text.
    private ChartReferenceKind HeldAsInChartFile(string reference)
        => !MultiplanLink || reference.Length == 0 ? ChartReferenceKind.ChartData
            : IsReferenceText(reference) ? ChartReferenceKind.Formula
            : ChartReferenceKind.Text;

    // R1C1 or R1C1:R2C2, or Multiplan's ranges along a row or column (R1:3C2, R2C1:3, R1:2C3:4); R and C in either case.
    private static bool IsReferenceText(ReadOnlySpan<char> text)
    {
        if (ReadCell(text, out int end))
        {
            if (end == text.Length)
            {
                return true;
            }

            if (text[end] == ':' && ReadCell(text[(end + 1)..], out int second) && end + 1 + second == text.Length)
            {
                return true;
            }
        }

        // R, digits, an optional :digits, C, digits and an optional :digits.
        int at = 0;
        return Letter(text, ref at, 'R') && Digits(text, ref at) && Range(text, ref at)
            && Letter(text, ref at, 'C') && Digits(text, ref at) && Range(text, ref at) && at == text.Length;

        static bool ReadCell(ReadOnlySpan<char> text, out int end)
        {
            end = 0;
            return Letter(text, ref end, 'R') && Digits(text, ref end) && Letter(text, ref end, 'C') && Digits(text, ref end);
        }

        static bool Range(ReadOnlySpan<char> text, ref int at)
        {
            if (at < text.Length && text[at] == ':')
            {
                at++;
                return Digits(text, ref at);
            }

            return true;
        }

        static bool Letter(ReadOnlySpan<char> text, ref int at, char letter)
        {
            if (at < text.Length && char.ToUpperInvariant(text[at]) == letter)
            {
                at++;
                return true;
            }

            return false;
        }

        static bool Digits(ReadOnlySpan<char> text, ref int at)
        {
            int start = at;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
            {
                at++;
            }

            return at > start;
        }
    }

    /// <summary>
    /// Gets the format index Excel saves for a reference whose cells have different formats (header words 14 and 16).
    /// Excel then labels each point in the format of its own cell while the source sheet is open (docs/Display.md).
    /// </summary>
    public const int MixedFormats = 63;

    /// <summary>
    /// Tries to read the values' reference as the cells it names: <c>R38C2:R38C3</c>, or a single cell.
    /// </summary>
    public bool TryGetValuesRange(out ExcelRange range) => TryParseReference(ValuesReference, out range);

    /// <summary>
    /// Tries to read the categories' reference as the cells it names: <c>R37C2:R37C3</c>, or a single cell.
    /// </summary>
    public bool TryGetCategoriesRange(out ExcelRange range) => TryParseReference(CategoriesReference, out range);

    /// <summary>
    /// Gets the cell a point's value or category comes from: the point's place in the reference, along its row or
    /// column, or null when the reference is not a range or has no cell for the point.
    /// </summary>
    /// <param name="point">The point, from 0.</param>
    /// <param name="categories">Whether to take the categories' reference rather than the values'.</param>
    public ExcelCellAddress? GetPointCell(int point, bool categories = false)
    {
        if (point < 0 || !(categories ? TryGetCategoriesRange(out var range) : TryGetValuesRange(out range))
            || point >= range.RowCount * range.ColumnCount)
        {
            return null;
        }

        return new ExcelCellAddress(range.FirstRow + point / range.ColumnCount, range.FirstColumn + point % range.ColumnCount);
    }

    // R<row>C<column>, optionally followed by :R<row>C<column>, rows and columns from 1.
    private static bool TryParseReference(ReadOnlySpan<char> text, out ExcelRange range)
    {
        range = default;
        int colon = text.IndexOf(':');
        if (!TryParseCell(colon < 0 ? text : text[..colon], out var first))
        {
            return false;
        }

        var last = first;
        if (colon >= 0 && (!TryParseCell(text[(colon + 1)..], out last) || last.Row < first.Row || last.Column < first.Column))
        {
            return false;
        }

        range = new ExcelRange(first, last);
        return true;
    }

    private static bool TryParseCell(ReadOnlySpan<char> text, out ExcelCellAddress cell)
    {
        cell = default;
        int c = text.IndexOfAny('C', 'c');
        if (text.Length < 4 || (text[0] | 0x20) != 'r' || c < 2
            || !int.TryParse(text[1..c], NumberStyles.None, CultureInfo.InvariantCulture, out int row)
            || !int.TryParse(text[(c + 1)..], NumberStyles.None, CultureInfo.InvariantCulture, out int column)
            || row is < 1 or > ExcelCellGrid.MaxRows || column is < 1 or > ExcelCellGrid.MaxColumns)
        {
            return false;
        }

        cell = new ExcelCellAddress(row - 1, column - 1);
        return true;
    }

    /// <summary>
    /// Sets the categories' format as Excel saves it: the Excel format index, and Microsoft Chart's format class and
    /// sub-code for it (spec §16.9).
    /// </summary>
    public void SetCategoryFormat(int index)
    {
        CategoryFormatIndex = index;
        (CategoryFormatClass, CategoryFormatSubCode) = ClassOfFormat(index);
    }

    /// <summary>Sets the values' format as Excel saves it, likewise.</summary>
    public void SetValueFormat(int index)
    {
        ValueFormatIndex = index;
        (ValueFormatClass, ValueFormatSubCode) = ClassOfFormat(index);
    }

    // The Microsoft Chart format class and sub-code Excel saves for an Excel format: the built-in number, currency and
    // percent formats keep their class, with sub-code 2 for the forms with decimals; every other format is General.
    private static (int Class, int SubCode) ClassOfFormat(int index) => index switch
    {
        1 or 3 => (1, 0),
        2 or 4 => (1, 2),
        5 => (4, 0),
        6 => (4, 2),
        7 => (5, 0),
        8 => (5, 2),
        _ => (2, 0),
    };

    // Microsoft Chart's format class and sub-code as an Excel format: a sub-code of 0 picks the format without
    // decimals. Classes 6 and 7 set none; Excel 1.00 then took 0.00 (`Format Class` samples).
    private static int FormatFromClass(int formatClass, int subCode) => formatClass switch
    {
        0 => 9,
        1 => subCode == 0 ? 1 : 2,
        2 => 0,
        3 => 1,
        4 => subCode == 0 ? 5 : 6,
        5 => subCode == 0 ? 7 : 8,
        _ => 2,
    };

    private int GetField(int offset, int shift, int bits) => (System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(Data.AsSpan(offset)) >> shift) & ((1 << bits) - 1);

    private void SetField(int offset, int shift, int bits, int value)
    {
        var span = Data.AsSpan(offset);
        int mask = ((1 << bits) - 1) << shift;
        ushort word = System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(span);
        System.Buffers.Binary.BinaryPrimitives.WriteUInt16BigEndian(span, (ushort)((word & ~mask) | ((value << shift) & mask)));
    }

    /// <summary>Gets or sets whether the series belongs to the first list.</summary>
    public bool InFirstList
    {
        get => (Data[0] & 0x04) != 0;
        set => Data[0] = (byte)(value ? Data[0] | 0x04 : Data[0] & ~0x04);
    }

    /// <summary>Gets the category numbers, the first array (empty for a text series; spec §16.9).</summary>
    public List<MicrosoftDecimal> CategoryValues { get; } = [];

    /// <summary>Gets the category strings, the first array of a text series.</summary>
    public List<string> CategoryTexts { get; } = [];

    /// <summary>Gets the values, the second array.</summary>
    public List<MicrosoftDecimal> Values { get; } = [];

    /// <summary>Gets or sets the series name.</summary>
    public string Name
    {
        get => _name;
        set => _name = PascalText.Check(value, nameof(value));
    }

    private string _name = string.Empty;

    /// <summary>Gets or sets the first label string.</summary>
    public string FirstLabel
    {
        get => _firstLabel;
        set => _firstLabel = PascalText.Check(value, nameof(value));
    }

    private string _firstLabel = string.Empty;

    /// <summary>Gets or sets the second label string.</summary>
    public string SecondLabel
    {
        get => _secondLabel;
        set => _secondLabel = PascalText.Check(value, nameof(value));
    }

    private string _secondLabel = string.Empty;

    /// <summary>
    /// Gets or sets whether the series is marked as linked to a Multiplan document: the marker string <c>1B 06</c>
    /// that Microsoft Chart writes before the source document's name, which Excel writes when the source document
    /// was opened from a SYLK or Multiplan file and the series has one. Excel reads the source document of a Microsoft
    /// Chart file only when the mark is there (spec §16.9).
    /// </summary>
    public bool MultiplanLink
    {
        get => SourceMarker == MultiplanMarker;
        set => SourceMarker = value ? MultiplanMarker : string.Empty;
    }

    // The marker string as the file has it, written back as it was read; Excel reads only whether it is the mark.
    internal string SourceMarker { get; set; } = string.Empty;

    private const string MultiplanMarker = "\u001B\u0006";

    /// <summary>Gets or sets the name of the source document.</summary>
    public string SourceDocument
    {
        get => _sourceDocument;
        set => _sourceDocument = PascalText.Check(value, nameof(value));
    }

    private string _sourceDocument = string.Empty;

    /// <summary>Gets or sets the reference to the values, as R1C1 formula text without <c>=</c> or the document.</summary>
    public string ValuesReference
    {
        get => _valuesReference;
        set => _valuesReference = PascalText.Check(value, nameof(value));
    }

    private string _valuesReference = string.Empty;

    /// <summary>Gets or sets the reference to the categories, as R1C1 formula text without <c>=</c> or the document.</summary>
    public string CategoriesReference
    {
        get => _categoriesReference;
        set => _categoriesReference = PascalText.Check(value, nameof(value));
    }

    private string _categoriesReference = string.Empty;

    /// <summary>Gets the four trailing strings (empty in files written by Excel).</summary>
    public string[] TrailingStrings { get; } = [string.Empty, string.Empty, string.Empty, string.Empty];

    /// <summary>Gets the number of points.</summary>
    public int PointCount => Math.Max(SeriesType == ChartSeriesType.Text ? CategoryTexts.Count : CategoryValues.Count, Values.Count);
}

/// <summary>How a series reference is held (spec §16.9).</summary>
public enum ChartReferenceKind
{
    /// <summary>No reference: number categories are 1 to the point count.</summary>
    None = 0,

    /// <summary>
    /// The data the chart holds, which the SERIES formula shows as an array constant: what Excel gives a series from
    /// a Microsoft Chart file that has no reference to a document.
    /// </summary>
    ChartData = 1,

    /// <summary>Literal text.</summary>
    Text = 2,

    /// <summary>A formula.</summary>
    Formula = 3,
}

/// <summary>A series' type, which says what its categories are (spec §16.9).</summary>
public enum ChartSeriesType
{
    /// <summary>Dates.</summary>
    Dates = 0,

    /// <summary>Numbers.</summary>
    Numbers = 1,

    /// <summary>Numbers too: Excel reads 2 as it reads 1.</summary>
    NumbersAlternate = 2,

    /// <summary>Text categories; the first array holds strings.</summary>
    Text = 3,
}
