using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Import;

// Excel's Open reading a Lotus 1-2-3 worksheet (6f.00 in 1.00; docs/Import.md, "WKS"): little-endian records, each a
// type word, a length word and the data, translated cell by cell, Lotus's formulas into Excel's tokens.
internal sealed class WksImporter
{
    private enum RecordType : ushort
    {
        Bof = 0x00,
        Eof = 0x01,
        CalculationMode = 0x02,
        Range = 0x06,
        Window = 0x07,
        ColumnWidth = 0x08,
        Name = 0x0B,
        Blank = 0x0C,
        Integer = 0x0D,
        Number = 0x0E,
        Label = 0x0F,
        Formula = 0x10,
        QueryRange = 0x19,
        Protection = 0x24,
        CalculationCount = 0x2F,
        SymphonyWindow = 0x32,
        String = 0x33,
        Locked = 0x38,
        Query = 0x3C,
        SymphonyName = 0x47,
    }

    // Excel reads records through a 274-byte buffer: a longer record is skipped.
    private const int RecordBufferLength = 274;
    private const int HeaderLength = 4;

    // Lotus 1-2-3 release 1A's BOF version, whose relative rows wrap at 2,048; any other wraps at 8,192.
    private const ushort Release1A = 0x0404;
    private const ushort Release1ARowMask = 0x7FF, LaterRowMask = 0x1FFF;

    // A cell record's format byte, column word and row word; a label's prefix after them.
    private const int CellHeader = 5;

    // A name record's name (16 bytes, ending in NUL) and its area; QUERY's areas start past the query's own name.
    private const int NameLength = 16, QueryNameLength = 16;

    // A WINDOW1 record's default format byte and column width; Symphony's WINDOW has them further on.
    private const int WindowFormat = 4, WindowWidth = 6, SymphonyWindowFormat = 20, SymphonyWindowWidth = 22;

    // The format byte: bit 7 protected, bits 6–4 the type, bits 3–0 the decimals or the special format.
    private const byte Protected = 0x80, TypeMask = 0x70, DecimalsMask = 0x0F;
    private const int FixedType = 0, ScientificType = 1, CurrencyType = 2, PercentType = 3, CommaType = 4, SpecialType = 7;

    // Lotus's special formats (type 7).
    private enum Special
    {
        BarGraph = 0,
        General = 1,
        DayMonthYear = 2,
        DayMonth = 3,
        MonthYear = 4,
        Text = 5,
        Hidden = 6,
        TimeSeconds = 7,
        Time = 8,
        InternationalDate = 9,
        InternationalShortDate = 10,
        InternationalTimeSeconds = 11,
        InternationalTime = 12,
    }

    // Excel's built-in number formats the special formats map to (spec §7).
    private const int GeneralFormat = 0, DateFormat = 10, DayMonthYearFormat = 11, DayMonthFormat = 12,
        MonthYearFormat = 13, TimeFormat = 14, TimeSecondsFormat = 15, InternationalTimeFormat = 16,
        InternationalTimeSecondsFormat = 17;

    // A label's alignment prefixes.
    private const byte LeftPrefix = (byte)'\'', CenterPrefix = (byte)'^', RightPrefix = (byte)'"', FillPrefix = (byte)'\\';

    private const int MaxRow = ExcelCellGrid.MaxRows, MaxColumn = ExcelCellGrid.MaxColumns;

    private readonly ExcelDocument _document;
    private readonly ExcelImportOptions _options;
    private readonly ImportTable _table;
    private readonly List<ExcelImportError> _errors = [];
    private readonly WksFormulaReader _formulas;
    private int _record;
    private ushort _rowMask = LaterRowMask;
    private bool _protect, _sawWindow, _ignoreWidths;
    private ExcelCalculationMode? _calculationMode;
    private int? _maxIterations;

    private WksImporter(ExcelImportOptions options)
    {
        _options = options;
        _document = ExcelDocument.CreateWorksheet();
        _table = new ImportTable(_document);
        _formulas = new WksFormulaReader(_document, options.Version);
    }

    public static ExcelDocument Read(ReadOnlySpan<byte> data, ExcelImportOptions options, out IReadOnlyList<ExcelImportError> errors)
    {
        var importer = new WksImporter(options);
        importer.ReadRecords(data);
        importer.Finish();
        errors = importer._errors;
        return importer._document;
    }

    private static ExcelFormatException InvalidFormat() => new("WKS: invalid file format.");

    private void ReadRecords(ReadOnlySpan<byte> data)
    {
        int at = 0;
        bool first = true;
        while (true)
        {
            // Fewer than four bytes for a header, or fewer than a record's length left, end the file quietly.
            if (data.Length - at < HeaderLength)
            {
                if (first)
                {
                    throw InvalidFormat();
                }

                return;
            }

            var type = (RecordType)BinaryPrimitives.ReadUInt16LittleEndian(data[at..]);
            int length = BinaryPrimitives.ReadUInt16LittleEndian(data[(at + 2)..]);
            at += HeaderLength;
            if (length >= 0x8000)
            {
                throw InvalidFormat();
            }

            if (data.Length - at < length)
            {
                if (first)
                {
                    throw InvalidFormat();
                }

                return;
            }

            var record = data.Slice(at, length);
            at += length;
            _record++;

            // A record over the buffer or under its type's least length is skipped.
            bool readable = length <= RecordBufferLength && length >= MinLength(type);
            if (first)
            {
                if (type != RecordType.Bof || !readable)
                {
                    throw InvalidFormat();
                }

                first = false;
                _rowMask = BinaryPrimitives.ReadUInt16LittleEndian(record) == Release1A ? Release1ARowMask : LaterRowMask;
                _formulas.RowMask = _rowMask;
                continue;
            }

            if (!readable)
            {
                continue;
            }

            switch (type)
            {
                case RecordType.Eof:
                    return;
                case RecordType.CalculationMode:
                    _calculationMode = record[0] != 0 ? ExcelCalculationMode.Automatic : ExcelCalculationMode.Manual;
                    break;
                case RecordType.Window:
                    ReadWindow(record, WindowFormat, WindowWidth);
                    break;
                case RecordType.SymphonyWindow:
                    if (_sawWindow)
                    {
                        _ignoreWidths = true;
                    }
                    else
                    {
                        ReadWindow(record, SymphonyWindowFormat, SymphonyWindowWidth);
                    }

                    break;
                case RecordType.ColumnWidth:
                    ReadColumnWidth(record);
                    break;
                case RecordType.Name:
                case RecordType.SymphonyName:
                    ReadName(record);
                    break;
                case RecordType.Blank:
                case RecordType.Integer:
                case RecordType.Number:
                case RecordType.Label:
                case RecordType.String:
                case RecordType.Formula:
                    ReadCell(type, record);
                    break;
                case RecordType.QueryRange:
                    ReadQuery(record);
                    break;
                case RecordType.Query:
                    ReadQuery(record[QueryNameLength..]);
                    break;
                case RecordType.Protection:
                case RecordType.Locked:
                    _protect = record[0] != 0;
                    break;
                case RecordType.CalculationCount:
                    _maxIterations = record[0];
                    break;
            }
        }
    }

    // The least length of each record type Excel reads (g2d96); a shorter record is skipped.
    private static int MinLength(RecordType type) => type switch
    {
        RecordType.Bof => 2,
        RecordType.CalculationMode => 1,
        RecordType.Range => 8,
        RecordType.Window => 8,
        RecordType.ColumnWidth => 3,
        RecordType.Name => 24,
        RecordType.Blank => 5,
        RecordType.Integer => 7,
        RecordType.Number => 13,
        RecordType.Label => 6,
        RecordType.Formula => 17,
        RecordType.QueryRange => 24,
        RecordType.Protection => 1,
        RecordType.CalculationCount => 1,
        RecordType.SymphonyWindow => 24,
        RecordType.String => 6,
        RecordType.Locked => 1,
        RecordType.Query => 40,
        RecordType.SymphonyName => 24,
        _ => 0,
    };

    private void Error(ExcelCellAddress? cell = null, string? name = null) => _errors.Add(new ExcelImportError(_record, cell, name));

    // A cell or area corner as cell records, names and query ranges give it: a column below 256 and a row below
    // 16,384.
    private static bool TryAddress(ReadOnlySpan<byte> data, out ExcelCellAddress address)
    {
        int column = BinaryPrimitives.ReadUInt16LittleEndian(data);
        int row = BinaryPrimitives.ReadUInt16LittleEndian(data[2..]);
        address = default;
        if (column >= MaxColumn || row >= MaxRow)
        {
            return false;
        }

        address = new ExcelCellAddress(row, column);
        return true;
    }

    private static bool TryArea(ReadOnlySpan<byte> data, out ExcelRange area)
    {
        area = default;
        if (!TryAddress(data, out var first) || !TryAddress(data[4..], out var last))
        {
            return false;
        }

        area = new ExcelRange(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column),
            Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column));
        return true;
    }

    // WINDOW1: the sheet's default format, given to every cell with protection always on, and every column's width.
    private void ReadWindow(ReadOnlySpan<byte> record, int formatOffset, int widthOffset)
    {
        _sawWindow = true;
        byte format = (byte)(record[formatOffset] | Protected);
        var sheet = new ExcelRange(0, 0, MaxRow - 1, MaxColumn - 1);
        if (NumberFormat(format) is { } number)
        {
            foreach (var cell in _table.FormatCells(sheet))
            {
                cell.NumberFormat = number;
            }
        }

        bool hidden = IsHidden(format);
        foreach (var cell in _table.FormatCells(sheet))
        {
            cell.IsLocked = true;
            cell.IsHidden = hidden;
        }

        _table.SetWidth(0, MaxColumn - 1, BinaryPrimitives.ReadUInt16LittleEndian(record[widthOffset..]));
    }

    // COLW1: a column's width in characters.
    private void ReadColumnWidth(ReadOnlySpan<byte> record)
    {
        int column = BinaryPrimitives.ReadUInt16LittleEndian(record);
        if (_ignoreWidths || column >= MaxColumn)
        {
            return;
        }

        _table.SetWidth(column, column, record[2]);
    }

    // NAME: a name of up to 15 characters for an absolute cell or area, which formulas showing that area then show.
    private void ReadName(ReadOnlySpan<byte> record)
    {
        int end = record[..NameLength].IndexOf((byte)0);
        string? text = end > 0 ? MacRoman.GetString(record[..end]) : null;
        if (text is null || !CommandSession.IsLabelName(text) || !TryArea(record[NameLength..], out var area))
        {
            Error(name: text);
            return;
        }

        int index = Define(text, area);
        _formulas.AddName(area, index);
    }

    // QRANGE: the query's input range defines Database and its criteria range Criteria; the output range is not read.
    private void ReadQuery(ReadOnlySpan<byte> record)
    {
        const int InputOffset = 0, CriteriaOffset = 16;
        if (TryArea(record[InputOffset..], out var input))
        {
            Define("Database", input);
        }

        if (TryArea(record[CriteriaOffset..], out var criteria))
        {
            Define("Criteria", criteria);
        }
    }

    // Defines a name as an absolute cell or area and returns its 1-based index.
    private int Define(string text, ExcelRange area)
    {
        var name = _document.FindName(text);
        if (name is null)
        {
            name = new ExcelDefinedName(text);
            _document.Names.Add(name);
        }

        string reference = area.FirstRow == area.LastRow && area.FirstColumn == area.LastColumn
            ? $"=${ColumnText(area.FirstColumn)}${area.FirstRow + 1}"
            : $"=${ColumnText(area.FirstColumn)}${area.FirstRow + 1}:${ColumnText(area.LastColumn)}${area.LastRow + 1}";
        name.SetDefinition(reference, default, _document, _options.Version);
        return _document.Names.IndexOf(name) + 1;
    }

    private static string ColumnText(int column) => column < 26
        ? ((char)('A' + column)).ToString()
        : string.Concat((char)('A' + (column / 26) - 1), (char)('A' + (column % 26)));

    private void ReadCell(RecordType type, ReadOnlySpan<byte> record)
    {
        byte format = record[0];
        if (!TryAddress(record[1..], out var address))
        {
            Error();
            return;
        }

        switch (type)
        {
            case RecordType.Blank:
                Cell(address);
                break;
            case RecordType.Integer:
                short integer = BinaryPrimitives.ReadInt16LittleEndian(record[CellHeader..]);
                if (integer >= 0)
                {
                    Cell(address).SetInteger((ushort)integer);
                }
                else
                {
                    Cell(address).SetNumber(integer);
                }

                break;
            case RecordType.Number:
                // A positive NaN gives no cell at all.
                var number = WksFormulaReader.ReadNumber(record[CellHeader..]);
                if (number is null)
                {
                    return;
                }

                Cell(address).SetValue(number.Value);
                break;
            case RecordType.Label:
                var cell = Cell(address);
                cell.SetText(LabelText(record[(CellHeader + 1)..]));
                if (Prefix(record[CellHeader]) is { } alignment)
                {
                    cell.Alignment = alignment;
                }

                break;
            case RecordType.String:
                Cell(address).SetText(LabelText(record[CellHeader..]));
                break;
            case RecordType.Formula:
                if (!ReadFormula(address, format, record))
                {
                    return;
                }

                break;
        }

        ApplyFormat(_document.Cells[address.Row, address.Column], format);
    }

    private ExcelCell Cell(ExcelCellAddress address)
    {
        _table.Use(address.Row, address.Column);
        return _document.Cells[address.Row, address.Column];
    }

    // A label's text runs to the byte before the last, which is taken as its NUL unchecked; its length is kept in a
    // byte.
    private static string LabelText(ReadOnlySpan<byte> text)
    {
        int length = (text.Length - 1) & 0xFF;
        return MacRoman.GetString(text[..Math.Min(length, text.Length)]);
    }

    private static ExcelAlignment? Prefix(byte prefix) => prefix switch
    {
        LeftPrefix => ExcelAlignment.Left,
        CenterPrefix => ExcelAlignment.Center,
        RightPrefix => ExcelAlignment.Right,
        FillPrefix => ExcelAlignment.Fill,
        _ => null,
    };

    // FORMULA: the format byte, the address, the value Lotus worked out, and the formula's length and bytes. A formula
    // Excel cannot translate is a warning naming the cell, which then keeps Lotus's value.
    private bool ReadFormula(ExcelCellAddress address, byte format, ReadOnlySpan<byte> record)
    {
        const int ValueOffset = 5, LengthOffset = 13, FormulaOffset = 15;
        int length = BinaryPrimitives.ReadUInt16LittleEndian(record[LengthOffset..]);
        var value = WksFormulaReader.ReadNumber(record[ValueOffset..]);
        if (FormulaOffset + length <= record.Length
            && _formulas.TryTranslate(record.Slice(FormulaOffset, length), address) is { } formula)
        {
            Cell(address).SetFormula(formula);
            return true;
        }

        Error(address);
        if (value is { } constant)
        {
            Cell(address).SetValue(constant);
            return true;
        }

        // A positive NaN gives the cell its format and nothing else, made without growing the table, and every cell
        // the table grows into after it takes that number format (`W Positive NaN`, `W C1 Sequence`; docs/ExcelBugs.md).
        var cell = _document.Cells[address.Row, address.Column];
        ApplyFormat(cell, format);
        _table.NewCellFormat = cell.NumberFormat;
        return false;
    }

    // The format byte: bit 7 the cell's protection, the rest its number format, and Lotus's hidden format the cell's
    // hidden bit. The alignment is not changed.
    private void ApplyFormat(ExcelCell cell, byte format)
    {
        if (NumberFormat(format) is { } number)
        {
            cell.NumberFormat = number;
        }

        cell.IsLocked = (format & Protected) != 0;
        if (IsHidden(format))
        {
            cell.IsHidden = true;
        }
    }

    private static bool IsHidden(byte format)
        => ((format & TypeMask) >> 4) == SpecialType && (Special)(format & DecimalsMask) == Special.Hidden;

    // The Excel number format a format byte gives, or null to leave the cell's as it is (6f.05, 72.05).
    private int? NumberFormat(byte format)
    {
        int type = (format & TypeMask) >> 4, decimals = format & DecimalsMask;
        if (type == SpecialType)
        {
            return (Special)decimals switch
            {
                Special.General or Special.Text => GeneralFormat,
                Special.DayMonthYear => DayMonthYearFormat,
                Special.DayMonth => DayMonthFormat,
                Special.MonthYear => MonthYearFormat,
                Special.TimeSeconds => TimeSecondsFormat,
                Special.Time => TimeFormat,
                Special.InternationalDate or Special.InternationalShortDate => DateFormat,
                Special.InternationalTimeSeconds => InternationalTimeSecondsFormat,
                Special.InternationalTime => InternationalTimeFormat,
                _ => null,
            };
        }

        if (type > CommaType)
        {
            return null;
        }

        // When the document has no room for the format, a built-in takes its place: 2 decimals for any but 0, a
        // scientific format with 2, and a comma format becomes currency.
        return _document.FindOrAddNumberFormat(FormatText(type, decimals), _options.Version)
            ?? _document.FindOrAddNumberFormat(FormatText(type == CommaType ? CurrencyType : type,
                decimals == 0 && type != ScientificType ? 0 : 2), _options.Version);
    }

    private static string FormatText(int type, int decimals)
    {
        string digits = decimals == 0 ? "0" : "0." + new string('0', decimals);
        return type switch
        {
            FixedType => digits,
            ScientificType => digits + "E+00",
            CurrencyType => $"$#,##{digits} ;($#,##{digits})",
            PercentType => digits + "%",
            _ => $"#,##{digits} ;(#,##{digits})",
        };
    }

    // After reading: every formula worked out, whatever the calculation mode, and the settings applied: the A1
    // reference style, gridlines off, protection, and the file's calculation mode and iterations.
    private void Finish()
    {
        var state = _document.State;
        state.ReferenceStyle = ExcelReferenceStyle.A1;
        if (_calculationMode is { } mode)
        {
            state.CalculationMode = mode;
        }

        if (_maxIterations is { } iterations)
        {
            state.MaxIterations = (ushort)iterations;
        }

        _document.Windows[0].DisplayGridlines = false;
        new ExcelCalculator(_document, _options.Version) { TimeProvider = _options.TimeProvider }.Recalculate();
        _table.Finish();
        if (_protect)
        {
            _document.Protect();
        }
    }
}
