using System.Buffers;
using System.Buffers.Binary;

using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// Writes a worksheet as a Lotus 1-2-3 release 1A worksheet, as Excel 1.00's Save As does with the WKS type
/// (docs/Wks.md). <see cref="Complete"/> is false when something could not be written as it is: a formula written as
/// its value, a label cut, a name left out.
/// </summary>
internal sealed class WksWriter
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
    }

    private const ushort Release1A = 0x0404;
    private const int RecordBufferLength = 274;   // Excel's record buffer
    private const int CellHeader = 5;          // format byte, column word, row word
    private const int MaxLabelLength = 240;
    private const int MaxNameLength = 15;
    private const int NameFieldLength = 16;
    private const int MaxColumns = 256;        // Lotus 1-2-3's columns, which Excel writes a width for

    // The window Excel describes: cursor at A1 (Excel 1.5: the active cell), 7 columns and 20 rows shown, then Lotus's own fields.
    private const int ShownColumns = 7, ShownRows = 20, WindowTitleColumns = 4, WindowTitleRows = 4, WindowOffset = 72;

    // Lotus format byte: bit 7 protected, bits 6–4 the type, bits 3–0 the decimals or a special format.
    private const byte Protected = 0x80;
    private const byte FixedFormat = 0x00, ScientificFormat = 0x10, CurrencyFormat = 0x20, PercentFormat = 0x30;
    private const byte GeneralFormat = 0x71, DayMonthYearFormat = 0x72, DayMonthFormat = 0x73, MonthYearFormat = 0x74,
        TimeSecondsAmPmFormat = 0x77, TimeAmPmFormat = 0x78, DateFormat = 0x79, TimeSecondsFormat = 0x7B, TimeFormat = 0x7C;
    private const int MaxDecimals = 15;

    // Excel's built-in date and time formats (spec §8), which have Lotus formats of their own.
    private enum BuiltInFormat
    {
        Date = 10,              // m/d/yy
        DayMonthYear = 11,      // d-mmm-yy
        DayMonth = 12,          // d-mmm
        MonthYear = 13,         // mmm-yy
        TimeAmPm = 14,          // h:mm AM/PM
        TimeSecondsAmPm = 15,   // h:mm:ss AM/PM
        Time = 16,              // h:mm
        TimeSeconds = 17,       // h:mm:ss
        DateTime = 18,          // m/d/yy h:mm
    }

    // Label prefixes, from the cell's alignment.
    private const byte LeftPrefix = (byte)'\'', CenterPrefix = (byte)'^', RightPrefix = (byte)'"', FillPrefix = (byte)'\\';

    private readonly ExcelDocument _document;
    private readonly IBufferWriter<byte> _output;
    private readonly FormulaTranslator _translator;
    private readonly ExcelVersion _version;
    private readonly ExcelLanguage _language;
    private byte[] _record = new byte[RecordBufferLength];
    private byte _defaultFormat;

    public WksWriter(ExcelDocument document, IBufferWriter<byte> output, ExcelVersion version, ExcelLanguage language)
    {
        _document = document;
        _output = output;
        _version = version;
        _language = language;
        _translator = new FormulaTranslator(document, version);
    }

    /// <summary>Whether everything was written as it is.</summary>
    public bool Complete { get; private set; } = true;

    public void Write()
    {
        _document.UpdateExtent();
        var state = _document.State;
        int rows = state.GridRows, columns = state.GridColumns;

        var body = Body[..32];
        BinaryPrimitives.WriteUInt16LittleEndian(body, Release1A);
        WriteRecord(RecordType.Bof, body[..2]);

        // The active range: the grid without its margin, or an empty range.
        body[..8].Clear();
        if (rows == 0)
        {
            BinaryPrimitives.WriteInt32LittleEndian(body[4..], -1);
        }
        else
        {
            BinaryPrimitives.WriteUInt16LittleEndian(body[4..], (ushort)(columns - 1));
            BinaryPrimitives.WriteUInt16LittleEndian(body[6..], (ushort)(rows - 1));
        }

        WriteRecord(RecordType.Range, body[..8]);

        body[0] = state.CalculationMode == ExcelCalculationMode.Manual ? (byte)0 : (byte)0xFF;
        WriteRecord(RecordType.CalculationMode, body[..1]);

        WriteQueryRange();

        body[0] = state.IsProtected ? (byte)1 : (byte)0;
        WriteRecord(RecordType.Protection, body[..1]);

        WriteWindow(rows, columns);
        WriteColumnWidths();
        WriteNames();
        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                WriteCell(row, column);
            }
        }

        WriteRecord(RecordType.Eof, default);
    }

    // The database and criteria of Data Find and Extract, when the names define single absolute areas.
    private void WriteQueryRange()
    {
        if (!TryGetNameArea(_document.FindName(_language.DatabaseName), out var input))
        {
            return;
        }

        var body = Body[..25];
        body.Fill(0xFF);
        input.Write(body);
        if (TryGetNameArea(_document.FindName(_language.CriteriaName), out var criteria))
        {
            criteria.Write(body[16..]);
        }

        body[24] = 0;
        WriteRecord(RecordType.QueryRange, body);
    }

    private void WriteWindow(int rows, int columns)
    {
        // The default format is the margin corner's, which holds the sheet's format (spec §6.1).
        _defaultFormat = FormatByte(0, locked: true);
        if (_document.State.HasGridMargin)
        {
            _document.Cells.GetWords(rows, columns, out _, out ushort word1, out ushort word2);
            _defaultFormat = FormatByte(CellWords.NumberFormat(word1), CellWords.Has(word2, CellWords.LockedBit));
        }

        var body = Body[..31];
        body.Clear();
        if (_version >= ExcelVersion.Excel150 && _document.Windows.Count > 0)
        {
            // Excel 1.5 puts the cursor at the front window's active cell; earlier releases at A1.
            var window = _document.Windows[0];
            BinaryPrimitives.WriteUInt16LittleEndian(body, window.ActiveColumn);
            BinaryPrimitives.WriteUInt16LittleEndian(body[2..], window.ActiveRow);
        }

        body[4] = _defaultFormat;
        BinaryPrimitives.WriteUInt16LittleEndian(body[6..], SylkWriter.StandardWidth);
        BinaryPrimitives.WriteUInt16LittleEndian(body[8..], ShownColumns);
        BinaryPrimitives.WriteUInt16LittleEndian(body[10..], ShownRows);
        BinaryPrimitives.WriteUInt16LittleEndian(body[24..], WindowTitleColumns);
        BinaryPrimitives.WriteUInt16LittleEndian(body[26..], WindowTitleRows);
        BinaryPrimitives.WriteUInt16LittleEndian(body[28..], WindowOffset);
        WriteRecord(RecordType.Window, body);
    }

    // A record for each column whose width in characters is not the standard 10, worked out as SYLK does.
    private void WriteColumnWidths()
    {
        var state = _document.State;
        int digit = SylkWriter.DigitWidth(state);
        var body = Body[..3];
        for (int column = 0; column < MaxColumns; column++)
        {
            int pixels = state.GetColumnWidth(column);
            int width = pixels == 0 || digit == 0 ? 0 : (pixels + digit / 2 - ExcelSheetState.ColumnPadding) / digit;
            if (width != SylkWriter.StandardWidth)
            {
                BinaryPrimitives.WriteUInt16LittleEndian(body, (ushort)column);
                body[2] = (byte)width;
                WriteRecord(RecordType.ColumnWidth, body);
            }
        }
    }

    // Names Lotus can hold: up to 15 characters, defined as one absolute area. The others are left out.
    private void WriteNames()
    {
        var body = Body[..(NameFieldLength + 8)];
        foreach (var name in _document.Names)
        {
            if (name.Definition.IsEmpty)
            {
                continue;
            }

            if (name.Name.Length > MaxNameLength || !TryGetNameArea(name, out var area))
            {
                Complete = false;
                continue;
            }

            body.Clear();
            MacRoman.GetBytes(name.Name, body);
            area.Write(body[NameFieldLength..]);
            WriteRecord(RecordType.Name, body);
        }
    }

    private void WriteCell(int row, int column)
    {
        var cells = _document.Cells;
        cells.GetWords(row, column, out _, out ushort word1, out ushort word2);
        byte format = FormatByte(CellWords.NumberFormat(word1), CellWords.Has(word2, CellWords.LockedBit));
        var type = CellWords.Type(word1);
        var cell = type is ExcelCellType.Empty or ExcelCellType.NotUsed ? null : cells.Find(row, column);
        if (cell is null)
        {
            // A cell with only a format is written when its format is not the sheet's.
            if (format != _defaultFormat)
            {
                var blank = Body[..CellHeader];
                WriteCellHeader(blank, format, row, column);
                WriteRecord(RecordType.Blank, blank);
            }

            return;
        }

        var alignment = CellWords.Alignment(word1);
        switch (type)
        {
            case ExcelCellType.Integer when cell.IntegerValue <= short.MaxValue:
                WriteInteger(format, row, column, (short)cell.IntegerValue);
                break;
            case ExcelCellType.Integer:
                WriteNumber(format, row, column, cell.IntegerValue);
                break;
            case ExcelCellType.Number when TryGetInteger(cell.NumberValue, out short integer):
                WriteInteger(format, row, column, integer);
                break;
            case ExcelCellType.Number:
                WriteNumber(format, row, column, cell.NumberValue);
                break;
            case ExcelCellType.Text:
                WriteLabel(format, row, column, alignment, cell.TextValue);
                break;
            case ExcelCellType.BooleanOrError when cell.IsError:
                WriteNumber(format, row, column, ErrorValue(cell.Error));
                break;
            case ExcelCellType.BooleanOrError:
                // TRUE and FALSE are the formulas @TRUE and @FALSE.
                ReadOnlySpan<byte> code = [cell.BooleanValue ? FormulaTranslator.True : FormulaTranslator.False, FormulaTranslator.Return];
                WriteFormula(format, row, column, cell.BooleanValue ? 1 : 0, code);
                break;
            default:
                WriteFormulaCell(format, row, column, alignment, cell.Formula!);
                break;
        }
    }

    private void WriteFormulaCell(byte format, int row, int column, ExcelAlignment alignment, ExcelFormula formula)
    {
        var result = formula.Result;
        if (result.Kind == ExcelValueKind.Text)
        {
            // Lotus formulas give numbers only: the text is written as a label.
            Complete = false;
            WriteLabel(format, row, column, alignment, result.Text);
            return;
        }

        double value = result.Kind switch
        {
            ExcelValueKind.Number => result.Number,
            ExcelValueKind.Boolean => result.Boolean ? 1 : 0,
            ExcelValueKind.Error => ErrorValue(result.Error),
            _ => 0,
        };

        if (_translator.TryTranslate(formula, row, column, out var code))
        {
            WriteFormula(format, row, column, value, code);
        }
        else
        {
            // Written as its value. Excel 1.00 to 1.04 keep the formula's length slot, as it was in the buffer.
            Complete = false;
            WriteNumber(format, row, column, value, formulaLengthSlot: _version < ExcelVersion.Excel150);
        }
    }

    private void WriteInteger(byte format, int row, int column, short value)
    {
        var body = Body[..(CellHeader + 2)];
        WriteCellHeader(body, format, row, column);
        BinaryPrimitives.WriteInt16LittleEndian(body[CellHeader..], value);
        WriteRecord(RecordType.Integer, body);
    }

    private void WriteNumber(byte format, int row, int column, double value, bool formulaLengthSlot = false)
    {
        var body = Body[..(CellHeader + 8 + (formulaLengthSlot ? 2 : 0))];
        WriteCellHeader(body, format, row, column);
        BinaryPrimitives.WriteDoubleLittleEndian(body[CellHeader..], value);
        WriteRecord(RecordType.Number, body);
    }

    private void WriteLabel(byte format, int row, int column, ExcelAlignment alignment, string text)
    {
        if (text.Length > MaxLabelLength)
        {
            Complete = false;
            text = text[..MaxLabelLength];
        }

        var body = Body[..(CellHeader + 2 + MaxLabelLength)];
        WriteCellHeader(body, format, row, column);
        body[CellHeader] = alignment switch
        {
            ExcelAlignment.Center => CenterPrefix,
            ExcelAlignment.Right => RightPrefix,
            ExcelAlignment.Fill => FillPrefix,
            _ => LeftPrefix,
        };
        int length = MacRoman.GetBytes(text, body[(CellHeader + 1)..]);
        body[CellHeader + 1 + length] = 0;
        WriteRecord(RecordType.Label, body[..(CellHeader + 2 + length)]);
    }

    private void WriteFormula(byte format, int row, int column, double value, ReadOnlySpan<byte> code)
    {
        int length = CellHeader + 8 + 2 + code.Length;
        EnsureCapacity(length);
        var body = Body;
        WriteCellHeader(body, format, row, column);
        BinaryPrimitives.WriteDoubleLittleEndian(body[CellHeader..], value);
        BinaryPrimitives.WriteUInt16LittleEndian(body[(CellHeader + 8)..], (ushort)code.Length);
        code.CopyTo(body[(CellHeader + 10)..]);
        WriteRecord(RecordType.Formula, body[..length]);
    }

    private static void WriteCellHeader(Span<byte> body, byte format, int row, int column)
    {
        body[0] = format;
        BinaryPrimitives.WriteUInt16LittleEndian(body[1..], (ushort)column);
        BinaryPrimitives.WriteUInt16LittleEndian(body[3..], (ushort)row);
    }

    // Every record is put together in one buffer, as Excel does, so bytes a record leaves out keep what an earlier
    // record put there.
    private Span<byte> Body => _record.AsSpan(4);

    // Writes the record whose body is the start of Body.
    private void WriteRecord(RecordType type, ReadOnlySpan<byte> body)
    {
        BinaryPrimitives.WriteUInt16LittleEndian(_record, (ushort)type);
        BinaryPrimitives.WriteUInt16LittleEndian(_record.AsSpan(2), (ushort)body.Length);
        _output.Write(_record.AsSpan(0, 4 + body.Length));
    }

    private void EnsureCapacity(int length)
    {
        if (4 + length > _record.Length)
        {
            Array.Resize(ref _record, 4 + length);
        }
    }

    // Lotus's NA for #N/A, its ERR for any other error.
    private static double ErrorValue(ExcelError error)
        => error == ExcelError.NotAvailable ? double.NegativeInfinity : double.PositiveInfinity;

    // A whole number Lotus holds as an integer.
    internal static bool TryGetInteger(double value, out short integer)
    {
        if (double.IsInteger(value) && value >= short.MinValue && value <= short.MaxValue)
        {
            integer = (short)value;
            return true;
        }

        integer = 0;
        return false;
    }

    // The Lotus format of a number format: the built-in dates and times have formats of their own; any other is
    // fixed, scientific, currency or percent with its decimals, or general, as SYLK classifies it.
    private byte FormatByte(int format, bool locked)
    {
        byte code = (BuiltInFormat)format switch
        {
            BuiltInFormat.Date or BuiltInFormat.DateTime => DateFormat,
            BuiltInFormat.DayMonthYear => DayMonthYearFormat,
            BuiltInFormat.DayMonth => DayMonthFormat,
            BuiltInFormat.MonthYear => MonthYearFormat,
            BuiltInFormat.TimeAmPm => TimeAmPmFormat,
            BuiltInFormat.TimeSecondsAmPm => TimeSecondsAmPmFormat,
            BuiltInFormat.Time => TimeFormat,
            BuiltInFormat.TimeSeconds => TimeSecondsFormat,
            _ => ClassifiedFormat(format),
        };

        return locked ? (byte)(code | Protected) : code;
    }

    private byte ClassifiedFormat(int format)
    {
        var (kind, digits) = SylkWriter.FormatCode(_document, format);
        byte decimals = (byte)Math.Min(digits, MaxDecimals);
        return kind switch
        {
            'F' => (byte)(FixedFormat | decimals),
            'E' => (byte)(ScientificFormat | decimals),
            '$' => (byte)(CurrencyFormat | decimals),
            '%' => (byte)(PercentFormat | decimals),
            _ => GeneralFormat,
        };
    }

    // A name defined as one absolute cell or area, the only kind a Lotus name or query range can be.
    private static bool TryGetNameArea(ExcelDefinedName? name, out FormulaTranslator.Area area)
    {
        area = default;
        return name is not null
            && FormulaTranslator.TryReadDefinitionArea(name.Definition.Span, out area)
            && !area.IsRelative;
    }
}
