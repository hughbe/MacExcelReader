using MacExcelReader.Internal;

namespace MacExcelReader.Import;

// Excel's Open reading a SYLK file (6a.00–6a.11 in 1.00; docs/Import.md, "SYLK"): records of fields, read one at a
// time into a new worksheet, then every formula worked out.
internal sealed class SylkImporter
{
    // Rows and columns as SYLK numbers them, from 1.
    private const int MaxRow = ExcelCellGrid.MaxRows, MaxColumn = ExcelCellGrid.MaxColumns;

    // The longest text constant, and the most P records F;P can pick (6a.0a).
    private const int MaxText = 255, MaxPictures = 64;

    // A field's letter is A to Y.
    private const int FieldCount = 25;

    private const byte Escape = 0x1B, Semicolon = (byte)';', Quote = (byte)'"', Tab = 0x09, LineFeed = 0x0A, Return = 0x0D;

    // A name's macro kind (spec §11): a command, a function.
    private const byte CommandKind = 0x40, FunctionKind = 0x80;

    // Font numbers and sizes F;N takes, and the largest exponent a constant may have (11.0d).
    private const int MaxFont = 511, MinFontSize = 4, MaxFontSize = 127, MaxExponent = 306;

    private readonly ExcelDocument _document;
    private readonly ExcelImportOptions _options;
    private readonly List<ExcelImportError> _errors = [];

    // The position Y and X give, and the corner R and C give, each kept from record to record; 0 is unknown.
    private int _y, _x, _r, _c;

    // The line a record starts on, for errors.
    private int _line;

    // The P records' formats, by their number (−1 when one did not compile), and whether F;K turned on thousands.
    private readonly List<int> _pictures = [];
    private bool _thousands;

    // The settings the file gives, applied once it is read (72.02).
    private bool _ignoreLinks, _protect, _a1, _manual, _precisionAsDisplayed, _iteration, _showFormulas;
    private bool _hideGridlines, _hideHeadings;
    private int? _maxIterations;
    private double? _maxChange;

    // Cells entered by copying (C;S), which the calculation after reading leaves alone.

    private SylkImporter(ExcelImportOptions options)
    {
        _options = options;
        _document = ExcelDocument.CreateWorksheet(_options.ReadLanguage);
        _table = new ImportTable(_document);
    }

    public static ExcelDocument Read(ReadOnlySpan<byte> data, ExcelImportOptions options, out IReadOnlyList<ExcelImportError> errors)
    {
        var importer = new SylkImporter(options);
        importer.ReadRecords(data);
        importer.Finish();
        errors = importer._errors;
        return importer._document;
    }

    private void ReadRecords(ReadOnlySpan<byte> data)
    {
        // A record is unescaped into a line buffer of its own, no longer than the file; its fields are slices of that.
        byte[] rented = System.Buffers.ArrayPool<byte>.Shared.Rent(data.Length + 1);
        Span<byte> buffer = rented;
        var reader = new SylkReader(data);
        Span<Field> fields = stackalloc Field[FieldCount];
        bool first = true;
        try
        {
            while (true)
            {
                var record = reader.Next(buffer, fields, out _line, out bool badField, out bool repeated);
                if (first)
                {
                    // The first record must be ID (6a.01): anything else is not a SYLK file.
                    if (record != RecordCode.Id)
                    {
                        throw new ExcelFormatException("A SYLK file starts with an ID record.");
                    }

                    first = false;
                    ReadPosition(fields, buffer);
                    if (badField)
                    {
                        Error();
                    }

                    ReadId(fields);
                    continue;
                }

                if (record == RecordCode.EndOfFile)
                {
                    // A file with no E record is read to its end, and the missing E is an error with no cell.
                    _errors.Add(new ExcelImportError(_line, null, null));
                    return;
                }

                if (record == RecordCode.Dropped)
                {
                    continue;
                }

                // X and Y are read for every record, whatever it is, and kept for the records after.
                ReadPosition(fields, buffer);
                if (repeated)
                {
                    continue;
                }

                if (badField)
                {
                    Error(Cell);
                }

                switch (record)
                {
                    case RecordCode.End:
                        return;
                    case RecordCode.Id:
                        Error();
                        break;
                    case RecordCode.Bounds:
                        // B gives the file's bounds; Open does not use them (`S Bounds`).
                        break;
                    case RecordCode.Cell:
                        ReadCell(fields, buffer);
                        break;
                    case RecordCode.Format:
                        ReadFormat(fields, buffer);
                        break;
                    case RecordCode.Picture:
                        ReadPicture(fields, buffer);
                        break;
                    case RecordCode.Options:
                        ReadOptions(fields, buffer);
                        break;
                    case RecordCode.Name:
                        ReadName(fields, buffer);
                        break;
                    case RecordCode.ExternalLink:
                        ReadExternalLink(fields, buffer);
                        break;
                }
            }
        }
        finally
        {
            System.Buffers.ArrayPool<byte>.Shared.Return(rented);
        }
    }

    private readonly ImportTable _table;

    private void Use(int row, int column) => _table.Use(row, column);

    // The cell Y and X give, when both are known.
    private ExcelCellAddress? Cell => _y > 0 && _x > 0 ? new ExcelCellAddress(_y - 1, _x - 1) : null;

    private void Error(ExcelCellAddress? cell = null, string? name = null) => _errors.Add(new ExcelImportError(_line, cell, name));

    // Y (1–16384) and X (1–256): a bad one is an error and keeps the last (6a.0c).
    private void ReadPosition(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        ReadNumberField(fields, buffer, 'Y', 1, MaxRow, ref _y);
        ReadNumberField(fields, buffer, 'X', 1, MaxColumn, ref _x);
    }

    private void ReadNumberField(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer, char letter, int min, int max, ref int value)
    {
        var field = fields[letter - 'A'];
        if (!field.Present)
        {
            return;
        }

        if (TryNumber(field.Value(buffer), min, max, out int number))
        {
            value = number;
        }
        else
        {
            Error(Cell);
        }
    }

    // A field read as a whole as digits (11.0b): no sign or spaces, at most 32767, from min to max.
    private static bool TryNumber(ReadOnlySpan<byte> text, int min, int max, out int value)
    {
        int at = 0;
        return TryDigits(text, ref at, min, max, out value) && at == text.Length;
    }

    private static bool TryDigits(ReadOnlySpan<byte> text, ref int at, int min, int max, out int value)
    {
        value = 0;
        int start = at;
        while (at < text.Length && char.IsAsciiDigit((char)text[at]))
        {
            value = value * 10 + (text[at++] - '0');
            if (value > short.MaxValue)
            {
                return false;
            }
        }

        return at > start && value >= min && value <= max;
    }

    // ID (6a.01): without N every cell starts unlocked; E says the file's links are its formulas, so NE is ignored.
    private void ReadId(ReadOnlySpan<Field> fields)
    {
        _ignoreLinks = fields['E' - 'A'].Present;
        if (!fields['N' - 'A'].Present)
        {
            // A format command, so the table takes a margin from here on (`S No N`).
            _unlockAll = true;
            _table.StartMargin();
        }
    }

    // Whether cells start unlocked: CELL.PROTECTION over the whole sheet, which reaches only the cells in use, so
    // each cell entered after is unlocked too (6a.01).
    private bool _unlockAll;

    // C (6a.02): a cell's content and protection.
    private void ReadCell(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        ReadNumberField(fields, buffer, 'R', 1, MaxRow, ref _r);
        ReadNumberField(fields, buffer, 'C', 1, MaxColumn, ref _c);
        if (Cell is not { } cell)
        {
            Error();
            return;
        }

        if (fields['P' - 'A'].Present)
        {
            _protect = true;
        }

        bool shared = false, entered = false;
        if (fields['S' - 'A'].Present)
        {
            entered = Copy(cell);
        }
        else if (fields['E' - 'A'] is { Present: true } formula)
        {
            entered = EnterFormula(cell, formula.Value(buffer));
        }
        else if (fields['M' - 'A'] is { Present: true } array)
        {
            entered = shared = EnterArray(cell, array.Value(buffer));
        }
        else if (fields['T' - 'A'] is { Present: true } table)
        {
            entered = shared = EnterTable(cell, table.Value(buffer));
        }
        else if (fields['I' - 'A'].Present)
        {
            entered = shared = true;
        }

        // A formula that fails gives way to K, the cell's constant.
        if (!entered && fields['K' - 'A'] is { Present: true } constant)
        {
            EnterConstant(cell, constant, buffer);
        }

        // A cell that gets nothing does not grow the cells in use (`S Text Long`).
        var target = _document.Cells.Find(cell.Row, cell.Column);
        if (target is null && !(fields['N' - 'A'].Present || fields['P' - 'A'].Present || fields['H' - 'A'].Present || _unlockAll))
        {
            return;
        }

        Use(cell.Row, cell.Column);
        target ??= _document.Cells[cell.Row, cell.Column];
        if (!shared)
        {
            if (_unlockAll || fields['N' - 'A'].Present)
            {
                target.IsLocked = false;
            }

            if (fields['P' - 'A'].Present)
            {
                target.IsLocked = true;
            }
        }

        if (fields['H' - 'A'].Present)
        {
            target.IsHidden = true;
        }
    }

    // E: R1C1 formula text, compiled as if typed into the cell; its value comes from the calculation after reading.
    private bool EnterFormula(ExcelCellAddress cell, ReadOnlySpan<byte> text)
    {
        if (Compile(text, cell) is not { } formula || InShared(cell))
        {
            Error(cell);
            return false;
        }

        _document.Cells[cell.Row, cell.Column].SetFormula(formula);
        return true;
    }

    private ExcelFormula? Compile(ReadOnlySpan<byte> text, ExcelCellAddress cell)
    {
        string formula = MacText.GetString(text);
        return formula.Length == 0 ? null : R1C1Formula.TryParse(formula, cell, _document, addExternalDocuments: true, _options.Version, ExcelLanguage.English);
    }

    // M: an array formula over the cell to R and C.
    private bool EnterArray(ExcelCellAddress cell, ReadOnlySpan<byte> text)
    {
        if (SharedRange(cell) is not { } range || !R1C1Formula.TryToA1(MacText.GetString(text), cell, out string a1, out _, language: ExcelLanguage.English))
        {
            Error(cell);
            return false;
        }

        try
        {
            _document.SetArrayFormula(range, a1, _options.Version, addExternalDocuments: true, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            Error(cell);
            return false;
        }

        LockShared(range);
        return true;
    }

    // T: a table over the cell to R and C, its inputs R<r>C<c>,R<r>C<c>, either left empty (6a.0d).
    private bool EnterTable(ExcelCellAddress cell, ReadOnlySpan<byte> text)
    {
        int comma = text.IndexOf((byte)',');
        if (_document.Kind == ExcelDocumentKind.MacroSheet || SharedRange(cell) is not { } range || comma < 0
            || !TryInput(text[..comma], out var rowInput) || !TryInput(text[(comma + 1)..], out var columnInput)
            || (rowInput is null && columnInput is null))
        {
            Error(cell);
            return false;
        }

        _document.SetTable(range, rowInput, columnInput);
        LockShared(range);
        return true;
    }

    private static bool TryInput(ReadOnlySpan<byte> text, out ExcelCellAddress? input)
    {
        input = null;
        if (text.IsEmpty)
        {
            return true;
        }

        int at = 1;
        if (text[0] != 'R' || !TryDigits(text, ref at, 1, MaxRow, out int row) || at >= text.Length || text[at++] != 'C'
            || !TryDigits(text, ref at, 1, MaxColumn, out int column) || at != text.Length)
        {
            return false;
        }

        input = new ExcelCellAddress(row - 1, column - 1);
        return true;
    }

    // The range an array or table covers: the cell to R and C, which must not lie above or left of it, nor cut into
    // another array or table.
    private ExcelRange? SharedRange(ExcelCellAddress cell)
    {
        if (_r < cell.Row + 1 || _c < cell.Column + 1)
        {
            return null;
        }

        var range = new ExcelRange(cell.Row, cell.Column, _r - 1, _c - 1);
        Use(range.LastRow, range.LastColumn);
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                if (InShared(new ExcelCellAddress(row, column)))
                {
                    return null;
                }
            }
        }

        return range;
    }

    // An array or table is locked as a whole unless the file unlocks every cell (CELL.PROTECTION over it, 6a.02).
    private void LockShared(ExcelRange range)
    {
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                _document.Cells[row, column].IsLocked = !_unlockAll;
            }
        }
    }

    private bool InShared(ExcelCellAddress cell) =>
        _document.Cells.Find(cell.Row, cell.Column)?.Formula is { } formula && (formula.IsArrayFormula || formula.IsTable);

    // S: the cell at R and C copied here, as Paste copies a cell; a worksheet only (6a.03).
    private bool Copy(ExcelCellAddress cell)
    {
        if (_document.Kind == ExcelDocumentKind.MacroSheet || _r == 0 || _c == 0 || InShared(cell))
        {
            Error(cell);
            return false;
        }

        var source = _document.Cells.Find(_r - 1, _c - 1);
        if (source?.Formula is { } formula)
        {
            if ((formula.IsArrayFormula || formula.IsTable))
            {
                Error(cell);
                return false;
            }

            var text = new TextBuffer(stackalloc char[256]);
            FormulaDecompiler.AppendR1C1(ref text, formula.Expression, formula.Fixups, _document, new ExcelCellAddress(_r - 1, _c - 1), ExcelLanguage.English);
            string r1c1 = text.ToString();
            text.Dispose();
            if (R1C1Formula.TryParse(r1c1, cell, _document, version: _options.Version, language: ExcelLanguage.English) is not { } copy)
            {
                Error(cell);
                return false;
            }

            _document.Cells[cell.Row, cell.Column].SetFormula(copy);
        }
        else if (source is not null)
        {
            _document.Cells[cell.Row, cell.Column].SetValue(source.Value);
        }

        return true;
    }

    // K: a constant as it is written (11.15, 11.0d): quoted text, TRUE, FALSE, an error value or a number.
    private void EnterConstant(ExcelCellAddress cell, Field field, ReadOnlySpan<byte> buffer)
    {
        if (InShared(cell))
        {
            Error(cell);
            return;
        }

        var text = field.Value(buffer);
        if (field.Quoted)
        {
            if (text.Length > MaxText)
            {
                Error(cell);
                return;
            }

            _document.Cells[cell.Row, cell.Column].SetText(MacText.GetString(text));
            return;
        }

        Span<char> chars = stackalloc char[Math.Min(text.Length, 512)];
        if (text.Length > chars.Length)
        {
            Error(cell);
            return;
        }

        int count = MacText.GetChars(text, chars);
        var value = chars[..count];
        var target = _document.Cells[cell.Row, cell.Column];
        if (ExcelLanguage.English.TryParseBoolean(value, out bool boolean))
        {
            target.SetBoolean(boolean);
        }
        else if (ExcelLanguage.English.TryParseError(value, out var error))
        {
            target.SetError(error);
        }
        else if (IsNumber(value, out bool zero))
        {
            if (zero)
            {
                target.SetInteger(0);
            }
            else if (ExcelNumberText.TryParse(value, _options.Version, 0, out double number, out _))
            {
                target.SetValue(number);
            }
            else
            {
                Error(cell);
            }
        }
        else
        {
            if (target.Type == ExcelCellType.Empty)
            {
                target.Clear();
            }

            Error(cell);
        }
    }

    // A number as K holds it (11.0d): an optional minus, digits with an optional point, and an optional exponent with
    // at least one digit. Leading zeros do not count, and the decimal exponent of the first other digit must be
    // within ±306, so 1E306 is refused and 1E-307 read. No digits at all is 0 (`K`, `K-`, `K.`; `S Constants`).
    private static bool IsNumber(ReadOnlySpan<char> text, out bool zero)
    {
        int at = text.StartsWith('-') ? 1 : 0, digits = 0, exponent = 0;
        while (at < text.Length && text[at] == '0')
        {
            at++;
        }

        while (at < text.Length && char.IsAsciiDigit(text[at]))
        {
            at++;
            digits++;
            exponent++;
        }

        if (at < text.Length && text[at] == '.')
        {
            at++;
            if (digits == 0)
            {
                while (at < text.Length && text[at] == '0')
                {
                    at++;
                    exponent--;
                }
            }

            while (at < text.Length && char.IsAsciiDigit(text[at]))
            {
                at++;
                digits++;
            }
        }

        if (at < text.Length && text[at] is 'E' or 'e')
        {
            at++;
            bool negative = false;
            if (at < text.Length && text[at] is '+' or '-')
            {
                negative = text[at++] == '-';
            }

            int start = at, power = 0;
            while (at < text.Length && char.IsAsciiDigit(text[at]))
            {
                power = Math.Min(power * 10 + (text[at++] - '0'), 10000);
            }

            if (at == start)
            {
                zero = false;
                return false;
            }

            exponent += negative ? -power : power;
        }

        zero = digits == 0;
        return at == text.Length && Math.Abs(exponent) <= MaxExponent;
    }

    // F (6a.04): window settings, the standard font, column widths, and a format for a cell, row, column or sheet.
    private void ReadFormat(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        if (fields['E' - 'A'].Present)
        {
            _showFormulas = true;
        }

        if (fields['G' - 'A'].Present)
        {
            _hideGridlines = true;
        }

        if (fields['H' - 'A'].Present)
        {
            _hideHeadings = true;
        }

        if (fields['K' - 'A'].Present)
        {
            _thousands = true;
        }

        if (fields['N' - 'A'] is { Present: true } font && !SetFont(font.Value(buffer)))
        {
            Error(Cell);
        }

        if (fields['W' - 'A'] is { Present: true } width && !SetWidths(width.Value(buffer)))
        {
            Error(Cell);
        }

        // The format: D's letters for the whole sheet, else F's (6a.05).
        var sheet = fields['D' - 'A'];
        var letters = sheet.Present ? sheet : fields['F' - 'A'];
        int? format = null;
        ExcelAlignment? alignment = null;
        int sheetWidth = -1;
        if (letters.Present && !TryFormatLetters(letters.Value(buffer), sheet.Present, out format, out alignment, out sheetWidth))
        {
            Error(Cell);
        }

        if (fields['P' - 'A'] is { Present: true } picture)
        {
            if (TryNumber(picture.Value(buffer), 0, MaxPictures - 1, out int index) && index < _pictures.Count && _pictures[index] >= 0)
            {
                format = _pictures[index];
            }
            else
            {
                Error(Cell);
            }
        }

        var style = fields['S' - 'A'];
        ExcelRange target;
        if (fields['R' - 'A'] is { Present: true } rowField)
        {
            if (!TryNumber(rowField.Value(buffer), 1, MaxRow, out int row))
            {
                Error(Cell);
                return;
            }

            target = new ExcelRange(row - 1, 0, row - 1, MaxColumn - 1);
        }
        else if (fields['C' - 'A'] is { Present: true } columnField)
        {
            if (!TryNumber(columnField.Value(buffer), 1, MaxColumn, out int column))
            {
                Error(Cell);
                return;
            }

            target = new ExcelRange(0, column - 1, MaxRow - 1, column - 1);
        }
        else if (sheet.Present)
        {
            target = new ExcelRange(0, 0, MaxRow - 1, MaxColumn - 1);
            if (sheetWidth >= 0)
            {
                SetWidth(0, MaxColumn - 1, sheetWidth);
            }
        }
        else if (Cell is { } cell)
        {
            target = new ExcelRange(cell.Row, cell.Column, cell.Row, cell.Column);
        }
        else
        {
            return;
        }

        if (format is null && alignment is null && !style.Present)
        {
            return;
        }

        byte styleBits = style.Present ? StyleBits(style.Value(buffer)) : (byte)0;
        foreach (var cell in FormatCells(target))
        {
            if (format is { } number)
            {
                cell.NumberFormat = number;
            }

            if (alignment is { } align)
            {
                cell.Alignment = align;
            }

            if (style.Present)
            {
                SetStyle(cell, styleBits);
            }
        }
    }

    private IEnumerable<ExcelCell> FormatCells(ExcelRange target) => _table.FormatCells(target);

    // S's letters: D bold, I italic, L, R, T and B the borders; others are ignored.
    private static byte StyleBits(ReadOnlySpan<byte> letters)
    {
        byte bits = 0;
        foreach (byte letter in letters)
        {
            bits |= letter switch
            {
                (byte)'D' => 1 << 0,
                (byte)'I' => 1 << 1,
                (byte)'L' => 1 << 2,
                (byte)'R' => 1 << 3,
                (byte)'T' => 1 << 4,
                (byte)'B' => 1 << 5,
                _ => 0,
            };
        }

        return bits;
    }

    private static void SetStyle(ExcelCell cell, byte bits)
    {
        cell.Bold = (bits & 1 << 0) != 0;
        cell.Italic = (bits & 1 << 1) != 0;
        cell.LeftBorder = (bits & 1 << 2) != 0;
        cell.RightBorder = (bits & 1 << 3) != 0;
        cell.TopBorder = (bits & 1 << 4) != 0;
        cell.BottomBorder = (bits & 1 << 5) != 0;
    }

    // A format letter, decimals and an alignment letter (6a.05, 72.05, 72.06), and for the whole sheet a column width.
    private bool TryFormatLetters(ReadOnlySpan<byte> text, bool sheet, out int? format, out ExcelAlignment? alignment, out int width)
    {
        format = null;
        alignment = null;
        width = -1;
        if (text.IsEmpty)
        {
            return false;
        }

        byte letter = text[0];
        int at = 1;
        if (!TryDigits(text, ref at, 0, 127, out int decimals))
        {
            return false;
        }

        byte align = at < text.Length ? text[at++] : (byte)0;
        alignment = align switch
        {
            (byte)'C' => ExcelAlignment.Center,
            (byte)'G' => ExcelAlignment.General,
            (byte)'L' => ExcelAlignment.Left,
            (byte)'R' => ExcelAlignment.Right,
            (byte)'X' => ExcelAlignment.Fill,
            _ => null,
        };
        if (alignment is null && align is not (0 or (byte)'D' or (byte)'-'))
        {
            return false;
        }

        if (letter is not ((byte)'D' or (byte)'*'))
        {
            if (FormatText(letter, decimals) is not { } formatText)
            {
                return false;
            }

            format = _document.FindOrAddNumberFormat(formatText, _options.Version, ExcelLanguage.English, _options.ReadLanguage);
        }

        if (sheet)
        {
            // The whole sheet's letters must both say something, and a width follows.
            if (letter == 'D' || align == 'D' || !TryDigits(text, ref at, 0, short.MaxValue, out width))
            {
                width = -1;
                return false;
            }
        }

        return true;
    }

    // The format a letter stands for with so many decimals, thousands separated after F;K (72.05).
    private string? FormatText(byte letter, int decimals) => FormatText(letter, decimals, _thousands, _options.ReadLanguage.International);

    // The format Excel's import builds for a letter with so many decimals, thousands separated or not (72.05); null for
    // a letter that leaves the format as it is. Multiplan's binary codes stand for the same letters.
    internal static string? FormatText(byte letter, int decimals, bool thousands, ExcelInternational system)
    {
        string digits = decimals > 0 ? "0." + new string('0', decimals) : "0";
        string whole = thousands ? "#,##" + digits : digits;
        return letter switch
        {
            (byte)'C' or (byte)'$' => CurrencyText(whole, system),
            (byte)'E' => digits + "E+00",
            (byte)'F' or (byte)'I' => whole,
            (byte)'G' => "General",
            (byte)'%' => whole + "%",
            _ => null,
        };
    }

    /// <summary>
    /// A currency format an import builds, in American format text, laid out as the System lays out amounts (from Excel
    /// 1.01, docs/Import.md): the symbol before the number or after it, with the space it is written with, a zero before
    /// the decimal point or none, and a negative amount in parentheses or after a minus sign. In the United States
    /// <c>$#,##0.00 ;($#,##0.00)</c>; with the symbol after a space and a minus sign, <c>0.00\ $</c>. Excel builds the
    /// text in the System's characters and compiles it, so in 1.5 a space before the symbol is read as a thousands
    /// separator that scales the number, and 1.03 loses cells given such a format with decimals (docs/ExcelBugs.md):
    /// the library keeps the space a space.
    /// </summary>
    internal static string CurrencyText(string whole, ExcelInternational system)
    {
        var layout = system.CurrencyFormat;
        if ((layout & ExcelCurrencyFormat.LeadingZero) == 0)
        {
            int point = whole.IndexOf('.');
            int zero = (point < 0 ? whole.Length : point) - 1;
            whole = string.Concat(whole.AsSpan(0, zero), "#", whole.AsSpan(zero + 1));
        }

        string amount = (layout & ExcelCurrencyFormat.SymbolFirst) != 0
            ? "$" + (system.CurrencySpaceAfter ? "\\ " : "") + whole
            : whole + (system.CurrencySpaceBefore ? "\\ " : "") + "$";
        // With a minus sign the format has one section, so a negative amount gets its minus sign before the number
        // (`Intl Currency`: 0,00 F, -1234,50 F).
        return (layout & ExcelCurrencyFormat.MinusSign) != 0 ? amount : $"{amount} ;({amount})";
    }

    // N<font> <size>: the standard font, rescaling every column as FONT does.
    private bool SetFont(ReadOnlySpan<byte> text)
    {
        int at = 0;
        // Excel 1.5 takes any font number (`S Big Font`: 1024).
        if (!TryDigits(text, ref at, 0, _options.Version >= ExcelVersion.Excel150 ? short.MaxValue : MaxFont, out int font))
        {
            return false;
        }

        int start = at;
        while (at < text.Length && text[at] is (byte)' ' or Tab)
        {
            at++;
        }

        return at > start && TryDigits(text, ref at, MinFontSize, MaxFontSize, out int size) && at == text.Length
            && _document.State.SetStandardFont(font, size);
    }

    // W<first> <last> <width>: columns first to last so many characters wide.
    private bool SetWidths(ReadOnlySpan<byte> text)
    {
        int at = 0;
        if (!TryDigits(text, ref at, 1, MaxColumn, out int first) || at >= text.Length || text[at++] != ' '
            || !TryDigits(text, ref at, first, MaxColumn, out int last) || at >= text.Length || text[at++] != ' '
            || !TryDigits(text, ref at, 0, short.MaxValue, out int width) || at != text.Length)
        {
            return false;
        }

        SetWidth(first - 1, last - 1, width);
        return true;
    }

    private void SetWidth(int first, int last, int characters) => _table.SetWidth(first, last, characters);

    // P (6a.0a): a format the F records pick by number; P records with no P field (Multiplan's fonts) are skipped.
    private void ReadPicture(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        if (fields['P' - 'A'] is not { Present: true } picture)
        {
            return;
        }

        int index = -1;
        var text = picture.Value(buffer);
        if (text.Length <= MaxText)
        {
            try
            {
                index = _document.FindOrAddNumberFormat(MacText.GetString(text), _options.Version, ExcelLanguage.English, _options.ReadLanguage) ?? -1;
            }
            catch (FormatException)
            {
            }
        }

        if (index < 0)
        {
            Error();
        }

        _pictures.Add(index);
    }

    // O (6a.09): the workspace's settings and the document's type.
    private void ReadOptions(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        if (fields['A' - 'A'] is { Present: true } iteration)
        {
            _iteration = true;
            var text = iteration.Value(buffer);
            if (!text.IsEmpty)
            {
                int at = 0;
                if (TryDigits(text, ref at, 0, short.MaxValue, out int count) && at < text.Length && text[at] == ' '
                    && double.TryParse(text[(at + 1)..], System.Globalization.NumberStyles.AllowDecimalPoint | System.Globalization.NumberStyles.AllowExponent,
                        System.Globalization.CultureInfo.InvariantCulture, out double change))
                {
                    _maxIterations = count;
                    _maxChange = change;
                }
                else
                {
                    Error();
                }
            }
        }

        _protect |= fields['P' - 'A'].Present;
        _a1 = fields['L' - 'A'].Present;
        _manual |= fields['M' - 'A'].Present;
        _precisionAsDisplayed |= fields['R' - 'A'].Present;
        if (fields['E' - 'A'].Present)
        {
            if (HasShared())
            {
                Error();
            }
            else
            {
                _document.Kind = ExcelDocumentKind.MacroSheet;
            }
        }
    }

    private bool HasShared()
    {
        foreach (var cell in _document.Cells.NonEmptyCells)
        {
            if (cell.GetCell().Formula is { IsArrayFormula: true } or { IsTable: true })
            {
                return true;
            }
        }

        return false;
    }

    // Whether NN defines its name (`S NN 01`–`10`, `S NN L01`–`L06`), or the import stops in Excel's
    // "Name-reference conflict" dialog asking for another, which the importer takes as Cancel. Excel 1.00 checks the
    // name as R1C1 style reads it and skips one it refuses; a name reading as an A1 reference passes, and is defined
    // in an A1 workspace (O;L) but stops the import otherwise. From Excel 1.01 nothing is checked: an A1 workspace
    // takes any name (`1bad`, `a b`, `R1C1`), and any other stops the import at a name Excel would not take.
    private bool AcceptsName(string text)
    {
        bool excel15 = _options.Version >= ExcelVersion.Excel150;
        if (_options.Version < ExcelVersion.Excel101)
        {
            if (FormulaEvaluator.ReadsAsA1Reference(text) && !FormulaEvaluator.ReadsAsR1C1Reference(text, ExcelLanguage.English))
            {
                return _a1 ? true : throw NameConflict(text);
            }

            return CommandSession.IsLabelName(text, ExcelLanguage.English);
        }

        return _a1 || CommandSession.IsLabelName(text, ExcelLanguage.English, underscoreFirst: excel15) ? true : throw NameConflict(text);
    }

    private static ExcelFormatException NameConflict(string text) => new($"SYLK: cannot define the name {text}.");

    // NN (6a.08): a name and its R1C1 definition, its relative references counted from R1C1; on a macro sheet G makes
    // it a command macro, its first letter the shortcut key, and F a function macro.
    private void ReadName(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        var nameField = fields['N' - 'A'];
        var definitionField = fields['E' - 'A'];
        string? nameText = nameField.Present ? MacText.GetString(nameField.Value(buffer)) : null;
        if (nameText is not { Length: > 0 and <= MaxText } || !definitionField.Present || !AcceptsName(nameText))
        {
            Error(name: nameText);
            return;
        }

        string definition = WrapOffsets(MacText.GetString(definitionField.Value(buffer)));
        var name = _document.FindName(nameText);
        bool added = name is null;
        if (name is null)
        {
            // The name goes in first, so the names its definition adds come after it.
            name = new ExcelDefinedName(nameText);
            _document.Names.Add(name);
        }

        try
        {
            if (!R1C1Formula.TryToA1(definition, default, out string a1, out _, language: ExcelLanguage.English))
            {
                throw new ExcelFormulaSyntaxException("Not R1C1 text.", 0);
            }

            name.SetDefinition("=" + a1, default, _document, _options.Version, addNames: true, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            if (added)
            {
                _document.Names.Remove(name);
            }

            Error(name: nameText);
            return;
        }

        if (_document.Kind != ExcelDocumentKind.MacroSheet)
        {
            return;
        }

        // G's first character is the key, which must be a letter; a function macro's key is left over from memory.
        byte kind = 0;
        if (fields['G' - 'A'] is { Present: true } command)
        {
            var key = command.Value(buffer);
            if (!key.IsEmpty && !char.IsAsciiLetter((char)key[0]))
            {
                Error(name: nameText);
                return;
            }

            kind = CommandKind;
            name.RawShortcutKey = key.IsEmpty ? (byte)0 : key[0];
        }

        if (fields['F' - 'A'].Present)
        {
            kind |= FunctionKind;
        }

        if (kind != 0)
        {
            name.Flags |= ExcelNameFlags.Macro;
            name.RawMacroKind = kind;
        }
    }

    // A name's relative references are offsets from R1C1, which wrap round the sheet (R[-1] is R[+16383]), written as
    // offsets within it so they read from R1C1.
    private static string WrapOffsets(string text)
    {
        if (!text.Contains('['))
        {
            return text;
        }

        var output = new System.Text.StringBuilder(text.Length + 8);
        bool quoted = false;
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (c == '"')
            {
                quoted = !quoted;
            }

            if (!quoted && c == '[' && i > 0 && text[i - 1] is 'R' or 'r' or 'C' or 'c')
            {
                int end = text.IndexOf(']', i);
                if (end > i && int.TryParse(text.AsSpan(i + 1, end - i - 1), System.Globalization.NumberStyles.AllowLeadingSign,
                    System.Globalization.CultureInfo.InvariantCulture, out int offset))
                {
                    int size = text[i - 1] is 'R' or 'r' ? MaxRow : MaxColumn;
                    offset = ((offset % size) + size) % size;
                    output.Append('[').Append(offset).Append(']');
                    i = end;
                    continue;
                }
            }

            output.Append(c);
        }

        return output.ToString();
    }

    // NE (6a.06): a link to another document's cells, entered as a formula into the cells that use it.
    private void ReadExternalLink(ReadOnlySpan<Field> fields, ReadOnlySpan<byte> buffer)
    {
        if (_ignoreLinks)
        {
            return;
        }

        if (fields['F' - 'A'] is not { Present: true } file || fields['E' - 'A'] is not { Present: true } cells
            || fields['S' - 'A'] is not { Present: true } source
            || !TryArea(cells.Value(buffer), out var range))
        {
            Error(Cell);
            return;
        }

        string document = MacText.GetString(file.Value(buffer));
        var sourceText = source.Value(buffer);
        string reference = TryArea(sourceText, out _) ? $"'{document}'!{MacText.GetString(sourceText)}" : $"{document}!{MacText.GetString(sourceText)}";
        var anchor = new ExcelCellAddress(range.FirstRow, range.FirstColumn);
        if (range.FirstRow == range.LastRow && range.FirstColumn == range.LastColumn)
        {
            if (R1C1Formula.TryParse(reference, anchor, _document, addExternalDocuments: true, _options.Version, ExcelLanguage.English) is not { } formula)
            {
                Error(anchor);
                return;
            }

            Use(anchor.Row, anchor.Column);
            _document.Cells[anchor.Row, anchor.Column].SetFormula(formula);
            return;
        }

        try
        {
            if (!R1C1Formula.TryToA1(reference, anchor, out string a1, out _, language: ExcelLanguage.English))
            {
                throw new ExcelFormulaSyntaxException("Not R1C1 text.", 0);
            }

            Use(range.LastRow, range.LastColumn);
            _document.SetArrayFormula(range, a1, _options.Version, addExternalDocuments: true, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            Error(anchor);
        }
    }

    // An area as R1C1 text: R<r>C<c> or R<r>C<c>:R<r>C<c>.
    private static bool TryArea(ReadOnlySpan<byte> text, out ExcelRange range)
    {
        range = default;
        int colon = text.IndexOf((byte)':');
        if (!TryInput(colon < 0 ? text : text[..colon], out var first) || first is not { } start)
        {
            return false;
        }

        var end = start;
        if (colon >= 0)
        {
            if (!TryInput(text[(colon + 1)..], out var last) || last is not { } stop || stop.Row < start.Row || stop.Column < start.Column)
            {
                return false;
            }

            end = stop;
        }

        range = new ExcelRange(start.Row, start.Column, end.Row, end.Column);
        return true;
    }

    // After the last record (72.03, 72.02): every formula worked out row by row but the tables and the copies, then
    // the settings applied.
    private void Finish()
    {
        var state = _document.State;
        state.ReferenceStyle = _a1 ? ExcelReferenceStyle.A1 : ExcelReferenceStyle.R1C1;
        state.FullPrecision = !_precisionAsDisplayed;
        state.CalculationMode = _manual ? ExcelCalculationMode.Manual : ExcelCalculationMode.Automatic;
        state.Iteration = _iteration;
        if (_maxIterations is { } iterations)
        {
            state.MaxIterations = (ushort)iterations;
        }

        if (_maxChange is { } change)
        {
            state.MaxChange = change;
        }

        var window = _document.Windows[0];
        window.DisplayFormulas = _showFormulas;
        window.DisplayGridlines = !_hideGridlines;
        window.DisplayHeadings = !_hideHeadings;

        // A macro sheet is not calculated: its formulas keep 0.
        if (_document.Kind == ExcelDocumentKind.Worksheet)
        {
            new ExcelCalculator(_document, _options.Version) { TimeProvider = _options.TimeProvider, MissingDocumentsAreErrors = true }.Recalculate();
        }
        _table.Finish();

        if (_protect)
        {
            _document.Protect();
        }
    }

    // A record's code (6a.0b): ID, B, C, F, NN, NE, O, P or E; any other record is dropped.
    private enum RecordCode
    {
        Dropped,
        EndOfFile,
        Id,
        Bounds,
        Cell,
        Format,
        Name,
        ExternalLink,
        Options,
        Picture,
        End,
    }

    // A field of the record being read: where its unescaped value lies in the line buffer, and whether it was quoted.
    private readonly record struct Field(int Start, int Length, bool Quoted)
    {
        public bool Present => Length >= 0;

        public ReadOnlySpan<byte> Value(ReadOnlySpan<byte> buffer) => buffer.Slice(Start, Length);
    }

    // Splits a SYLK file into records and their fields, unescaping each field (6a.0b).
    private ref struct SylkReader(ReadOnlySpan<byte> data)
    {
        private readonly ReadOnlySpan<byte> _data = data;
        private int _at;
        private int _line = 1;

        public readonly int Remaining => _data.Length - _at;

        public RecordCode Next(scoped Span<byte> buffer, scoped Span<Field> fields, out int line, out bool badField, out bool repeated)
        {
            fields.Fill(new Field(0, -1, false));
            badField = repeated = false;

            // Blanks and line ends between records are skipped; each line end counts a line.
            while (_at < _data.Length && _data[_at] is (byte)' ' or Tab or Return or LineFeed)
            {
                if (_data[_at] is Return or LineFeed)
                {
                    _line++;
                }

                _at++;
            }

            line = _line;
            if (_at >= _data.Length)
            {
                return RecordCode.EndOfFile;
            }

            int lineEnd = _data[_at..].IndexOfAny(Return, LineFeed);
            lineEnd = lineEnd < 0 ? _data.Length : _at + lineEnd;
            var record = _data[_at..lineEnd];
            _at = lineEnd;

            // The code: one or two letters, then blanks, then ';' or the line's end.
            int length = record.Length >= 2 && (record[..2].SequenceEqual("ID"u8) || record[..2].SequenceEqual("NN"u8) || record[..2].SequenceEqual("NE"u8)) ? 2 : 1;
            var code = record[0] switch
            {
                (byte)'I' when length == 2 => RecordCode.Id,
                (byte)'N' when length == 2 && record[1] == 'N' => RecordCode.Name,
                (byte)'N' when length == 2 => RecordCode.ExternalLink,
                (byte)'B' => RecordCode.Bounds,
                (byte)'C' => RecordCode.Cell,
                (byte)'F' => RecordCode.Format,
                (byte)'O' => RecordCode.Options,
                (byte)'P' => RecordCode.Picture,
                (byte)'E' => RecordCode.End,
                _ => RecordCode.Dropped,
            };
            int at = length;
            while (at < record.Length && record[at] is (byte)' ' or Tab)
            {
                at++;
            }

            if (code == RecordCode.Dropped || (at < record.Length && record[at] != Semicolon))
            {
                return RecordCode.Dropped;
            }

            if (at >= record.Length)
            {
                return code;
            }

            // The fields after ';': a letter, then its value up to the next single ';'. ';;' is a ';' and ESC starts
            // an escape. A letter that is not A to Y starts a field that is ignored.
            int written = 0;
            at++;
            while (true)
            {
                // A record ending in a field's ';' leaves a field with no letter, which is an error.
                if (at >= record.Length)
                {
                    badField = true;
                    break;
                }

                byte letter = record[at++];
                int index = letter is >= (byte)'A' and <= (byte)'Y' ? letter - 'A' : -1;

                while (at < record.Length && record[at] is (byte)' ' or Tab)
                {
                    at++;
                }

                bool quoted = index == 'K' - 'A' && at < record.Length && record[at] == Quote;
                if (quoted)
                {
                    at++;
                }

                int start = written, trimmed = written;
                bool ended = false;
                while (at < record.Length)
                {
                    byte b = record[at++];
                    if (b == Semicolon)
                    {
                        if (at < record.Length && record[at] == Semicolon)
                        {
                            at++;
                            buffer[written++] = Semicolon;
                            trimmed = written;
                            continue;
                        }

                        ended = true;
                        break;
                    }

                    if (b == Escape)
                    {
                        if (TryEscape(record, ref at, out byte character))
                        {
                            buffer[written++] = character;
                            trimmed = written;
                        }
                        else
                        {
                            badField = true;
                        }

                        continue;
                    }

                    buffer[written++] = b;
                    if (b is not ((byte)' ' or Tab))
                    {
                        trimmed = written;
                    }
                }

                written = trimmed;
                int valueLength = written - start;
                if (quoted)
                {
                    if (valueLength > 0 && buffer[written - 1] == Quote)
                    {
                        valueLength--;
                    }
                    else
                    {
                        badField = true;
                    }
                }

                if (index >= 0)
                {
                    // A letter used twice drops the record, after its X and Y are read (`S Repeated Field`).
                    if (fields[index].Present)
                    {
                        repeated = true;
                    }
                    else
                    {
                        fields[index] = new Field(start, valueLength, quoted);
                    }
                }

                if (!ended)
                {
                    break;
                }
            }

            return code;
        }

        // An escape after ESC: a byte 0x20–0x2F and one 0x30–0x3F give the byte of their low nibbles; N and a letter
        // a character of Excel's tables, or N, an accent and its letter. A bad escape drops the ESC only.
        private static bool TryEscape(ReadOnlySpan<byte> record, ref int at, out byte character)
        {
            character = 0;
            if (at >= record.Length)
            {
                return false;
            }

            byte first = record[at];
            if (first is >= 0x20 and <= 0x2F)
            {
                if (at + 1 < record.Length && record[at + 1] is >= 0x30 and <= 0x3F)
                {
                    character = (byte)((first & 0x0F) << 4 | (record[at + 1] & 0x0F));
                    at += 2;
                    return true;
                }

                at++;
                return false;
            }

            if (first != 'N')
            {
                return false;
            }

            at++;
            if (at >= record.Length)
            {
                return false;
            }

            byte letter = record[at];
            if (SylkEscapes.IsAccent(letter))
            {
                at++;
                if (at < record.Length && SylkEscapes.TryGetCharacter(letter, record[at], out character))
                {
                    at++;
                    return true;
                }

                return false;
            }

            if (SylkEscapes.TryGetCharacter(0, letter, out character))
            {
                at++;
                return true;
            }

            return false;
        }
    }
}
