using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Import;

// Excel's Open reading a Multiplan document (67.00 in 1.00; docs/Import.md, "Multiplan"): a header, a main block of
// settings and offsets, and a data block holding the row and column formats, a table of cell offsets, the cells, the
// external copies and the names, all big-endian and addressed by 16-bit offsets into the data block.
internal sealed class MultiplanImporter
{
    // The header: Multiplan's magic word at 0, or its other one at 4, then a count of 4-byte entries to skip at 12. The
    // word after the entries is the main block's offset in the file.
    private const ushort Magic = 0x11AB, OtherMagic = 0x13E8;
    private const int HeaderLength = 14, OtherMagicOffset = 4, SkippedCountOffset = 12, SkippedEntryLength = 4;

    // The main block and the words Excel reads from it.
    private const int MainLength = 1000;
    private const int RowsOffset = 0x000, ColumnsOffset = 0x002, ColumnEdgesOffset = 0x084, ProtectedOffset = 0x3C6,
        PasswordOffset = 0x3C8, CommasOffset = 0x3CC, DisplayFormulasOffset = 0x3CE, CalculationOffset = 0x3D2,
        FormatsOffset = 0x3D6, FormatsEndOffset = 0x3D8, CopiesOffset = 0x3DA, CopiesEndOffset = 0x3DC,
        CellBaseOffset = 0x3DE, SharedBaseOffset = 0x3E2, NamesBaseOffset = 0x3E4, DataLengthOffset = 0x3E6;

    // The right edges of columns 1–63 in pixels: the widths of the first 63 columns.
    private const int ColumnEdgeCount = 63;

    // A row or column format: a word of format code, decimals, alignment and whether it is a row, then the index.
    private const int FormatEntryLength = 4;
    private const ushort RowFlag = 0x0020;

    // A cell record: the formula's length, the locked bit with the format code and decimals, then the shared bit with
    // the alignment and the value's type, then the value's length and the value.
    private const int CellHeaderLength = 4;
    private const byte LockedBit = 0x80, SharedBit = 0x40;
    private const int ConstantFormula = 1;

    // A shared value or formula: two bytes Excel does not read, then its length and its bytes.
    private const int SharedLengthOffset = 2, SharedDataOffset = 3;

    // An external copy: the source text's length, whether the source is an area instead, the offset of the source
    // document's name, the destination's rows and columns, four bytes not read, then the source.
    private const int CopyHeaderLength = 12, CopyNameBias = 8;

    // A name entry: a word of the name's length (bits 15–11) and its areas (bits 10–6), the areas, as many 4-byte
    // entries Excel does not read, then the name.
    private const int AreaLength = 4;

    // Excel's name-definition tokens (spec §11): a cell, an area, a memory function round several, and the union.
    private const byte DefinitionCell = 0x2C, DefinitionArea = 0x2D, DefinitionMemory = 0x2E, UnionToken = 0x10;

    private enum ValueType
    {
        Number = 0,
        Text = 1,
        Error = 2,
        Logical = 3,
    }

    // Multiplan's format codes and alignments in the order of SYLK's letters (6a.05, 72.06).
    private static ReadOnlySpan<byte> FormatLetters => "DCEFG$*%"u8;

    private static readonly ExcelAlignment?[] s_alignments =
        [null, ExcelAlignment.Center, ExcelAlignment.General, ExcelAlignment.Left, ExcelAlignment.Right, null, ExcelAlignment.Fill, null];

    private readonly ExcelDocument _document;
    private readonly ExcelImportOptions _options;
    private readonly ImportTable _table;
    private readonly MultiplanFormulaReader _formulas;
    private readonly List<ExcelImportError> _errors = [];
    private bool _commas;

    private MultiplanImporter(ExcelImportOptions options)
    {
        _options = options;
        _document = ExcelDocument.CreateWorksheet(_options.ReadLanguage);
        _table = new ImportTable(_document);
        _formulas = new MultiplanFormulaReader(options.Version);
    }

    public static ExcelDocument Read(ReadOnlySpan<byte> file, ExcelImportOptions options, out IReadOnlyList<ExcelImportError> errors)
    {
        var importer = new MultiplanImporter(options);
        var main = Blocks(file, out var data);
        importer.Read(main, data);
        errors = importer._errors;
        return importer._document;
    }

    private static ExcelFormatException InvalidFormat(string message) => new($"Multiplan: {message}");

    // The main block and the data block after it, as the header places them.
    private static ReadOnlySpan<byte> Blocks(ReadOnlySpan<byte> file, out ReadOnlySpan<byte> data)
    {
        if (file.Length < HeaderLength)
        {
            throw InvalidFormat("the file ends early.");
        }

        if (BinaryPrimitives.ReadUInt16BigEndian(file) != Magic && BinaryPrimitives.ReadUInt16BigEndian(file[OtherMagicOffset..]) != OtherMagic)
        {
            throw InvalidFormat("not a saved worksheet.");
        }

        int at = HeaderLength + SkippedEntryLength * BinaryPrimitives.ReadUInt16BigEndian(file[SkippedCountOffset..]);
        if (file.Length < at + sizeof(ushort))
        {
            throw InvalidFormat("the file ends early.");
        }

        int main = BinaryPrimitives.ReadUInt16BigEndian(file[at..]);
        if (file.Length < main + MainLength)
        {
            throw InvalidFormat("the file ends early.");
        }

        var mainBlock = file.Slice(main, MainLength);
        int dataLength = Word(mainBlock, DataLengthOffset);
        if (file.Length < main + MainLength + dataLength)
        {
            throw InvalidFormat("the file ends early.");
        }

        data = file.Slice(main + MainLength, dataLength);
        return mainBlock;
    }

    private static int Word(ReadOnlySpan<byte> block, int offset) => BinaryPrimitives.ReadUInt16BigEndian(block[offset..]);

    // A word of the data block, read as zeros past its end, as Excel reads on into memory.
    private static int DataWord(ReadOnlySpan<byte> data, int offset) => DataByte(data, offset) << 8 | DataByte(data, offset + 1);

    private static byte DataByte(ReadOnlySpan<byte> data, int offset) => (uint)offset < (uint)data.Length ? data[offset] : (byte)0;

    private void Read(ReadOnlySpan<byte> main, ReadOnlySpan<byte> data)
    {
        _commas = Word(main, CommasOffset) != 0;
        ReadRowColumnFormats(data, Word(main, FormatsOffset), Word(main, FormatsEndOffset));
        ReadNames(data, Word(main, NamesBaseOffset));
        ReadCells(main, data);
        ReadCopies(data, Word(main, CopiesOffset), Word(main, CopiesEndOffset));
        Finish(main);
    }

    // The row and column formats, given to whole rows and columns before any cell is read.
    private void ReadRowColumnFormats(ReadOnlySpan<byte> data, int start, int end)
    {
        for (int at = start; at < end; at += FormatEntryLength)
        {
            int word = DataWord(data, at);
            int index = DataByte(data, at + 2);
            var target = (word & RowFlag) != 0
                ? new ExcelRange(index, 0, index, ExcelCellGrid.MaxColumns - 1)
                : new ExcelRange(0, index, ExcelCellGrid.MaxRows - 1, index);
            ApplyFormat(target, word >> 13, (word >> 9) & 0x0F, (word >> 6) & 0x07, locked: null);
        }
    }

    // The names, before the cells whose formulas use them: an entry with no areas names a name without defining it, one
    // with an area defines it as that absolute area, and one with several as their union.
    private void ReadNames(ReadOnlySpan<byte> data, int namesBase)
    {
        Span<byte> definition = stackalloc byte[2 + 32 * (1 + 7)];
        for (int at = namesBase + 2; at < data.Length;)
        {
            int header = DataWord(data, at);
            int length = header >> 11, areas = (header >> 6) & 0x1F;
            int text = at + 2 + 2 * AreaLength * areas;
            string name = MacRoman.GetString(data.Slice(Math.Min(text, data.Length), Math.Max(0, Math.Min(length, data.Length - text))));
            var defined = _document.FindName(name);
            if (areas == 0)
            {
                if (defined is null)
                {
                    if (!CommandSession.IsLabelName(name, _options.ReadLanguage))
                    {
                        throw InvalidFormat($"cannot define the name {name}.");
                    }

                    defined = new ExcelDefinedName(name);
                    _document.Names.Add(defined);
                }
            }
            else
            {
                if (!CommandSession.IsLabelName(name, _options.ReadLanguage))
                {
                    throw InvalidFormat($"cannot define the name {name}.");
                }

                int written = 0;
                if (areas > 1)
                {
                    definition[written++] = DefinitionMemory;
                    written++;
                }

                for (int i = 0; i < areas; i++)
                {
                    int area = at + 2 + AreaLength * i;
                    byte firstRow = DataByte(data, area), lastRow = DataByte(data, area + 1);
                    int columns = DataWord(data, area + 2);
                    byte firstColumn = (byte)(columns >> 10), lastColumn = (byte)((columns >> 4) & 0x3F);
                    if (firstRow == lastRow && firstColumn == lastColumn)
                    {
                        definition[written++] = DefinitionCell;
                        definition[written++] = 0;
                        definition[written++] = firstRow;
                        definition[written++] = firstColumn;
                    }
                    else
                    {
                        definition[written++] = DefinitionArea;
                        definition[written++] = 0;
                        definition[written++] = firstRow;
                        definition[written++] = 0;
                        definition[written++] = lastRow;
                        definition[written++] = firstColumn;
                        definition[written++] = lastColumn;
                    }

                    if (i > 0)
                    {
                        definition[written++] = UnionToken;
                    }
                }

                if (areas > 1)
                {
                    definition[1] = (byte)(written - 2);
                }

                if (defined is null)
                {
                    defined = new ExcelDefinedName(name);
                    _document.Names.Add(defined);
                }

                defined.Definition = definition[..written].ToArray();
            }

            _formulas.AddName(at - namesBase, _document.Names.IndexOf(defined) + 1);
            at = text + length;
            at += at & 1;
        }
    }

    // The cell table: rows × columns offsets, a cell's record at the cell base plus its offset, 0 for an empty cell.
    private void ReadCells(ReadOnlySpan<byte> main, ReadOnlySpan<byte> data)
    {
        int rows = Word(main, RowsOffset), columns = Word(main, ColumnsOffset);
        if (rows > ExcelCellGrid.MaxRows || columns > ExcelCellGrid.MaxColumns)
        {
            throw InvalidFormat($"the cell table, {rows} rows by {columns} columns, is larger than a sheet.");
        }

        int table = Word(main, FormatsEndOffset), cellBase = Word(main, CellBaseOffset), sharedBase = Word(main, SharedBaseOffset);
        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                int offset = DataWord(data, table + 2 * (row * columns + column));
                if (offset != 0)
                {
                    ReadCell(data, cellBase + offset, sharedBase, new ExcelCellAddress(row, column));
                }
            }
        }
    }

    private void ReadCell(ReadOnlySpan<byte> data, int record, int sharedBase, ExcelCellAddress address)
    {
        int formulaLength = DataByte(data, record);
        byte formats = DataByte(data, record + 1), kind = DataByte(data, record + 2);
        int valueLength = DataByte(data, record + 3);
        int value = record + CellHeaderLength;
        bool shared = (kind & SharedBit) != 0;

        // The format and alignment first, whatever the cell holds. Excel writes them into the cell's place in the table,
        // and a place left as a new cell has it (General, locked) is no cell: the table ends at the last cell filled
        // (`M Refused`). So a record that leaves a cell blank and as new makes nothing.
        int code = (formats >> 4) & 0x07, alignment = (kind >> 2) & 0x07;
        bool locked = (formats & LockedBit) != 0;
        bool asNew = locked && FormatLetters[code] is (byte)'G' or (byte)'D' or (byte)'*'
            && s_alignments[alignment] is null or ExcelAlignment.General;
        if (!asNew)
        {
            Format();
        }

        if (formulaLength > ConstantFormula)
        {
            int formula = value + valueLength;
            if (shared)
            {
                formula += formula & 1;
                int entry = sharedBase + DataWord(data, formula);
                formulaLength = DataByte(data, entry + SharedLengthOffset);
                formula = entry + SharedDataOffset;
            }

            if (DataByte(data, formula) == 0)
            {
                return;
            }

            if (_formulas.TryTranslate(data, formula, formulaLength, address) is not { } translated)
            {
                _errors.Add(new ExcelImportError(0, address, null));
                return;
            }

            Fill();
            _document.Cells[address.Row, address.Column].SetFormula(translated);
            return;
        }

        if (shared)
        {
            int entry = sharedBase + DataWord(data, value);
            valueLength = DataByte(data, entry + SharedLengthOffset);
            value = entry + SharedDataOffset;
        }

        if (valueLength == 0)
        {
            return;
        }

        var type = (ValueType)(kind & 0x03);
        var constant = Constant(data, value, valueLength, type);
        Fill();
        var cell = _document.Cells[address.Row, address.Column];
        if (formulaLength == ConstantFormula)
        {
            // A formula whose one token is the value: =5, ="abc".
            cell.SetFormula(MultiplanFormulaReader.ConstantFormula(constant, type == ValueType.Logical ? DataByte(data, value) : (byte)0));
            return;
        }

        switch (constant.Kind)
        {
            case ExcelValueKind.Number when MultiplanFormulaReader.IsInteger(constant.Number):
                cell.SetInteger((ushort)constant.Number);
                break;
            default:
                cell.SetValue(constant);
                break;
        }

        void Format() => ApplyFormat(new ExcelRange(address.Row, address.Column, address.Row, address.Column), code, formats & 0x0F,
            alignment, locked);

        // Gives the cell content: the format a new cell already has is set then, as it overrides a row or column's.
        void Fill()
        {
            if (asNew)
            {
                Format();
            }

            _table.Use(address.Row, address.Column);
        }
    }

    // A value: a Multiplan number, text of its length, an error code Excel takes as its own, or a logical byte.
    private static ExcelValue Constant(ReadOnlySpan<byte> data, int at, int length, ValueType type)
    {
        switch (type)
        {
            case ValueType.Number:
                Span<byte> number = stackalloc byte[sizeof(double)];
                for (int i = 0; i < number.Length; i++)
                {
                    number[i] = DataByte(data, at + i);
                }

                return ExcelValue.FromNumber(MultiplanFormulaReader.ReadNumber(number));
            case ValueType.Text:
                Span<byte> text = stackalloc byte[length];
                for (int i = 0; i < length; i++)
                {
                    text[i] = DataByte(data, at + i);
                }

                return ExcelValue.FromText(MacRoman.GetString(text));
            case ValueType.Error:
                return ExcelValue.FromErrorCode(DataByte(data, at));
            default:
                return ExcelValue.FromBoolean(DataByte(data, at) != 0);
        }
    }

    // A format code, decimals and an alignment, given as the Format Number and Alignment commands give them; a cell's
    // record also sets its locked bit.
    private void ApplyFormat(ExcelRange target, int code, int decimals, int alignmentCode, bool? locked)
    {
        int? format = NumberFormat(code, decimals);
        var alignment = s_alignments[alignmentCode];
        foreach (var cell in _table.FormatCells(target))
        {
            if (format is { } number)
            {
                cell.NumberFormat = number;
            }

            if (alignment is { } align)
            {
                cell.Alignment = align;
            }

            if (locked is { } isLocked)
            {
                cell.IsLocked = isLocked;
            }
        }
    }

    // The number format a code builds (72.05), or null to leave the format as it is. When the document has no room for
    // it Excel tries again with two decimals (none stays none, and scientific always has two), thousands separated in
    // currency and not otherwise.
    private int? NumberFormat(int code, int decimals)
    {
        byte letter = FormatLetters[code];
        if (SylkImporter.FormatText(letter, decimals, _commas, _options.ReadLanguage.International) is not { } text)
        {
            return null;
        }

        bool currency = letter is (byte)'C' or (byte)'$';
        return _document.FindOrAddNumberFormat(text, _options.Version, ExcelLanguage.English, _options.ReadLanguage)
            ?? _document.FindOrAddNumberFormat(SylkImporter.FormatText(letter, letter == 'E' || decimals != 0 ? 2 : 0, currency, _options.ReadLanguage.International)!, _options.Version, ExcelLanguage.English, _options.ReadLanguage);
    }

    // The external copies: another document's cells entered as a formula, or an array formula over several cells, after
    // all the cells. One Excel cannot make is a warning naming no cell.
    private void ReadCopies(ReadOnlySpan<byte> data, int start, int namesTable)
    {
        for (int at = start; at < namesTable;)
        {
            int textLength = DataByte(data, at);
            bool isArea = DataByte(data, at + 1) != 0;
            int nameAt = namesTable + DataWord(data, at + 2) + CopyNameBias;
            var destination = new ExcelRange(DataByte(data, at + 4), DataWord(data, at + 6) >> 10,
                DataByte(data, at + 5), (DataWord(data, at + 6) >> 4) & 0x3F);
            int source = at + CopyHeaderLength;
            string reference = isArea
                ? AreaText(DataByte(data, source), DataByte(data, source + 1), DataByte(data, source + 2), DataByte(data, source + 3))
                : DataText(data, source, textLength);
            string document = DataText(data, nameAt + 1, DataByte(data, nameAt));
            Copy(WorksheetFunctions.QuotedDocument(document) + "!" + reference, destination);
            at += CopyHeaderLength + textLength;
            at += at & 1;
        }
    }

    private static string DataText(ReadOnlySpan<byte> data, int at, int length)
    {
        Span<byte> text = stackalloc byte[length];
        for (int i = 0; i < length; i++)
        {
            text[i] = DataByte(data, at + i);
        }

        return MacRoman.GetString(text);
    }

    private static string AreaText(int firstRow, int lastRow, int firstColumn, int lastColumn)
        => firstRow == lastRow && firstColumn == lastColumn
            ? $"R{firstRow + 1}C{firstColumn + 1}"
            : $"R{firstRow + 1}C{firstColumn + 1}:R{lastRow + 1}C{lastColumn + 1}";

    // The reference's text is built here in R1C1 style with R and C (AreaText), so it is read in English whatever the
    // language: the French 1.01 reads `M External`'s Third R5C3 as =Third!$C$5, not a name.
    private void Copy(string reference, ExcelRange destination)
    {
        if (destination.LastRow < destination.FirstRow || destination.LastColumn < destination.FirstColumn)
        {
            // A damaged file's copy whose last cell comes before its first: it is reported like one that cannot be
            // entered.
            _errors.Add(new ExcelImportError(0, null, null));
            return;
        }

        var anchor = new ExcelCellAddress(destination.FirstRow, destination.FirstColumn);
        if (destination.FirstRow == destination.LastRow && destination.FirstColumn == destination.LastColumn)
        {
            if (R1C1Formula.TryParse(reference, anchor, _document, addExternalDocuments: true, _options.Version, ExcelLanguage.English) is not { } formula)
            {
                _errors.Add(new ExcelImportError(0, null, null));
                return;
            }

            _table.Use(anchor.Row, anchor.Column);
            _document.Cells[anchor.Row, anchor.Column].SetFormula(formula);
            return;
        }

        try
        {
            if (!R1C1Formula.TryToA1(reference, anchor, out string a1, out _, language: ExcelLanguage.English))
            {
                throw new ExcelFormulaSyntaxException("Not R1C1 text.", 0);
            }

            _table.Use(destination.LastRow, destination.LastColumn);
            _document.SetArrayFormula(destination, a1, _options.Version, addExternalDocuments: true, ExcelLanguage.English);
        }
        catch (ExcelFormulaSyntaxException)
        {
            _errors.Add(new ExcelImportError(0, null, null));
        }
    }

    // After the cells: every formula worked out, the undefined names nothing uses dropped, then the settings: R1C1
    // references and full precision, the file's calculation mode, column widths, display of formulas and protection,
    // which also hides the gridlines and headings.
    private void Finish(ReadOnlySpan<byte> main)
    {
        new ExcelCalculator(_document, _options.Version) { TimeProvider = _options.TimeProvider, MissingDocumentsAreErrors = true }.Recalculate();
        _document.RemoveUnusedNames(language: _options.ReadLanguage);
        _table.Finish();

        var state = _document.State;
        state.ReferenceStyle = ExcelReferenceStyle.R1C1;
        state.FullPrecision = true;
        state.CalculationMode = (ExcelCalculationMode)(short)Word(main, CalculationOffset);
        int edge = 0;
        for (int column = 0; column < ColumnEdgeCount; column++)
        {
            int next = Word(main, ColumnEdgesOffset + 2 * column);
            state.SetColumnWidth(column, (ushort)(next - edge));
            edge = next;
        }

        bool isProtected = Word(main, ProtectedOffset) != 0;
        var window = _document.Windows[0];
        window.DisplayFormulas = Word(main, DisplayFormulasOffset) != 0;
        window.DisplayGridlines = !isProtected;
        window.DisplayHeadings = !isProtected;
        state.IsProtected = isProtected;
        state.PasswordHash = (ushort)Word(main, PasswordOffset);
    }
}
