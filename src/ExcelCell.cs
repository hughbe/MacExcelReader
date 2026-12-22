using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A cell: one entry of the cell table (spec §9) and, for numbers, text and formulas, its cell data (spec §12).
/// </summary>
public sealed class ExcelCell
{
    // Raw cell-table words. For types with cell data, word 0 and the top nibble of word 1 hold the
    // data offset and are recomputed on write; for other types they are kept as read.
    internal ushort Word0;
    internal ushort Word1;
    internal ushort Word2 = 0x4000;

    // The second word as written: for a formula, with the type its current value gives.
    internal ushort TableWord1 => _payload is ExcelFormula ? CellWords.WithType(Word1, Type) : Word1;

    /// <summary>
    /// Whether the cell's content or formats have changed since it was created, so the writer cannot copy its file
    /// bytes. Reading never sets it.
    /// </summary>
    internal bool Edited { get; private set; }

    // The value: a string or an ExcelFormula; or, until first access, the file buffer
    // the number, text or formula record is read from at DataOffset. Numbers are never cached, so
    // reading them does not allocate. A reader decoding text or a formula publishes it with a compare-and-swap, so
    // threads reading at once agree on one string or formula (DecodeText, DecodeFormula).
    private object? _payload;

    // While _payload is the file buffer, the offset of the cell's data in it; for a number set with SetNumber, the
    // number's bits, kept out of _payload so that setting it does not box. A cell never needs both, so they share
    // the field and a cell is no larger for either.
    private long _data;

    private int DataOffset => (int)_data;

    // The grid the cell belongs to and its place in it, row << 8 | column, which it tells before its content changes
    // (ExcelCellGrid.Journal); null for a cell outside any grid.
    private ExcelCellGrid? _grid;
    private int _key;

    // The cell's place in the grid it belongs to.
    internal ExcelCellAddress GridAddress => CellKey.Address(_key);

    private double StoredNumber => BitConverter.Int64BitsToDouble(_data);

    // An empty, locked cell. Cells belong to a grid, which creates them (ExcelCellGrid's indexer).
    internal ExcelCell()
    {
    }

    internal ExcelCell(ushort word0, ushort word1, ushort word2)
    {
        Word0 = word0;
        Word1 = word1;
        Word2 = word2;
    }

    // Puts the cell in its grid, which it tells of changes to its content.
    internal void Attach(ExcelCellGrid grid, int row, int column)
    {
        _grid = grid;
        _key = CellKey.Of(row, column);
    }

    // Tells the grid the cell's content is about to change; formula says whether the cell will hold a formula after.
    private void Changing(bool formula = false)
    {
        Edited = true;
        _grid?.CellChanging(_key, this, formula || Type is ExcelCellType.Formula or ExcelCellType.NumericFormula);
    }

    // Its formula, read from the file, is about to change (ExcelFormula.SetResult, renumbering its names).
    internal void FormulaChanging() => FormatsChanging();

    // Tells the grid the cell's formats are about to change.
    private void FormatsChanging()
    {
        Edited = true;
        _grid?.CellFormatsChanging(_key);
    }

    /// <summary>The fingerprint of an empty cell's content (<see cref="ContentFingerprint"/>).</summary>
    internal const ulong EmptyFingerprint = 0;

    /// <summary>
    /// A fingerprint of what the cell holds, apart from its formats and a formula's result: its type and a constant's
    /// value, or a formula's expression and fix-ups (which hold an array formula's or table's shared expression or
    /// inputs, and array constants). <see cref="EmptyFingerprint"/> for an empty cell.
    /// </summary>
    internal ulong ContentFingerprint()
    {
        var type = Type;
        if (type == ExcelCellType.Empty)
        {
            return EmptyFingerprint;
        }

        var hash = new Fnv1a();
        hash.Add((byte)type);
        if (Formula is { } formula)
        {
            hash.Add(formula.Expression);
            hash.Add(formula.Fixups);
        }
        else
        {
            hash.Add((ulong)Value.GetHashCode());
        }

        return hash.Value == EmptyFingerprint ? 1 : hash.Value;
    }

    /// <summary>
    /// Gets the cell type.
    /// </summary>
    public ExcelCellType Type
    {
        get
        {
            // A formula's type follows its current value, which ExcelFormula.SetResult can change after the formula
            // is set: type 5 for a number, 6 for anything else (spec §9, §12.4). TableWord1 writes it.
            return _payload is ExcelFormula formula
                ? formula.HasNumericResult ? ExcelCellType.NumericFormula : ExcelCellType.Formula
                : CellWords.Type(Word1);
        }

        private set => Word1 = CellWords.WithType(Word1, value);
    }

    /// <summary>
    /// Gets whether the cell has a value.
    /// </summary>
    public bool HasValue => Type != ExcelCellType.Empty;

    /// <summary>
    /// Gets the integer value of an <see cref="ExcelCellType.Integer"/> cell: 0–65535.
    /// </summary>
    public ushort IntegerValue => Type == ExcelCellType.Integer
        ? Word0
        : throw new InvalidOperationException("The cell is not an integer cell.");

    /// <summary>
    /// Gets whether a <see cref="ExcelCellType.BooleanOrError"/> cell holds an error rather than TRUE or FALSE.
    /// </summary>
    public bool IsError => Type == ExcelCellType.BooleanOrError && (Word0 >> 8) != 0;

    /// <summary>
    /// Gets the value of a <see cref="ExcelCellType.BooleanOrError"/> cell that holds TRUE or FALSE.
    /// </summary>
    public bool BooleanValue => Type == ExcelCellType.BooleanOrError && !IsError
        ? (Word0 & 0xFF) != 0
        : throw new InvalidOperationException("The cell is not a TRUE or FALSE cell.");

    /// <summary>
    /// Gets the error held by a <see cref="ExcelCellType.BooleanOrError"/> cell that holds one.
    /// </summary>
    public ExcelError Error => IsError
        ? (ExcelError)(byte)Word0
        : throw new InvalidOperationException("The cell is not an error cell.");

    /// <summary>
    /// Gets the value of a <see cref="ExcelCellType.Number"/> cell.
    /// </summary>
    public double NumberValue => Type == ExcelCellType.Number
        ? ReadNumber()
        : throw new InvalidOperationException("The cell is not a number cell.");

    private double ReadNumber() => _payload is byte[] source ? ReadLazyDouble(source) : StoredNumber;

    private double ReadLazyDouble(byte[] source)
    {
        if ((uint)DataOffset > (uint)source.Length || source.Length - DataOffset < 8)
        {
            throw new ExcelFormatException($"A numeric cell's data at file offset {DataOffset} runs past the end of the file.");
        }

        return System.Buffers.Binary.BinaryPrimitives.ReadDoubleBigEndian(source.AsSpan(DataOffset));
    }

    /// <summary>
    /// Gets the numeric value of an integer, number or numeric-formula cell without allocating.
    /// </summary>
    /// <returns>True if the cell has a numeric value.</returns>
    public bool TryGetNumber(out double value)
    {
        switch (Type)
        {
            case ExcelCellType.Integer:
                value = Word0;
                return true;
            case ExcelCellType.Number:
                value = ReadNumber();
                return true;
            case ExcelCellType.NumericFormula:
                // The formula's value is the first 8 bytes of its record.
                value = _payload is byte[] source
                    ? ReadLazyDouble(source)
                    : DecodeFormula().Result.Number;
                return true;
            default:
                value = 0;
                return false;
        }
    }

    /// <summary>
    /// Gets whether a text or formula value is still undecoded (it is decoded on first access).
    /// </summary>
    internal bool IsLazy => _payload is byte[];

    /// <summary>
    /// Gets the value of a <see cref="ExcelCellType.Text"/> cell.
    /// </summary>
    public string TextValue => Type == ExcelCellType.Text
        ? DecodeText()
        : throw new InvalidOperationException("The cell is not a text cell.");

    private string DecodeText()
    {
        if (_payload is byte[] source)
        {
            if (DataOffset >= source.Length || DataOffset + 1 + source[DataOffset] > source.Length)
            {
                throw new ExcelFormatException($"A text cell's data at file offset {DataOffset} runs past the end of the file.");
            }

            return Publish(source, MacText.GetString(source.AsSpan(DataOffset + 1, source[DataOffset])));
        }

        return (string?)_payload ?? string.Empty;
    }

    private ExcelFormula DecodeFormula()
    {
        if (_payload is byte[] source)
        {
            var formula = ExcelFormula.Read(source, DataOffset);
            formula.Owner = this;
            return Publish(source, formula);
        }

        return (ExcelFormula)_payload!;
    }

    // Replaces the file buffer with what was decoded from it, unless another thread got there first, and gives
    // whichever is kept.
    private T Publish<T>(byte[] source, T decoded)
        where T : class
        => Interlocked.CompareExchange(ref _payload, decoded, source) is T kept ? kept : decoded;

    /// <summary>
    /// Gets the formula of a formula cell, or null.
    /// </summary>
    public ExcelFormula? Formula => Type is ExcelCellType.Formula or ExcelCellType.NumericFormula ? DecodeFormula() : null;

    /// <summary>
    /// Gets the cell's value: a number (integer and number cells), text, TRUE or FALSE, an error, a formula's
    /// current value, or <see cref="ExcelValue.Empty"/>. Reading it does not allocate, apart from decoding text.
    /// </summary>
    public ExcelValue Value => Type switch
    {
        ExcelCellType.Integer => ExcelValue.FromNumber(Word0),
        ExcelCellType.BooleanOrError => IsError ? ExcelValue.FromErrorCode((byte)Word0) : ExcelValue.FromBoolean(BooleanValue),
        ExcelCellType.Number => ExcelValue.FromNumber(ReadNumber()),
        ExcelCellType.Text => ExcelValue.FromText(DecodeText()),
        ExcelCellType.NumericFormula or ExcelCellType.Formula => _payload is byte[] source
            ? ExcelFormula.ReadResult(source.AsSpan(DataOffset))
            : DecodeFormula().Result,
        _ => ExcelValue.Empty,
    };

    /// <summary>
    /// Makes the cell an integer cell.
    /// </summary>
    public void SetInteger(ushort value)
    {
        Changing();
        ClearValue();
        Type = ExcelCellType.Integer;
        Word0 = value;
    }

    /// <summary>
    /// Makes the cell a constant TRUE or FALSE, as Excel stores one typed into a cell.
    /// </summary>
    public void SetBoolean(bool value)
    {
        Changing();
        ClearValue();
        Type = ExcelCellType.BooleanOrError;
        Word0 = value ? (ushort)1 : (ushort)0;
    }

    /// <summary>
    /// Makes the cell a constant error value, as Excel stores one typed into a cell.
    /// </summary>
    public void SetError(ExcelError error)
    {
        if (!Enum.IsDefined(error))
        {
            throw new ArgumentOutOfRangeException(nameof(error), error, "Not an Excel error.");
        }

        SetErrorCode((byte)error);
    }

    // Stores an error code as it came, which may be one Excel does not define: a value read from a cell or a damaged
    // file keeps its code, as Excel copies the byte.
    private void SetErrorCode(byte code)
    {
        Changing();
        ClearValue();
        Type = ExcelCellType.BooleanOrError;
        Word0 = (ushort)(0x100 | code);
    }

    /// <summary>
    /// Makes the cell a number cell.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is infinite or not a number, which Excel never
    /// stores: a formula that overflows gives <c>#NUM!</c> (spec §12.1).</exception>
    public void SetNumber(double value)
    {
        if (!double.IsFinite(value))
        {
            throw new ArgumentOutOfRangeException(nameof(value), value, "Excel numbers are finite: it gives #NUM! for an overflow.");
        }

        Changing();
        ClearValue();
        Type = ExcelCellType.Number;
        _data = BitConverter.DoubleToInt64Bits(value);
    }

    /// <summary>
    /// Sets a constant value as Excel stores one typed into the cell: a whole number from 0 to 65535 in the compact
    /// integer form, any other number (negative ones included) as a number, and text, TRUE, FALSE or an error as
    /// themselves. The empty value clears the cell, keeping its formatting.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is an infinite or not-a-number number.</exception>
    public void SetValue(ExcelValue value)
    {
        switch (value.Kind)
        {
            case ExcelValueKind.Number:
                double number = value.Number;
                if (number == Math.Floor(number) && number >= 0 && number <= ushort.MaxValue && !double.IsNegative(number))
                {
                    SetInteger((ushort)number);
                }
                else
                {
                    SetNumber(number);
                }

                break;
            case ExcelValueKind.Text:
                SetText(value.Text);
                break;
            case ExcelValueKind.Boolean:
                SetBoolean(value.Boolean);
                break;
            case ExcelValueKind.Error:
                SetErrorCode((byte)value.Error);
                break;
            default:
                Clear();
                break;
        }
    }

    /// <summary>
    /// Makes the cell a text cell. The text must encode to at most 255 Mac OS Roman bytes.
    /// </summary>
    public void SetText(string value)
    {
        ArgumentNullException.ThrowIfNull(value);
        if (value.Length > 255)   // Mac OS Roman has one byte per character
        {
            throw new ArgumentException("Cell text cannot be longer than 255 characters.", nameof(value));
        }

        Changing();
        ClearValue();
        Type = ExcelCellType.Text;
        _payload = value;
    }

    /// <summary>
    /// Makes the cell a formula cell.
    /// </summary>
    public void SetFormula(ExcelFormula formula)
    {
        ArgumentNullException.ThrowIfNull(formula);
        Changing(formula: true);
        ClearValue();
        _payload = formula;
        Type = formula.HasNumericResult ? ExcelCellType.NumericFormula : ExcelCellType.Formula;
    }

    // Takes another cell's value and formatting (a formula object is shared: replace it to change it).
    internal void CopyFrom(ExcelCell source)
    {
        Changing(formula: source.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula);
        Word0 = source.Word0;
        Word1 = source.Word1;
        Word2 = source.Word2;
        _payload = source._payload;
        _data = source._data;
    }

    // Takes another cell's formatting (number format, alignment, style, borders, protection), keeping this cell's value.
    internal void CopyFormatsFrom(ExcelCell source)
    {
        FormatsChanging();
        const ushort formats = CellWords.AlignmentMask | CellWords.NumberFormatMask;
        const ushort arrayFunction = 1 << CellWords.ArrayFunctionBit;
        Word1 = (ushort)((Word1 & ~formats) | (source.Word1 & formats));
        Word2 = (ushort)((Word2 & arrayFunction) | (source.Word2 & ~arrayFunction));
    }

    // Whether the cell has formatting other than a new cell's (General, no style or borders, locked, not hidden).
    internal bool HasFormats
        => (Word1 & (CellWords.AlignmentMask | CellWords.NumberFormatMask)) != 0
            || (Word2 & ~(1 << CellWords.ArrayFunctionBit)) != (1 << CellWords.LockedBit);

    // Puts the formatting back to a new cell's: General, no style or borders, locked.
    internal void ClearFormats()
    {
        FormatsChanging();
        Word1 &= unchecked((ushort)~(CellWords.AlignmentMask | CellWords.NumberFormatMask));
        Word2 = (ushort)((Word2 & (1 << CellWords.ArrayFunctionBit)) | (1 << CellWords.LockedBit));
    }

    /// <summary>
    /// Removes the cell's value, keeping its formatting.
    /// </summary>
    public void Clear()
    {
        Changing();
        ClearValue();
        Word0 = 0;
        Word1 &= 0x01FF;
    }

    private void ClearValue()
    {
        _payload = null;
        _data = 0;
        Type = ExcelCellType.Empty;
        Word0 = 0;
        Word1 &= 0x0FFF;
    }

    /// <summary>
    /// Points a number, text or formula cell at its data in the file buffer; it is decoded on first access.
    /// </summary>
    internal void LoadLazy(byte[] source, int dataOffset)
    {
        _payload = source;
        _data = dataOffset;
    }

    /// <summary>
    /// Gets or sets the number format index (0 = General; 0–63).
    /// </summary>
    public int NumberFormat
    {
        get => CellWords.NumberFormat(Word1);
        set
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value);
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 63);
            FormatsChanging();
            Word1 = CellWords.WithNumberFormat(Word1, value);
        }
    }

    /// <summary>
    /// Gets or sets the alignment.
    /// </summary>
    public ExcelAlignment Alignment
    {
        get => CellWords.Alignment(Word1);
        set
        {
            FormatsChanging();
            Word1 = CellWords.WithAlignment(Word1, value);
        }
    }

    private bool GetFlag(int bit) => CellWords.Has(Word2, bit);

    private void SetFlag(int bit, bool value)
    {
        FormatsChanging();
        Word2 = (ushort)(value ? Word2 | (1 << bit) : Word2 & ~(1 << bit));
    }

    /// <summary>Gets or sets whether the cell is hidden when the document is protected.</summary>
    public bool IsHidden { get => GetFlag(CellWords.HiddenBit); set => SetFlag(CellWords.HiddenBit, value); }

    /// <summary>Gets or sets whether the cell is locked when the document is protected.</summary>
    public bool IsLocked { get => GetFlag(CellWords.LockedBit); set => SetFlag(CellWords.LockedBit, value); }

    /// <summary>Gets or sets whether the cell's formula uses an array-valued function.</summary>
    public bool UsesArrayFunction { get => GetFlag(CellWords.ArrayFunctionBit); set => SetFlag(CellWords.ArrayFunctionBit, value); }

    /// <summary>Gets or sets the bottom border.</summary>
    public bool BottomBorder { get => GetFlag(CellWords.BottomBorderBit); set => SetFlag(CellWords.BottomBorderBit, value); }

    /// <summary>Gets or sets the top border.</summary>
    public bool TopBorder { get => GetFlag(CellWords.TopBorderBit); set => SetFlag(CellWords.TopBorderBit, value); }

    /// <summary>Gets or sets the right border.</summary>
    public bool RightBorder { get => GetFlag(CellWords.RightBorderBit); set => SetFlag(CellWords.RightBorderBit, value); }

    /// <summary>Gets or sets the left border.</summary>
    public bool LeftBorder { get => GetFlag(CellWords.LeftBorderBit); set => SetFlag(CellWords.LeftBorderBit, value); }

    /// <summary>Gets or sets italic.</summary>
    public bool Italic { get => GetFlag(CellWords.ItalicBit); set => SetFlag(CellWords.ItalicBit, value); }

    /// <summary>Gets or sets bold.</summary>
    public bool Bold { get => GetFlag(CellWords.BoldBit); set => SetFlag(CellWords.BoldBit, value); }

    /// <summary>
    /// Gets the raw attribute word (the third cell-table word).
    /// </summary>
    public ushort RawAttributes => Word2;

    /// <inheritdoc/>
    public override string ToString() => Type switch
    {
        ExcelCellType.Empty => string.Empty,
        _ => Value.ToString(),
    };
}
