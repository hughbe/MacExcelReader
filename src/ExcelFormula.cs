using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A formula record (spec §12.3): the current value, the parsed expression and the fix-ups that follow it.
/// </summary>
/// <remarks>
/// The record is held as a single byte array in its on-disk layout:
/// value (8) · reserved (3) · column (1) · row word (2) · expression length (1) · expression ·
/// text result (if any) · fix-ups.
/// </remarks>
public sealed class ExcelFormula
{
    private const int ExpressionOffset = 15;

    // The record: a slice of the file for a formula read from one, until SetResult or renumbering its names needs a
    // copy of its own.
    private readonly ReadOnlyMemory<byte> _source;
    private byte[]? _owned;

    private ReadOnlySpan<byte> Record => _owned ?? _source.Span;

    private Span<byte> Writable
    {
        get
        {
            if (_owned is null)
            {
                // The file's bytes no longer stand for the formula: its cell cannot be copied from the file.
                Owner?.FormulaChanging();
                _owned = _source.ToArray();
            }

            return _owned;
        }
    }

    private readonly int _fixupsOffset;

    // The cell a formula read from a file was decoded for, told when the formula first changes.
    internal ExcelCell? Owner { get; set; }

    // Offset of a text result in the record, or -1 once SetResult replaces it; and the text, decoded from there on
    // first use (and published with a compare-and-swap, so threads reading at once agree on it) or set.
    private int _rawTextOffset = -1;
    private string? _text;

    /// <summary>
    /// Creates a formula from a parsed expression.
    /// </summary>
    /// <param name="expression">The parsed expression (spec §15), at most 255 bytes.</param>
    /// <param name="fixups">
    /// The fix-up bytes that follow the expression (spec §12.5): one word per name token (its 1-based
    /// index in the name list) and per external-sheet token, in token order. Empty if none are needed.
    /// </param>
    public ExcelFormula(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups = default)
        : this(Validate(expression), fixups, compiled: true)
    {
    }

    private static ReadOnlySpan<byte> Validate(ReadOnlySpan<byte> expression)
    {
        if (expression.Length > 255)
        {
            throw new ArgumentException("An expression cannot be longer than 255 bytes.", nameof(expression));
        }

        _ = FormulaTokens.CountTokens(expression);
        return expression;
    }

    // A formula from the compiler, whose tokens need no checking.
    internal static ExcelFormula FromCompiled(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups)
        => new(expression, fixups, compiled: true);

    private ExcelFormula(ReadOnlySpan<byte> expression, ReadOnlySpan<byte> fixups, bool compiled)
    {
        var record = new byte[ExpressionOffset + expression.Length + fixups.Length];
        record[14] = (byte)expression.Length;
        expression.CopyTo(record.AsSpan(ExpressionOffset));
        _fixupsOffset = ExpressionOffset + expression.Length;
        fixups.CopyTo(record.AsSpan(_fixupsOffset));
        _owned = record;
    }

    private ExcelFormula(ReadOnlyMemory<byte> record, int fixupsOffset, int rawTextOffset)
    {
        _source = record;
        _fixupsOffset = fixupsOffset;
        _rawTextOffset = rawTextOffset;
    }

    /// <summary>Gets the parsed expression.</summary>
    public ReadOnlySpan<byte> Expression => Record.Slice(ExpressionOffset, Record[14]);

    /// <summary>Gets the raw fix-up bytes that follow the expression (and the text result, if any).</summary>
    public ReadOnlySpan<byte> Fixups => Record.Slice(_fixupsOffset);

    /// <summary>
    /// Gets bytes 8–10 of the record: the formula's link in Excel's list of formulas waiting to be recalculated
    /// (spec §12.3). Open puts a formula whose first two bytes here are neither <c>00 00</c> nor <c>FF FE</c> back on
    /// the list, so Excel recalculates it as soon as the file is open; formulas the library creates have zeros.
    /// </summary>
    public ReadOnlySpan<byte> Reserved => Record.Slice(8, 3);

    /// <summary>Gets the column stored in the record (the writer replaces it with the cell's column).</summary>
    public byte StoredColumn => Record[11];

    /// <summary>Gets the row word stored in the record: the row in bits 13–0 and two flags in bits 15–14.</summary>
    public ushort StoredRowWord => BinaryPrimitives.ReadUInt16BigEndian(Record.Slice(12));

    /// <summary>Gets the raw 8 value bytes.</summary>
    public ReadOnlySpan<byte> RawValue => Record.Slice(0, 8);

    // Whether the current value is a number: the first two value bytes are not FF FF (spec §12.4).
    internal bool HasNumericResult => Record[0] != 0xFF || Record[1] != 0xFF;

    private bool IsTextResult => Record[0] == 0xFF && Record[1] == 0xFF && Record[2] == 0;

    private string? TextResult
    {
        get
        {
            if (_rawTextOffset >= 0 && _text is null)
            {
                string text = MacText.GetString(Record.Slice(_rawTextOffset + 1, Record[_rawTextOffset]));
                return Interlocked.CompareExchange(ref _text, text, null) ?? text;
            }

            return _text;
        }
    }

    /// <summary>Gets the formula's current value: what Excel last calculated, and shows.</summary>
    public ExcelValue Result => ExcelValue.FromFormulaBytes(RawValue, IsTextResult ? TextResult : null);

    /// <summary>
    /// Sets the current value: a number, text, TRUE or FALSE, or an error (<see cref="ExcelValue.FromError"/>).
    /// The library does not calculate, so this is the value Excel shows until it recalculates.
    /// </summary>
    /// <exception cref="ArgumentException">The value is empty, which a formula cannot have, text longer than 255
    /// characters, or a number that is infinite or not a number.</exception>
    public void SetResult(ExcelValue value)
    {
        if (value.Kind == ExcelValueKind.Text)
        {
            PascalText.Check(value.Text, nameof(value));
        }
        else if (value.Kind == ExcelValueKind.Number && !double.IsFinite(value.Number))
        {
            throw new ArgumentOutOfRangeException(nameof(value), value.Number, "Excel numbers are finite: it gives #NUM! for an overflow.");
        }

        StoreResult(value);
    }

    // Stores a calculated value. Excel never makes an infinity or NaN, but a formula that copies one from a cell that
    // holds it (docs/ExcelBugs.md) gives it, and Excel stores the bytes as they came.
    internal void StoreResult(ExcelValue value)
    {
        value.WriteFormulaBytes(Writable[..8]);
        _rawTextOffset = -1;
        _text = value.Kind == ExcelValueKind.Text ? value.Text : null;
    }

    /// <summary>
    /// Decodes the current value of a formula record in a file without creating the formula (spec §12.3).
    /// </summary>
    internal static ExcelValue ReadResult(ReadOnlySpan<byte> record)
    {
        if (record.Length < ExpressionOffset)
        {
            throw new ExcelFormatException("A formula record runs past the end of the file.");
        }

        string? text = null;
        if (record[0] == 0xFF && record[1] == 0xFF && record[2] == 0)
        {
            int at = ExpressionOffset + record[14];
            if (at >= record.Length || at + 1 + record[at] > record.Length)
            {
                throw new ExcelFormatException("A formula's text result runs past the end of the file.");
            }

            text = MacText.GetString(record.Slice(at + 1, record[at]));
        }

        return ExcelValue.FromFormulaBytes(record, text);
    }

    /// <summary>
    /// Compiles A1-style formula text, such as <c>=SUM($A$1:$A$5)*2</c>, into a formula (spec §15), choosing token
    /// classes and <c>IF</c> jump tokens the way Excel 1.x does.
    /// </summary>
    /// <remarks>
    /// <para>
    /// Supported: numbers, strings, TRUE and FALSE, error values, cell references and areas in A1 notation
    /// (with <c>$</c> for absolute parts), external references (<c>Budget!A1</c>, <c>'My Doc'!A1</c>),
    /// defined names, every Excel 1.x function and macro command, calls to user-defined function macros,
    /// the operators <c>: , % ^ * / + - &amp; = &lt;&gt; &lt; &gt; &lt;= &gt;=</c> and parentheses,
    /// references to the active sheet (<c>!A1</c>) and the dialog-box forms of commands (<c>RUN?()</c>).
    /// </para>
    /// <para>
    /// Like Excel, it compiles IF and CHOOSE with jump attributes, SUM with one argument to a SUM
    /// attribute, folds a minus sign into a number constant, starts formulas that call volatile
    /// functions (RAND, NOW, INDEX, …) with a volatile attribute, and wraps ranges built from function results
    /// (<c>INDEX(A1:C3,1,1):C3</c>) in a memory-function token.
    /// </para>
    /// <para>
    /// Excel's own parser was not disassembled in full. The token classes and <c>IF</c> encoding are derived from
    /// Excel's function table and from every formula in the sample documents, all of which the parser
    /// reproduces byte for byte (apart from bytes left over from memory inside name tokens, which Excel rebuilds when
    /// it opens a file).
    /// </para>
    /// </remarks>
    /// <param name="text">The formula text; the leading '=' is optional.</param>
    /// <param name="document">Resolves defined names and external documents; may be null if there are none.</param>
    /// <param name="version">
    /// The Excel release whose functions and encoding to use. Excel 1.00–1.03 (the default) produce formulas every
    /// Excel 1.x can read; Excel 1.5 adds functions and encodes a few things differently (spec §15.4).
    /// </param>
    /// <param name="addExternalDocuments">
    /// Whether another document, or a name in one, that the document's <see cref="ExcelDocument.ExternalDocuments"/>
    /// lacks is added to it, as Excel adds it when a formula naming it is entered, rather than refused. Nothing is added
    /// when the text is not a valid formula.
    /// </param>
    /// <exception cref="ExcelFormulaSyntaxException">The text is not a valid formula.</exception>
    /// <param name="language">
    /// The language the text is in: its function names, TRUE and FALSE, errors and array punctuation. Null, the default,
    /// for the release's own (<see cref="ExcelLanguage.For"/>): the French 1.01 reads <c>=SOMME(1,2)</c> and reads
    /// <c>SUM</c> as a name.
    /// </param>
    public static ExcelFormula Parse(string text, ExcelDocument? document = null, ExcelVersion version = ExcelVersion.Excel100,
        bool addExternalDocuments = false, ExcelLanguage? language = null)
        => ExcelFormulaParser.Parse(text, document, version, addExternalDocuments, language);

    /// <summary>
    /// Compiles the text of an array formula, without its braces, into the expression its cells share (spec §12.6),
    /// as <see cref="ExcelDocument.SetArrayFormula(ExcelRange, string, ExcelVersion, ExcelLanguage?)"/> does before it places it.
    /// </summary>
    /// <exception cref="ExcelFormulaSyntaxException">The text is not a valid formula.</exception>
    public static ExcelFormula ParseArrayFormula(string text, ExcelDocument? document = null, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        var (expression, fixups) = ExcelFormulaParser.ParseArrayFormula(text, document, version, language: language);
        return FromCompiled(expression, fixups);
    }

    /// <summary>
    /// Gets the name indices and external-document indices from the fix-ups, in token order, without allocating.
    /// </summary>
    public FormulaTokens.FixupWordCollection FixupWords => new(Expression, Fixups);

    /// <summary>
    /// Converts the formula to A1-style text, such as <c>=SUM(A1:A5)</c>.
    /// </summary>
    /// <param name="document">The document, used to resolve names and external documents; may be null.</param>
    /// <param name="language">The language to write function names, logical values and errors in; null for English.</param>
    public string ToText(ExcelDocument? document = null, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.English;
        if (IsArrayFormula || IsTable)
        {
            return SharedText(document, language);
        }

        return FormulaDecompiler.Decompile(Expression, Fixups, document, "=", string.Empty, language);
    }

    /// <summary>
    /// Writes the formula's A1-style text, as <see cref="ToText"/> gives it, into <paramref name="destination"/>
    /// without allocating (an array formula or table cell aside, whose text is built from its shared record).
    /// </summary>
    /// <returns>False if the text does not fit in <paramref name="destination"/>.</returns>
    public bool TryFormatText(Span<char> destination, out int charsWritten, ExcelDocument? document = null, ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.English;
        if (IsArrayFormula || IsTable)
        {
            string shared = SharedText(document, language);
            charsWritten = shared.TryCopyTo(destination) ? shared.Length : 0;
            return charsWritten == shared.Length;
        }

        var text = new TextBuffer(stackalloc char[256]);
        try
        {
            FormulaDecompiler.Append(ref text, Expression, Fixups, document, "=", default, language);
            return text.TryCopyTo(destination, out charsWritten);
        }
        finally
        {
            text.Dispose();
        }
    }

    /// <summary>Gets whether the cell is part of an array formula (spec §12.6).</summary>
    public bool IsArrayFormula => FormulaTokens.IsSharedReference(Expression) && FormulaTokens.Normalize(Expression[0]) == 0x01;

    /// <summary>Gets whether the cell is part of a data table made with the Table command (spec §12.6).</summary>
    public bool IsTable => FormulaTokens.IsSharedReference(Expression) && FormulaTokens.Normalize(Expression[0]) == 0x02;

    /// <summary>
    /// Gets whether this cell holds the shared record of its array formula or table (the top-left cell);
    /// other cells of the range refer to it.
    /// </summary>
    public bool IsSharedAnchor => (IsArrayFormula || IsTable) && Fixups.Length >= 2 && BinaryPrimitives.ReadUInt16BigEndian(Fixups) == FormulaTokens.SharedAnchorMarker;

    /// <summary>
    /// Gets the cell that holds the shared record, for a cell of an array formula or table.
    /// </summary>
    public ExcelCellAddress? SharedAnchor
    {
        get
        {
            if (!(IsArrayFormula || IsTable) || Fixups.Length < 3)
            {
                return null;
            }

            if (IsSharedAnchor)
            {
                // The anchor's shared header starts with the range: first row word, last row word, first column.
                return Fixups.Length >= 13 ? new ExcelCellAddress(RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(Fixups.Slice(3))), Fixups[7]) : null;
            }

            return new ExcelCellAddress(RowWord.Row(BinaryPrimitives.ReadUInt16BigEndian(Fixups)), Fixups[2]);
        }
    }

    /// <summary>
    /// Gets the range an array formula or table covers, from its anchor's shared header.
    /// </summary>
    public ExcelRange? SharedRange
        => IsSharedAnchor && Fixups.Length >= 13
            ? new ExcelRange(BinaryPrimitives.ReadUInt16BigEndian(Fixups.Slice(3)), Fixups[7], BinaryPrimitives.ReadUInt16BigEndian(Fixups.Slice(5)), Fixups[8])
            : null;

    /// <summary>
    /// Gets a table's input cells, from its anchor's 18-byte record (spec §12.6): the row input and the column
    /// input, either of which may be absent. Null for anything but a table's anchor.
    /// </summary>
    public (ExcelCellAddress? RowInput, ExcelCellAddress? ColumnInput)? TableInputs
    {
        get
        {
            if (!IsTable || !IsSharedAnchor || Fixups.Length < 3 + 18)
            {
                return null;
            }

            // Record bytes 9–10 and 15–16: an input's column byte, then a word with its row in bits 15–2. Byte 14:
            // bit 6 = the first input is the row input, bit 7 = there is a second input (the column input).
            var record = Fixups.Slice(3, 18);
            var first = new ExcelCellAddress(BinaryPrimitives.ReadUInt16BigEndian(record.Slice(10)) >> 2, record[9]);
            var second = new ExcelCellAddress(BinaryPrimitives.ReadUInt16BigEndian(record.Slice(16)) >> 2, record[15]);
            byte flags = record[14];
            return (flags & 0x40) != 0 ? (first, (flags & 0x80) != 0 ? second : null) : (null, first);
        }
    }

    /// <summary>
    /// Gets whether the table's row input cell has been deleted (bit 0 of the input's row word); Excel then shows
    /// <c>#REF!</c> in its place.
    /// </summary>
    public bool RowInputDeleted => TableInputDeleted(row: true);

    /// <summary>Gets whether the table's column input cell has been deleted.</summary>
    public bool ColumnInputDeleted => TableInputDeleted(row: false);

    private bool TableInputDeleted(bool row)
    {
        if (!IsTable || !IsSharedAnchor || Fixups.Length < 21)
        {
            return false;
        }

        var record = Fixups.Slice(3, 18);
        bool firstIsRow = (record[14] & 0x40) != 0;
        bool hasSecond = (record[14] & 0x80) != 0;
        // The first input is the row input when bit 6 is set, otherwise the column input; the second is the column input.
        int word = row ? (firstIsRow ? 10 : -1) : (firstIsRow ? (hasSecond ? 16 : -1) : 10);
        return word >= 0 && (record[word + 1] & 0x01) != 0;
    }

    /// <summary>
    /// Gets the shared expression of an array formula, held by its anchor cell; empty for other formulas.
    /// </summary>
    public ReadOnlySpan<byte> SharedExpression
        => IsArrayFormula && IsSharedAnchor && Fixups.Length >= 13 && Fixups.Length >= 13 + Fixups[12] ? Fixups.Slice(13, Fixups[12]) : default;

    /// <summary>Gets the fix-ups of the shared expression (see <see cref="SharedExpression"/>).</summary>
    public ReadOnlySpan<byte> SharedFixups
        => SharedExpression.IsEmpty ? default : Fixups.Slice(13 + Fixups[12]);

    /// <summary>
    /// Gets the formula as its cell shows it when the window shows formulas (docs/Display.md, "Formulas shown"), and as
    /// the text export then writes it: in the document's reference style, R1C1 references relative to
    /// <paramref name="cell"/> (<c>=RC[-1]+1</c>). Every cell of an array formula shows the array's formula, relative
    /// to its first cell, and every cell of a table <c>=TABLE(row,column)</c>, its inputs as <c>X1</c> or <c>R1C24</c>;
    /// neither has braces.
    /// </summary>
    /// <param name="document">The document the formula is on, for its names and reference style.</param>
    /// <param name="cell">The formula's cell.</param>
    /// <param name="language">The language to write function names, logical values, errors and R1C1 letters in; null
    /// for English.</param>
    public string ToDisplayText(ExcelDocument document, ExcelCellAddress cell, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        return ToDisplayText(document, cell, document.State.ReferenceStyle, language);
    }

    /// <summary>
    /// Gets the formula as <see cref="ToDisplayText(ExcelDocument, ExcelCellAddress, ExcelLanguage?)"/> does, in the reference style
    /// given: GET.FORMULA gives R1C1 text and Excel 1.5's GET.CELL(6) the document's style, array formulas and tables
    /// included (<c>=R1C2:R3C2*2</c> in every cell of an array, <c>=TABLE(,R1C7)</c>; <c>Formula Gaps</c>).
    /// </summary>
    /// <param name="document">The document the formula is on, for its names.</param>
    /// <param name="cell">The formula's cell.</param>
    /// <param name="style">The reference style to write.</param>
    /// <param name="language">The language to write function names, logical values, errors and R1C1 letters in; null
    /// for English.</param>
    public string ToDisplayText(ExcelDocument document, ExcelCellAddress cell, ExcelReferenceStyle style, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(document);
        language ??= ExcelLanguage.English;
        bool r1c1 = style == ExcelReferenceStyle.R1C1;
        var expression = Expression;
        var fixups = Fixups;
        if (IsArrayFormula || IsTable)
        {
            if (SharedAnchor is not { } anchor
                || (IsSharedAnchor ? this : document.Cells.Find(anchor.Row, anchor.Column)?.Formula) is not { IsSharedAnchor: true } shared)
            {
                return IsTable ? TablePlaceholder : ArrayFormulaPlaceholder;
            }

            if (IsTable)
            {
                return shared.TableInputs is { } inputs
                    ? $"={language.FunctionName((int)FunctionNumber.Table)}({Input(inputs.RowInput, shared.RowInputDeleted)},{Input(inputs.ColumnInput, shared.ColumnInputDeleted)})"
                    : TablePlaceholder;
            }

            if (shared.Fixups.Length < 13 || shared.Fixups.Length < 13 + shared.Fixups[12])
            {
                return ArrayFormulaPlaceholder;
            }

            // The shared record: a header whose last byte is the expression's length, the expression, its fix-ups.
            expression = shared.Fixups.Slice(13, shared.Fixups[12]);
            fixups = shared.Fixups[(13 + expression.Length)..];
            cell = anchor;
        }

        if (!r1c1)
        {
            return FormulaDecompiler.Decompile(expression, fixups, document, "=", string.Empty, language);
        }

        var text = new TextBuffer(stackalloc char[256]);
        try
        {
            text.Append('=');
            FormulaDecompiler.AppendR1C1(ref text, expression, fixups, document, cell, language, plusSign: false);
            return text.ToString();
        }
        finally
        {
            text.Dispose();
        }

        string Input(ExcelCellAddress? input, bool deleted)
            => deleted ? language.ErrorText(ExcelError.Reference)
                : input is not { } address ? string.Empty
                : r1c1 ? $"{language.RowLetter}{address.Row + 1}{language.ColumnLetter}{address.Column + 1}"
                : address.ToString()!;
    }

    private static string Absolute(ExcelCellAddress? address)
    {
        if (address is null)
        {
            return string.Empty;
        }

        string text = address.ToString()!;
        int digits = text.AsSpan().IndexOfAnyInRange('0', '9');
        return "$" + text[..digits] + "$" + text[digits..];
    }

    private string SharedText(ExcelDocument? document, ExcelLanguage language)
    {
        if (!IsSharedAnchor)
        {
            // Another cell holds the shared record.
            if (document is not null && SharedAnchor is { } anchor
                && document.Cells.Find(anchor.Row, anchor.Column)?.Formula is { IsSharedAnchor: true } shared)
            {
                return shared.SharedText(document, language);
            }

            return IsTable ? TablePlaceholder : ArrayFormulaPlaceholder;
        }

        if (IsTable)
        {
            // The inputs are fixed cells: Excel's GET.FORMULA gives them as absolute references (R7C25).
            return TableInputs is var (row, column)
                ? $"{{={language.FunctionName((int)FunctionNumber.Table)}({(RowInputDeleted ? language.ErrorText(ExcelError.Reference) : Absolute(row))},{(ColumnInputDeleted ? language.ErrorText(ExcelError.Reference) : Absolute(column))})}}"
                : TablePlaceholder;
        }

        if (Fixups.Length < 13)
        {
            return ArrayFormulaPlaceholder;
        }

        // Anchor: 0x4000, 0, a 10-byte header whose last byte is the shared expression's length, the shared
        // expression, then its fix-ups.
        int length = Fixups[12];
        if (Fixups.Length < 13 + length)
        {
            return ArrayFormulaPlaceholder;
        }

        var expression = Fixups.Slice(13, length);
        var fixups = Fixups.Slice(13 + length);
        return FormulaDecompiler.Decompile(expression, fixups, document, "{=", "}", language);
    }

    /// <summary>
    /// Measures a formula record at the start of <paramref name="tail"/>.
    /// </summary>
    internal static int MeasureRecord(ReadOnlySpan<byte> tail, out int fixupsOffset, out int rawTextOffset)
    {
        if (tail.Length < ExpressionOffset)
        {
            throw new ExcelFormatException("A formula record runs past the end of the file.");
        }

        int expressionLength = tail[14];
        int position = ExpressionOffset + expressionLength;
        if (position > tail.Length)
        {
            throw new ExcelFormatException("A formula's expression runs past the end of the file.");
        }

        rawTextOffset = -1;
        if (tail[0] == 0xFF && tail[1] == 0xFF && tail[2] == 0)
        {
            if (position >= tail.Length || position + 1 + tail[position] > tail.Length)
            {
                throw new ExcelFormatException("A formula's text result runs past the end of the file.");
            }

            rawTextOffset = position;
            position += 1 + tail[position];
        }

        fixupsOffset = position;
        return position + FormulaTokens.MeasureFixups(tail.Slice(ExpressionOffset, expressionLength), tail.Slice(position));
    }

    /// <summary>
    /// Measures the part of a formula record at the start of <paramref name="tail"/> before its fix-ups: the value,
    /// the expression and any text result. -1 when that runs past the end of <paramref name="tail"/>.
    /// </summary>
    internal static int MeasureFixedPart(ReadOnlySpan<byte> tail)
    {
        if (tail.Length < ExpressionOffset)
        {
            return -1;
        }

        int position = ExpressionOffset + tail[14];
        if (tail[0] == 0xFF && tail[1] == 0xFF && tail[2] == 0 && position < tail.Length)
        {
            position += 1 + tail[position];
        }

        return position <= tail.Length ? position : -1;
    }

    /// <summary>
    /// Measures the cell data of a cell of the given type at the start of <paramref name="tail"/>.
    /// </summary>
    internal static int MeasureCellData(ExcelCellType type, ReadOnlySpan<byte> tail)
    {
        int length = type switch
        {
            ExcelCellType.Number => 8,
            ExcelCellType.Text => tail.IsEmpty ? 1 : 1 + tail[0],
            ExcelCellType.NumericFormula or ExcelCellType.Formula => MeasureRecord(tail, out _, out _),
            _ => 0,
        };

        if (length > tail.Length)
        {
            throw new ExcelFormatException("Cell data runs past the end of the file.");
        }

        return length;
    }

    /// <summary>
    /// Parses a formula record at <paramref name="offset"/>, referring to the bytes rather than copying them.
    /// </summary>
    internal static ExcelFormula Read(byte[] data, int offset)
    {
        if ((uint)offset >= (uint)data.Length)
        {
            throw new ExcelFormatException($"A formula record at file offset {offset} lies outside the file.");
        }

        var tail = data.AsSpan(offset);
        int length = MeasureRecord(tail, out int fixupsOffset, out int rawTextOffset);
        return new ExcelFormula(data.AsMemory(offset, length), fixupsOffset, rawTextOffset);
    }

    // The text of an array formula or table whose shared record cannot be read.
    internal const string ArrayFormulaPlaceholder = "{array formula}";
    internal const string TablePlaceholder = "{=TABLE()}";

    // Renumbers the name tokens after names are reordered. A formula using none that moved keeps the file's bytes.
    internal void RemapNames(NameMap map)
    {
        if (FormulaTokens.IsRemapped(Expression, Fixups, map, definition: false))
        {
            FormulaTokens.RemapNames(Expression, Writable[_fixupsOffset..], map, definition: false);
        }
    }

    // Marks used[index] for each name (1-based) a name token refers to.
    internal void MarkNames(Span<bool> used) => FormulaTokens.MarkNames(Expression, Fixups, definition: false, used);

    internal void Write(BigEndianWriter writer, int row, int column)
    {
        writer.WriteBytes(Record.Slice(0, 11));
        writer.WriteByte((byte)column);
        writer.WriteUInt16((ushort)((StoredRowWord & RowWord.Flags) | RowWord.Row((ushort)row)));
        writer.WriteBytes(Record.Slice(14, 1 + Record[14]));
        if (IsTextResult)
        {
            if (_rawTextOffset >= 0)
            {
                writer.WriteBytes(Record.Slice(_rawTextOffset, 1 + Record[_rawTextOffset]));
            }
            else
            {
                writer.WritePascalString(_text ?? string.Empty);
            }
        }

        writer.WriteBytes(Fixups);
    }
}
