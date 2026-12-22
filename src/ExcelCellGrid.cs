using System.Diagnostics;
using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The dense cell table of a sheet (spec §9). Every position inside the grid is a cell; empty cells may
/// still carry formatting.
/// </summary>
/// <remarks>
/// <para>
/// A grid read from a file is lazy: rows and cells are created from the file's cell table the first time
/// they are accessed, and a cell's text or formula is decoded the first time its value is read.
/// Reading a document therefore costs almost nothing beyond reading the file, and iterating
/// <see cref="NonEmptyCells"/> only creates objects for cells that have values.
/// </para>
/// <para>
/// Cells that are never changed are written back by copying their bytes, so loading and saving an
/// unchanged document does not decode its cells at all, and reading cells leaves the file Save writes as it was.
/// </para>
/// <para>
/// Reading is thread-safe: any number of threads may read the grid at once while none changes it. The cells and
/// values a reader creates are published atomically, so all of them see the same <see cref="ExcelCell"/> for a
/// position.
/// </para>
/// </remarks>
public sealed class ExcelCellGrid
{
    /// <summary>The maximum number of rows.</summary>
    public const int MaxRows = 16384;

    /// <summary>The maximum number of columns.</summary>
    public const int MaxColumns = 256;

    /// <summary>
    /// The size of a cell table entry in bytes: the table is a full rectangle of them, on disk and in memory (spec §9).
    /// </summary>
    public const int EntrySize = 6;

    /// <summary>
    /// The largest cell table Excel can hold, in bytes: a Mac Plus's 4 MB. A worksheet whose formulas refer to cells
    /// that would grow the table past it Excel will not open (spec §6.1).
    /// </summary>
    public const int MaxTableBytes = 4 << 20;

    // The created cells, row by row; null until the first is created, and a row's array null until a cell in it
    // is, so reading a document does not allocate per row.
    private ExcelCell?[]?[]? _rows;
    private int _rowCount;

    // The file the grid was read from, or null for a grid built in memory.
    private byte[]? _source;
    private int _tableStart;
    private int _dataStart;
    private int _sourceRows;
    private int _sourceColumns;
    private int _dataEnd;

    // Whether the file's cell data is packed and how many of its bytes no record covers; -1 until measured.
    private bool _sourceDataPacked;
    private bool _sourceDataRepackable;
    private int _sourceUnusedData = -1;

    /// <summary>Gets the number of rows.</summary>
    public int RowCount => _rowCount;

    /// <summary>
    /// The journal of what cells held before they changed, which a macro runner keeps to recalculate only what a
    /// command changed; null when nothing keeps one.
    /// </summary>
    internal CellJournal? Journal { get; set; }

    /// <summary>
    /// The cells whose formulas changed since <see cref="Dependencies"/> last caught up, by
    /// <c>row &lt;&lt; 8 | column</c>, kept while there is an index to catch up.
    /// </summary>
    internal List<int>? FormulaLog { get; set; }

    /// <summary>A count that moves on whenever any cell's content changes, so what is worked out from it knows to start again.</summary>
    internal int ContentVersion { get; private set; }

    /// <summary>A count that moves on whenever a cell gains, loses or changes a formula.</summary>
    internal int FormulaVersion { get; private set; }

    // Whether any cell's content or formats changed since the grid was read: until then the file's cell table and
    // data are what Save writes.
    private bool _edited;

    // A cell's content is about to change; formula says whether it holds a formula before or after.
    internal void CellChanging(int key, ExcelCell cell, bool formula)
    {
        _edited = true;
        ContentVersion++;
        if (formula)
        {
            FormulaVersion++;
            FormulasChanged(key);
        }

        Journal?.Note(key, cell);
    }

    // A cell's formats are about to change.
    internal void CellFormatsChanging(int key) => _edited = true;

    private void FormulasChanged(int key)
    {
        if (FormulaLog is not { } log)
        {
            return;
        }

        // Past this many changes, building the index again is cheaper than catching it up, so stop logging.
        if (log.Count == DependencyIndex.MaxLoggedChanges)
        {
            Dependencies = null;
            FormulaLog = null;
            return;
        }
        log.Add(key);
    }

    /// <summary>What the formulas depend on, kept up to date from <see cref="FormulaLog"/>.</summary>
    internal DependencyIndex? Dependencies { get; set; }

    // The formulas the last recalculation of each left in a circular reference: Excel keeps them waiting, so every later
    // recalculation tries them again, or iterates them again (`Loop Calculate Now`, `Loop Changed`).
    internal HashSet<int> Loops { get; } = [];

    /// <summary>Gets the number of columns.</summary>
    public int ColumnCount { get; private set; }

    /// <summary>
    /// Gets a cell, creating it and growing the grid as needed.
    /// </summary>
    /// <param name="row">The zero-based row (0–16383).</param>
    /// <param name="column">The zero-based column (0–255).</param>
    /// <exception cref="ArgumentOutOfRangeException">The row or column is outside the sheet.</exception>
    public ExcelCell this[int row, int column]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfNegative(row);
            ArgumentOutOfRangeException.ThrowIfNegative(column);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(row, MaxRows);
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, MaxColumns);
            Grow(row + 1, column + 1);
            return GetCell(row, column);
        }
    }

    /// <summary>
    /// Gets a cell by A1-style address (for example "B19"), creating it and growing the grid as needed.
    /// </summary>
    public ExcelCell this[string address]
    {
        get
        {
            var parsed = ExcelCellAddress.Parse(address);
            return this[parsed.Row, parsed.Column];
        }
    }

    /// <summary>
    /// Gets a cell by address, creating it and growing the grid as needed.
    /// </summary>
    public ExcelCell this[ExcelCellAddress address] => this[address.Row, address.Column];

    /// <summary>
    /// Gets a cell by address, or null if it is outside the grid. Never grows the grid.
    /// </summary>
    public ExcelCell? Find(ExcelCellAddress address) => Find(address.Row, address.Column);

    /// <summary>
    /// Gets a cell by A1-style address, or null if it is outside the grid. Never grows the grid.
    /// </summary>
    public ExcelCell? Find(string address)
    {
        var parsed = ExcelCellAddress.Parse(address);
        return Find(parsed.Row, parsed.Column);
    }

    /// <summary>
    /// Gets a cell, or null if it is outside the grid. Never grows the grid.
    /// </summary>
    public ExcelCell? Find(int row, int column)
        => (uint)row < (uint)RowCount && (uint)column < (uint)ColumnCount ? GetCell(row, column) : null;

    /// <summary>
    /// Gets the alignment of a cell without creating it, or <see cref="ExcelAlignment.General"/> outside the grid.
    /// Blank cells have an alignment too.
    /// </summary>
    public ExcelAlignment GetAlignment(int row, int column)
    {
        if ((uint)row >= (uint)RowCount || (uint)column >= (uint)ColumnCount)
        {
            return ExcelAlignment.General;
        }

        var cell = _rows?[row]?[column];
        if (cell is not null)
        {
            return cell.Alignment;
        }

        return IsSourcePosition(row, column) ? CellWords.Alignment(SourceWord1(row, column)) : ExcelAlignment.General;
    }

    /// <summary>
    /// Gets the type of a cell without creating it, or <see cref="ExcelCellType.Empty"/> outside the grid.
    /// </summary>
    public ExcelCellType GetCellType(int row, int column)
    {
        if ((uint)row >= (uint)RowCount || (uint)column >= (uint)ColumnCount)
        {
            return ExcelCellType.Empty;
        }

        var cell = _rows?[row]?[column];
        if (cell is not null)
        {
            return cell.Type;
        }

        return IsSourcePosition(row, column) ? CellWords.Type(SourceWord1(row, column)) : ExcelCellType.Empty;
    }

    /// <summary>
    /// Gets the cells that have a value, in row-major order, as <see cref="ExcelCellRef"/> views read straight from
    /// the cell table: a <c>foreach</c> over them allocates nothing, and no <see cref="ExcelCell"/> is created unless
    /// you call <see cref="ExcelCellRef.GetCell"/>.
    /// </summary>
    public NonEmptyCellCollection NonEmptyCells => new(this);

    /// <summary>
    /// The cells of a grid that have a value. <c>foreach</c> uses its struct enumerator; LINQ works too, through
    /// <see cref="IEnumerable{T}"/>, at the cost of boxing the enumerator.
    /// </summary>
    public readonly struct NonEmptyCellCollection : IEnumerable<ExcelCellRef>
    {
        private readonly ExcelCellGrid _grid;

        internal NonEmptyCellCollection(ExcelCellGrid grid) => _grid = grid;

        /// <summary>Gets an enumerator over the cells that have a value.</summary>
        public NonEmptyEnumerator GetEnumerator() => new(_grid);

        IEnumerator<ExcelCellRef> IEnumerable<ExcelCellRef>.GetEnumerator() => GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }

    /// <summary>
    /// An allocation-free enumerator over the cells that have a value.
    /// </summary>
    public struct NonEmptyEnumerator : IEnumerator<ExcelCellRef>
    {
        private readonly ExcelCellGrid _grid;
        private int _row;
        private int _column;

        internal NonEmptyEnumerator(ExcelCellGrid grid)
        {
            _grid = grid;
            _row = 0;
            _column = -1;
            Current = default;
        }

        /// <summary>Gets the current cell.</summary>
        public ExcelCellRef Current { get; private set; }

        readonly object System.Collections.IEnumerator.Current => Current;

        /// <summary>Advances to the next cell that has a value.</summary>
        public bool MoveNext()
        {
            int columns = _grid.ColumnCount;
            int rows = _grid.RowCount;
            while (_row < rows)
            {
                while (++_column < columns)
                {
                    _grid.GetWords(_row, _column, out ushort word0, out ushort word1, out ushort word2);
                    if (CellWords.Type(word1) != ExcelCellType.Empty)
                    {
                        Current = new ExcelCellRef(_grid, _row, _column, word0, word1, word2);
                        return true;
                    }
                }

                _row++;
                _column = -1;
            }

            return false;
        }

        /// <summary>Starts again from the first cell.</summary>
        public void Reset()
        {
            _row = 0;
            _column = -1;
            Current = default;
        }

        /// <inheritdoc/>
        public readonly void Dispose()
        {
        }
    }

    /// <summary>Gets a cell that has been created, or null; never creates one.</summary>
    internal ExcelCell? FindCreated(int row, int column) => _rows?[row]?[column];

    /// <summary>
    /// Gets a cell's table words, from the created cell if there is one, otherwise from the file.
    /// </summary>
    internal void GetWords(int row, int column, out ushort word0, out ushort word1, out ushort word2)
    {
        var cell = _rows?[row]?[column];
        if (cell is not null)
        {
            word0 = cell.Word0;
            word1 = cell.TableWord1;
            word2 = cell.Word2;
        }
        else if (IsSourcePosition(row, column))
        {
            var entry = _source.AsSpan(EntryOffset(row, column), EntrySize);
            word0 = BinaryPrimitives.ReadUInt16BigEndian(entry);
            word1 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2));
            word2 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(4));
        }
        else
        {
            word0 = 0;
            word1 = 0;
            word2 = 0x4000;
        }
    }

    /// <summary>
    /// Gets the file's bytes from an unchanged cell's data record on (spec §12; a formula's record is §12.3), to
    /// look at a record the library cannot decode. Returns false if the cell has changed since the file was read, or
    /// has no data in the file.
    /// </summary>
    /// <param name="row">The row, from 0.</param>
    /// <param name="column">The column, from 0.</param>
    /// <param name="data">The bytes from the record's start to the end of the file.</param>
    public bool TryGetRawData(int row, int column, out ReadOnlySpan<byte> data)
    {
        data = default;
        if (CellEdited(row, column) || !IsSourcePosition(row, column)
            || GetCellType(row, column) is not (ExcelCellType.Number or ExcelCellType.Text or ExcelCellType.NumericFormula or ExcelCellType.Formula))
        {
            return false;
        }

        var entry = _source.AsSpan(EntryOffset(row, column), EntrySize);
        int offset = DataOffset(BinaryPrimitives.ReadUInt16BigEndian(entry), BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2)));
        if ((uint)offset >= (uint)_source!.Length)
        {
            return false;
        }

        data = _source.AsSpan(offset);
        return true;
    }

    /// <summary>
    /// Counts the cells that have a value, without creating any.
    /// </summary>
    public int CountNonEmpty()
    {
        int count = 0;
        for (int r = 0; r < _rowCount; r++)
        {
            for (int c = 0; c < ColumnCount; c++)
            {
                if (GetCellType(r, c) != ExcelCellType.Empty)
                {
                    count++;
                }
            }
        }

        return count;
    }

    /// <summary>
    /// Grows the grid to at least the given size. The grid never shrinks.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The size is negative or larger than the sheet.</exception>
    public void EnsureSize(int rows, int columns)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(rows, MaxRows);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(columns, MaxColumns);
        Grow(rows, columns);
    }

    // Grows the table, which can hold one row and column past the sheet's last: the blank margin Excel keeps after
    // the last row and column in use, even after row 16384 (spec §6.1).
    internal void Grow(int rows, int columns)
    {
        Debug.Assert(rows <= MaxTableSize && columns <= MaxTableSize);
        if (columns > ColumnCount)
        {
            // A row's array can be longer than the grid is wide. Doubling it keeps filling a sheet column by column
            // from copying every row each time a column is added.
            for (int r = 0; r < _rowCount; r++)
            {
                if (_rows?[r] is { } row && row.Length < columns)
                {
                    var grown = new ExcelCell?[Math.Max(columns, Math.Min(MaxColumns + 1, row.Length * 2))];
                    row.CopyTo(grown, 0);
                    _rows![r] = grown;
                }
            }

            ColumnCount = columns;
        }

        if (_rowCount < rows)
        {
            if (_rows is not null && _rows.Length < rows)
            {
                Array.Resize(ref _rows, Math.Max(rows, Math.Min(MaxRows, _rows.Length * 2)));
            }

            _rowCount = rows;
        }
    }

    // The most rows or columns a file's table can hold (word counts, spec §6.1). Excel's text and SYLK readers put cells
    // past the sheet's last row and column there without checking (docs/Import.md).
    internal const int MaxTableSize = ushort.MaxValue;

    // A cell anywhere the table can hold, past the sheet's edge included, growing the grid to it.
    internal ExcelCell GetCellPastSheet(int row, int column)
    {
        Debug.Assert((uint)row < MaxTableSize && (uint)column < MaxTableSize);
        Grow(row + 1, column + 1);
        return GetCell(row, column);
    }

    // The cell at a position, created on first access. Readers on several threads may create one at once: each
    // array and cell is published with a compare-and-swap, so they all keep the first.
    private ExcelCell GetCell(int row, int column)
    {
        var rows = _rows ?? Publish(ref _rows, new ExcelCell?[]?[_rowCount]);
        var cells = rows[row] ?? Publish(ref rows[row], new ExcelCell?[ColumnCount]);
        if (cells[column] is { } cell)
        {
            return cell;
        }

        cell = CreateCell(row, column);
        cell.Attach(this, row, column);
        return Publish(ref cells[column], cell);
    }

    private static T Publish<T>(ref T? field, T value)
        where T : class
        => Interlocked.CompareExchange(ref field, value, null) ?? value;

    // Whether the cell at a position has been created and changed since.
    private bool CellEdited(int row, int column) => _rows?[row]?[column] is { Edited: true };

    private ExcelCell CreateCell(int row, int column)
    {
        if (!IsSourcePosition(row, column))
        {
            return new ExcelCell();
        }

        var entry = _source.AsSpan(EntryOffset(row, column), EntrySize);
        ushort word0 = BinaryPrimitives.ReadUInt16BigEndian(entry);
        ushort word1 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2));
        var cell = new ExcelCell(word0, word1, BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(4)));
        if (HasCellData(cell.Type))
        {
            int offset = DataOffset(word0, word1);
            if (offset >= _source!.Length)
            {
                throw new ExcelFormatException($"The data of cell {new ExcelCellAddress(row, column)} lies outside the file.");
            }

            cell.LoadLazy(_source, offset);
        }

        return cell;
    }

    internal static bool HasCellData(ExcelCellType type)
        => type is ExcelCellType.Number or ExcelCellType.Text or ExcelCellType.NumericFormula or ExcelCellType.Formula;

    private bool IsSourcePosition(int row, int column) => _source is not null && row < _sourceRows && column < _sourceColumns;

    private int EntryOffset(int row, int column) => _tableStart + (row * _sourceColumns + column) * EntrySize;

    private ushort SourceWord1(int row, int column) => BinaryPrimitives.ReadUInt16BigEndian(_source.AsSpan(EntryOffset(row, column) + 2));

    private int DataOffset(ushort word0, ushort word1) => _dataStart + (word0 << 4) + (word1 >> 12);

    /// <summary>
    /// Attaches the grid to a file's cell table. Rows and cells are created on demand.
    /// </summary>
    internal void AttachSource(byte[] source, int tableStart, int dataStart, int rows, int columns)
    {
        if (tableStart + (long)rows * columns * EntrySize > source.Length)
        {
            throw new ExcelFormatException("The cell table runs past the end of the file.");
        }

        _rows = null;
        _edited = false;
        _rowCount = rows;
        ContentVersion++;
        FormulaVersion++;

        _source = source;
        _tableStart = tableStart;
        _dataStart = dataStart;
        _sourceUnusedData = -1;
        _sourceRows = rows;
        _sourceColumns = columns;
        ColumnCount = columns;
    }

    /// <summary>Gets whether the grid is as it was read: no cell changed and the size the same. Reading cells keeps it.</summary>
    [System.Diagnostics.CodeAnalysis.MemberNotNullWhen(true, nameof(_source))]
    internal bool IsUntouched => _source is not null && !_edited && _rowCount == _sourceRows && ColumnCount == _sourceColumns;

    /// <summary>Records where the file's cell data ends (the windows' start), so it can be copied whole.</summary>
    internal void SetSourceDataEnd(int end)
    {
        _dataEnd = end;
        _sourceUnusedData = -1;
    }

    /// <summary>
    /// Gets whether the file's cell data holds each cell's record in the order of the cell table, from the section's
    /// start, with nothing between or after them (spec §9). True for a grid not read from a file.
    /// </summary>
    internal bool SourceDataPacked
    {
        get
        {
            MeasureSourceData();
            return _sourceDataPacked;
        }
    }

    /// <summary>Gets whether the file's cell data is not packed but its records are whole and do not overlap, so that writing it cell by cell packs it.</summary>
    internal bool SourceDataRepackable
    {
        get
        {
            MeasureSourceData();
            return _sourceDataRepackable;
        }
    }

    /// <summary>Gets the number of bytes of the file's cell data that no cell's record covers. 0 for a grid not read from a file, or one whose records cannot all be read.</summary>
    internal int SourceUnusedData
    {
        get
        {
            MeasureSourceData();
            return _sourceUnusedData;
        }
    }

    // Walks the file's cell table as Excel's Open reads the cell data: each record in table order, one after another.
    // Cell data that is not packed can be packed when its records are well formed, lie inside the section and do not
    // overlap; otherwise it is damaged in a way the writer cannot mend, and is copied as it is.
    private void MeasureSourceData()
    {
        if (_sourceUnusedData >= 0)
        {
            return;
        }

        _sourceDataPacked = true;
        _sourceDataRepackable = false;
        _sourceUnusedData = 0;
        if (_source is null || _dataEnd < _dataStart)
        {
            return;
        }

        int size = _dataEnd - _dataStart;
        int next = 0, records = 0;
        bool inOrder = true, measurable = true;
        int entries = _sourceRows * _sourceColumns;
        for (int i = 0; i < entries; i++)
        {
            if (!TryMeasureSourceRecord(i, size, out int offset, out int length))
            {
                if (offset >= 0)
                {
                    measurable = false;
                }

                continue;
            }

            records++;
            inOrder &= offset == next;
            next = offset + length;
        }

        if (inOrder && measurable && next == size)
        {
            return;
        }

        _sourceDataPacked = false;
        if (!measurable)
        {
            return;
        }

        // Sort the records by offset to find the bytes none covers, and whether any overlap.
        var spans = new (int Offset, int Length)[records];
        for (int i = 0, n = 0; i < entries; i++)
        {
            if (TryMeasureSourceRecord(i, size, out int offset, out int length))
            {
                spans[n++] = (offset, length);
            }
        }

        Array.Sort(spans);
        int end = 0, used = 0;
        foreach (var (offset, length) in spans)
        {
            if (offset < end)
            {
                return;
            }

            end = offset + length;
            used += length;
        }

        _sourceDataRepackable = true;
        _sourceUnusedData = size - used;
    }

    // Whether the file's cell data is packed, found without measuring most formulas' fix-ups, which takes walking their
    // tokens: the records lie in table order, each where the one before ends, and the last ends the section. A formula
    // is measured in full only when the next record does not start right after its value, expression and text. False
    // means the full measurement has to decide. A file Excel saved takes one pass over the table.
    private bool SourceDataQuicklyPacked()
    {
        if (_source is null)
        {
            return true;
        }

        var data = _source.AsSpan(_dataStart, _dataEnd - _dataStart);
        var table = _source.AsSpan(_tableStart, _sourceRows * _sourceColumns * EntrySize);
        int next = 0, formula = -1;
        for (int at = 0; at < table.Length; at += EntrySize)
        {
            ushort word1 = BinaryPrimitives.ReadUInt16BigEndian(table[(at + 2)..]);
            var type = CellWords.Type(word1);
            if (!HasCellData(type))
            {
                continue;
            }

            int offset = (BinaryPrimitives.ReadUInt16BigEndian(table[at..]) << 4) + (word1 >> 12);
            if ((offset != next && !FormulaEndsAt(data, formula, offset)) || offset >= data.Length)
            {
                return false;
            }

            int length;
            if (type == ExcelCellType.Number)
            {
                (length, formula) = (8, -1);
            }
            else if (type == ExcelCellType.Text)
            {
                (length, formula) = (1 + data[offset], -1);
            }
            else
            {
                (length, formula) = (ExcelFormula.MeasureFixedPart(data[offset..]), offset);
                if (length < 0)
                {
                    return false;
                }
            }

            next = offset + length;
        }

        return next == data.Length || FormulaEndsAt(data, formula, data.Length);
    }

    // Whether the formula record at `formula` (-1 for none) ends at `end` once its fix-ups are measured.
    private static bool FormulaEndsAt(ReadOnlySpan<byte> data, int formula, int end)
    {
        if (formula < 0 || end <= formula || end > data.Length)
        {
            return false;
        }

        try
        {
            return formula + ExcelFormula.MeasureRecord(data[formula..end], out _, out _) == end;
        }
        catch (Exception e) when (e is ExcelFormatException or ArgumentOutOfRangeException or IndexOutOfRangeException)
        {
            return false;
        }
    }

    // Measures the record of the table entry at the given index. False with an offset of -1 for a cell with no record;
    // false with the offset for a record that cannot be read or runs past the section.
    private bool TryMeasureSourceRecord(int index, int size, out int offset, out int length)
    {
        var entry = _source.AsSpan(_tableStart + index * EntrySize);
        ushort word0 = BinaryPrimitives.ReadUInt16BigEndian(entry);
        ushort word1 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2));
        var type = CellWords.Type(word1);
        length = 0;
        if (!HasCellData(type))
        {
            offset = -1;
            return false;
        }

        offset = (word0 << 4) + (word1 >> 12);
        if (offset >= size)
        {
            return false;
        }

        try
        {
            length = ExcelFormula.MeasureCellData(type, _source.AsSpan(_dataStart + offset, size - offset));
        }
        catch (Exception e) when (e is ExcelFormatException or ArgumentOutOfRangeException or IndexOutOfRangeException)
        {
            return false;
        }

        return offset + length <= size;
    }

    /// <summary>
    /// Gets the file's whole cell table and cell data when no cell has changed since reading and the grid is the size it
    /// was read at, so the writer can copy them as they are. Cell data that is not packed but can be is written cell by
    /// cell instead, which packs it, since Excel cannot open a file whose cell data is not packed (spec §9).
    /// </summary>
    internal bool TryGetSourceSections(int rows, int columns, out ReadOnlySpan<byte> table, out ReadOnlySpan<byte> data)
    {
        table = data = default;
        if (!IsUntouched || _dataEnd < _dataStart || rows != _sourceRows || columns != _sourceColumns
            || (!SourceDataQuicklyPacked() && SourceDataRepackable))
        {
            return false;
        }

        table = _source.AsSpan(_tableStart, rows * columns * EntrySize);
        data = _source.AsSpan(_dataStart, _dataEnd - _dataStart);
        return true;
    }

    /// <summary>
    /// Gets the file's table entries for a row none of whose cells has changed, so the writer can copy them in
    /// one piece, or returns false. The entries cover the file's columns, which may be fewer than the grid's.
    /// </summary>
    internal bool TryGetSourceRow(int row, out ReadOnlySpan<byte> entries)
    {
        entries = default;
        if (_source is null || row >= _sourceRows)
        {
            return false;
        }

        if (_edited && _rows?[row] is { } cells)
        {
            foreach (var cell in cells)
            {
                if (cell is { Edited: true })
                {
                    return false;
                }
            }
        }

        entries = _source.AsSpan(EntryOffset(row, 0), _sourceColumns * EntrySize);
        return true;
    }

    /// <summary>
    /// Gets the cell data of a cell read from the file, given its table words.
    /// </summary>
    internal ReadOnlySpan<byte> GetSourceData(int row, int column, ushort word0, ushort word1, ExcelCellType type)
    {
        int offset = DataOffset(word0, word1);
        if (offset >= _source!.Length)
        {
            throw new ExcelFormatException($"The data of cell {new ExcelCellAddress(row, column)} lies outside the file.");
        }

        var tail = _source.AsSpan(offset);
        return tail.Slice(0, ExcelFormula.MeasureCellData(type, tail));
    }

    /// <summary>
    /// Gets an unchanged cell's raw table entry and cell data so the writer can copy them, or returns
    /// false if the cell has changed or is not from the file.
    /// </summary>
    internal bool TryGetRawCell(int row, int column, out ushort word0, out ushort word1, out ushort word2, out ReadOnlySpan<byte> data)
    {
        word0 = word1 = word2 = 0;
        data = default;
        if (CellEdited(row, column) || !IsSourcePosition(row, column))
        {
            return false;
        }

        var entry = _source.AsSpan(EntryOffset(row, column), EntrySize);
        word0 = BinaryPrimitives.ReadUInt16BigEndian(entry);
        word1 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(2));
        word2 = BinaryPrimitives.ReadUInt16BigEndian(entry.Slice(4));
        var type = CellWords.Type(word1);
        if (HasCellData(type))
        {
            data = GetSourceData(row, column, word0, word1, type);
        }

        return true;
    }
}
