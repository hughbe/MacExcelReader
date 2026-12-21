using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// The 630-byte sheet state block (spec §6): calculation settings, grid extent, column widths,
/// protection and the standard font. The raw bytes are kept so unknown fields round-trip; the
/// properties read and write the fields whose meaning is known.
/// </summary>
public sealed class ExcelSheetState
{
    /// <summary>
    /// The size of the state block in bytes.
    /// </summary>
    public const int Size = 630;

    private const int MaxIterationsOffset = 0x000;
    private const int CalculationModeOffset = 0x002;
    private const int PrecisionOffset = 0x004;
    private const int ReferenceStyleOffset = 0x006;
    private const int MaxChangeOffset = 0x00A;
    private const int IterationOffset = 0x012;
    private const int LastRowOffset = 0x014;
    private const int LastVisibleColumnOffset = 0x016;
    private const int RecalculationStateOffset = 0x018;
    private const int ProtectedOffset = 0x01E;
    private const int NonEmptyOffset = 0x020;
    private const int ColumnWidthsOffset = 0x042;
    private const int PasswordHashOffset = 0x242;
    private const int StandardFontOffset = 0x244;
    private const int StandardFontSizeOffset = 0x246;
    private const int LastColumnOffset = 0x274;
    private const int LineHeightOffset = 0x24A;
    private const int MaxWidthOffset = 0x250;

    // The packed metric at 0x250 is the widest character's width times this, plus half the ascent.
    private const int MaxWidthUnit = 255;

    // The block as read, a slice of the file, until a setter needs a copy of its own.
    private ReadOnlyMemory<byte> _source;
    private byte[]? _data;

    /// <summary>
    /// Initializes a state block from a copy of raw bytes.
    /// </summary>
    /// <exception cref="ArgumentException">The bytes are not <see cref="Size"/> long.</exception>
    public ExcelSheetState(ReadOnlySpan<byte> data)
    {
        _data = CheckSize(data).ToArray();
    }

    private ExcelSheetState(ReadOnlyMemory<byte> data)
    {
        _source = data;
    }

    // A block that refers to the bytes, without copying them, until something changes.
    internal static ExcelSheetState Over(ReadOnlyMemory<byte> data) => new(data);

    private static ReadOnlySpan<byte> CheckSize(ReadOnlySpan<byte> data)
        => data.Length == Size ? data : throw new ArgumentException($"The state block must be {Size} bytes.", nameof(data));

    /// <summary>
    /// Gets the raw bytes of the block. The properties change them.
    /// </summary>
    public ReadOnlySpan<byte> RawData => _data ?? _source.Span;

    private Span<byte> Writable => _data ??= _source.ToArray();

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(RawData[offset..]);

    // Setting a word to the value it has keeps the block shared with the file, as saving an unchanged sheet does.
    private void SetWord(int offset, ushort value)
    {
        if (GetWord(offset) != value)
        {
            BinaryPrimitives.WriteUInt16BigEndian(Writable[offset..], value);
        }
    }

    /// <summary>
    /// Gets or sets the maximum number of iterations.
    /// </summary>
    public ushort MaxIterations
    {
        get => GetWord(MaxIterationsOffset);
        set => SetWord(MaxIterationsOffset, value);
    }

    /// <summary>Gets or sets the calculation mode (spec §6, 0x002).</summary>
    public ExcelCalculationMode CalculationMode
    {
        get => (ExcelCalculationMode)unchecked((short)GetWord(CalculationModeOffset));
        set => SetWord(CalculationModeOffset, unchecked((ushort)(short)value));
    }

    /// <summary>
    /// Gets or sets whether calculation uses full precision (true) or precision as displayed (false).
    /// </summary>
    public bool FullPrecision
    {
        get => GetWord(PrecisionOffset) != 0;
        set => SetWord(PrecisionOffset, (ushort)(value ? 1 : 0));
    }

    /// <summary>Gets or sets the reference style formulas are shown in (spec §6, 0x006).</summary>
    public ExcelReferenceStyle ReferenceStyle
    {
        get => (ExcelReferenceStyle)GetWord(ReferenceStyleOffset);
        set => SetWord(ReferenceStyleOffset, (ushort)value);
    }

    /// <summary>
    /// Gets or sets the maximum change for iteration.
    /// </summary>
    public double MaxChange
    {
        get => BinaryPrimitives.ReadDoubleBigEndian(RawData[MaxChangeOffset..]);
        set => BinaryPrimitives.WriteDoubleBigEndian(Writable[MaxChangeOffset..], value);
    }

    /// <summary>
    /// Gets or sets whether iteration is enabled.
    /// </summary>
    public bool Iteration
    {
        get => GetWord(IterationOffset) != 0;
        set => SetWord(IterationOffset, (ushort)(value ? 1 : 0));
    }

    /// <summary>
    /// Gets or sets the index of the last column with a non-zero width.
    /// </summary>
    public ushort LastVisibleColumn
    {
        get => GetWord(LastVisibleColumnOffset);
        set => SetWord(LastVisibleColumnOffset, value);
    }

    /// <summary>
    /// Gets or sets the recalculation state (spec §6, 0x018). Excel recalculates a sheet saved in any state but
    /// <see cref="ExcelRecalculationState.Clean"/> as soon as it opens it.
    /// </summary>
    public ExcelRecalculationState RecalculationState
    {
        get => (ExcelRecalculationState)GetWord(RecalculationStateOffset);
        set => SetWord(RecalculationStateOffset, (ushort)value);
    }

    /// <summary>
    /// Gets or sets whether a formula uses a function beyond Excel 1.00's 208 (spec §6, 0x01C), which Excel 1.01
    /// and later set and use to choose the function count they save.
    /// </summary>
    public bool UsesLaterFunctions
    {
        get => GetWord(0x01C) != 0;
        set => SetWord(0x01C, (ushort)(value ? 1 : 0));
    }

    /// <summary>
    /// Gets or sets the number of defined names that have a definition (spec §6, 0x022). Define Name counts it up
    /// and Excel carries it through Open and Save unchanged. Saving a document whose names have changed since it was read
    /// sets it to the true count.
    /// </summary>
    public ushort DefinedNameCount
    {
        get => GetWord(0x022);
        set => SetWord(0x022, value);
    }

    /// <summary>
    /// Gets or sets whether the document is protected.
    /// </summary>
    public bool IsProtected
    {
        get => GetWord(ProtectedOffset) != 0;
        set => SetWord(ProtectedOffset, (ushort)(value ? 1 : 0));
    }

    /// <summary>
    /// Gets or sets the protection password hash (see <see cref="ExcelPassword"/>); 0 means no password.
    /// </summary>
    public ushort PasswordHash
    {
        get => GetWord(PasswordHashOffset);
        set => SetWord(PasswordHashOffset, value);
    }

    /// <summary>
    /// Gets or sets the standard font number (3 = Geneva).
    /// </summary>
    public ushort StandardFont
    {
        get => GetWord(StandardFontOffset);
        set => SetWord(StandardFontOffset, value);
    }

    /// <summary>
    /// Gets or sets the standard font size in points.
    /// </summary>
    public ushort StandardFontSize
    {
        get => GetWord(StandardFontSizeOffset);
        set => SetWord(StandardFontSizeOffset, value);
    }

    /// <summary>
    /// Gets or sets the cached width in pixels of the digit 0 in the standard font (spec §6, 0x254), which Excel
    /// recomputes from the font.
    /// </summary>
    public ushort DigitWidth
    {
        get => GetWord(0x254);
        set => SetWord(0x254, value);
    }

    /// <summary>
    /// Gets or sets the cached half ascent of the standard font in pixels (spec §6, 0x248): the room Excel allows
    /// for the slant of italic text.
    /// </summary>
    public ushort HalfAscent
    {
        get => GetWord(0x248);
        set => SetWord(0x248, value);
    }

    /// <summary>Gets or sets the cached row height in pixels (spec §6, 0x24C).</summary>
    public ushort CachedRowHeight
    {
        get => GetWord(0x24C);
        set => SetWord(0x24C, value);
    }

    /// <summary>Gets or sets the cached ascent of the standard font in pixels (spec §6, 0x24E).</summary>
    public ushort CachedAscent
    {
        get => GetWord(0x24E);
        set => SetWord(0x24E, value);
    }

    /// <summary>
    /// Gets or sets the cached width in pixels of the standard font's widest character (spec §6, 0x250), which Excel
    /// keeps as this width × 255 plus <see cref="HalfAscent"/>; set <see cref="HalfAscent"/> first.
    /// </summary>
    public int MaxCharacterWidth
    {
        get => (GetWord(MaxWidthOffset) - HalfAscent) / MaxWidthUnit;
        set => SetWord(MaxWidthOffset, (ushort)(value * MaxWidthUnit + HalfAscent));
    }

    /// <summary>
    /// Sets the standard font as Excel's FONT command does (Format Font in Excel 1.00): the font and size, the metrics
    /// Excel caches from them (0x248–0x254), and every column's width rescaled to the new width of <c>0</c>, rounded,
    /// keeping its <see cref="ColumnPadding"/> and at most <see cref="MaxColumnWidth"/> pixels (docs/Display.md). False,
    /// changing nothing, for a font there are no metrics for: without <paramref name="fonts"/>, a family Excel 1.00's
    /// System lacks.
    /// </summary>
    /// <param name="font">The font family's number (3 = Geneva).</param>
    /// <param name="size">The size in points.</param>
    /// <param name="fonts">The System's fonts to measure with (<see cref="ExcelDocument.Fonts"/>), or null for Excel
    /// 1.00's System.</param>
    /// <param name="screenWidth">The screen's width in pixels, which sets a floor on the row height: 512 on the Mac
    /// Plus, where it is 8 pixels.</param>
    public bool SetStandardFont(int font, int size, Rendering.MacFontSet? fonts = null, int screenWidth = MacFont.MacPlusScreenWidth)
    {
        if (font is < 0 or > ushort.MaxValue || size is <= 0 or > ushort.MaxValue || MacFont.Find(font, size, fonts) is not { } metrics)
        {
            return false;
        }

        int oldDigit = DigitWidth;
        StandardFont = (ushort)font;
        StandardFontSize = (ushort)size;
        int extra = metrics.IsReal ? 0 : 1;
        HalfAscent = (ushort)(metrics.Ascent >> 1);
        SetWord(LineHeightOffset, (ushort)(metrics.Ascent + metrics.Descent));
        CachedRowHeight = (ushort)metrics.RowHeightOn(screenWidth);
        CachedAscent = (ushort)metrics.Ascent;
        MaxCharacterWidth = metrics.MaxWidth;
        BoldDigitWidth = (ushort)(metrics.CharWidth((byte)'0', bold: true) + extra);
        DigitWidth = (ushort)(metrics.CharWidth((byte)'0', bold: false) + extra);
        if (oldDigit == 0)
        {
            return true;
        }

        for (int column = 0; column < ExcelCellGrid.MaxColumns; column++)
        {
            int width = GetColumnWidth(column);
            if (width > 0)
            {
                // Integer division truncates toward zero, as Excel's does for a column narrower than the padding.
                long scaled = ((long)(width - ColumnPadding) * DigitWidth + oldDigit / 2) / oldDigit + ColumnPadding;
                SetColumnWidth(column, (ushort)Math.Min(scaled, MaxColumnWidth));
            }
        }

        return true;
    }

    /// <summary>Gets or sets the cached width in pixels of a bold 0 in the standard font (spec §6, 0x252).</summary>
    public ushort BoldDigitWidth
    {
        get => GetWord(0x252);
        set => SetWord(0x252, value);
    }

    /// <summary>
    /// Gets the width of a column (0–255). A width of 0 hides the column.
    /// </summary>
    public ushort GetColumnWidth(int column)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, ExcelCellGrid.MaxColumns);
        return GetWord(ColumnWidthsOffset + 2 * column);
    }

    /// <summary>
    /// The pixels a column adds to its characters: a column <i>w</i> characters wide is <i>w</i> times the width of
    /// <c>0</c> (<see cref="DigitWidth"/>) plus this (spec §6).
    /// </summary>
    public const int ColumnPadding = 5;

    /// <summary>
    /// Gets the width of a column (0–255) in characters, as Excel 1.5's GET.CELL and CELL give it: its pixels less the
    /// <see cref="ColumnPadding"/>, in widths of <c>0</c> rounded to the nearest whole one; 0 when that leaves nothing.
    /// </summary>
    public double GetColumnWidthInCharacters(int column)
    {
        int pixels = GetColumnWidth(column);
        return pixels <= ColumnPadding || DigitWidth == 0 ? 0 : Math.Round((pixels - ColumnPadding) / (double)DigitWidth, MidpointRounding.AwayFromZero);
    }

    /// <summary>The widest a column can be, in pixels.</summary>
    public const int MaxColumnWidth = 765;

    /// <summary>
    /// Whether <see cref="SetColumnWidthInCharacters"/> takes a width: one from 0 to 765 pixels once in pixels.
    /// </summary>
    public bool IsColumnWidthInCharacters(double characters) => ColumnPixels(characters) is >= 0 and <= MaxColumnWidth;

    // A width in characters as pixels: the digits' width each, rounded, and the padding unless it hides the column.
    private double ColumnPixels(double characters)
    {
        double pixels = Math.Floor(characters * DigitWidth + 0.5);
        return pixels > 0 ? pixels + ColumnPadding : pixels;
    }

    /// <summary>
    /// Sets the width of columns in characters as COLUMN.WIDTH does: <paramref name="characters"/> widths of <c>0</c>
    /// rounded to the nearest pixel (halves up), plus the <see cref="ColumnPadding"/>, or 0, which hides them, when that
    /// rounds to nothing. <see cref="LastVisibleColumn"/> follows. False, changing nothing, for a width over
    /// <see cref="MaxColumnWidth"/> pixels.
    /// </summary>
    public bool SetColumnWidthInCharacters(int firstColumn, int lastColumn, double characters)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(firstColumn);
        ArgumentOutOfRangeException.ThrowIfLessThan(lastColumn, firstColumn);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(lastColumn, ExcelCellGrid.MaxColumns);
        double pixels = ColumnPixels(characters);
        if (pixels is < 0 or > MaxColumnWidth)
        {
            return false;
        }

        SetColumnWidthInPixels(firstColumn, lastColumn, (int)pixels);
        return true;
    }

    // Sets columns' width in pixels, 0 hiding them, and moves LastVisibleColumn as COLUMN.WIDTH does.
    internal void SetColumnWidthInPixels(int firstColumn, int lastColumn, int pixels)
    {
        for (int column = firstColumn; column <= lastColumn; column++)
        {
            SetColumnWidth(column, (ushort)pixels);
        }

        // A width raises the last visible column to the last one set; hiding columns that reach it lowers it to the
        // one before them, if that is lower (spec §6, 0x016).
        if (pixels > 0)
        {
            LastVisibleColumn = (ushort)Math.Max(LastVisibleColumn, lastColumn);
        }
        else if (lastColumn >= LastVisibleColumn)
        {
            LastVisibleColumn = (ushort)Math.Max(0, Math.Min(firstColumn - 1, LastVisibleColumn));
        }

    }

    /// <summary>
    /// Sets the width of a column (0–255).
    /// </summary>
    public void SetColumnWidth(int column, ushort width)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, ExcelCellGrid.MaxColumns);
        SetWord(ColumnWidthsOffset + 2 * column, width);
    }

    /// <summary>
    /// Gets the number of rows in the cell table, from the extent words (0x014 and 0x020, spec §6.1). The writer sets
    /// it from the cells.
    /// </summary>
    public int TableRowCount => RowCount;

    /// <summary>Gets the number of columns in the cell table (0x274 and 0x020, spec §6.1).</summary>
    public int TableColumnCount => ColumnCountInTable;

    /// <summary>
    /// Gets or sets the pending-work flag (0x01A, spec §6): Excel 1.00 never sets it, and when a file has it set Open
    /// redraws and recalculates the whole sheet.
    /// </summary>
    public bool PendingWork { get => GetWord(0x01A) != 0; set => SetWord(0x01A, (ushort)(value ? 1 : 0)); }

    /// <summary>
    /// Gets the number of names whose definition is a reference (0x024), which Excel, and the writer, recount when
    /// saving.
    /// </summary>
    public ushort ReferenceNameCount => GetWord(0x024);

    /// <summary>
    /// Gets the 1-based position of the active-sheet external entry (the one named <c>\0</c>, spec §8), or 0 (0x03E),
    /// which the writer recomputes when saving.
    /// </summary>
    public ushort ActiveSheetExternalEntry => GetWord(0x03E);

    /// <summary>Gets or sets the document's window counter (0x040): 1 for a new sheet.</summary>
    public ushort WindowCounter { get => GetWord(0x040); set => SetWord(0x040, value); }

    /// <summary>Gets the cached height of the standard font's line, ascent plus descent (0x24A).</summary>
    public ushort CachedLineHeight => GetWord(LineHeightOffset);

    /// <summary>
    /// Gets or sets whether the <c>Print_Area</c> name refers to cells (0x262, spec §6), which Excel works out again
    /// whenever a name or a column width changes.
    /// </summary>
    public bool HasPrintArea { get => GetWord(0x262) != 0; set => SetWord(0x262, (ushort)(value ? 1 : 0)); }

    /// <summary>
    /// Gets or sets the width in pixels of the print-title columns (0x264): the columns of <c>Print_Titles</c>'s whole
    /// columns, or 0.
    /// </summary>
    public ushort PrintTitleColumnsWidth { get => GetWord(0x264); set => SetWord(0x264, value); }

    /// <summary>Gets or sets the number of print-title rows (0x26A): the rows of <c>Print_Titles</c>'s whole rows, or 0.</summary>
    public ushort PrintTitleRowCount { get => GetWord(0x26A); set => SetWord(0x26A, value); }

    /// <summary>Gets or sets whether the print area is one range (0x26C), the one <see cref="PrintAreaRange"/> holds.</summary>
    public bool PrintAreaIsOneRange { get => GetWord(0x26C) != 0; set => SetWord(0x26C, (ushort)(value ? 1 : 0)); }

    /// <summary>
    /// Gets or sets the print area's range when it is one (0x26E): kept from the last print area of one range otherwise.
    /// </summary>
    public ExcelRange PrintAreaRange
    {
        get => new(GetWord(0x26E), RawData[0x272], GetWord(0x270), RawData[0x273]);
        set
        {
            SetWord(0x26E, (ushort)value.FirstRow);
            SetWord(0x270, (ushort)value.LastRow);
            SetWord(0x272, (ushort)(value.FirstColumn << 8 | value.LastColumn));
        }
    }

    // The extent words as stored (spec §6.1): rows and columns of cells, and whether a blank margin follows them.
    internal int GridRows => GetWord(LastRowOffset);

    internal int GridColumns => GetWord(LastColumnOffset);

    internal bool HasGridMargin => GetWord(NonEmptyOffset) != 0;

    /// <summary>
    /// Gets the number of rows in the cell table.
    /// </summary>
    internal int RowCount => GetWord(LastRowOffset) + GetWord(NonEmptyOffset);

    /// <summary>
    /// Gets the number of columns in the cell table.
    /// </summary>
    internal int ColumnCountInTable => GetWord(LastColumnOffset) + GetWord(NonEmptyOffset);

    /// <summary>
    /// Gets whether the extent words hold a table of exactly this size in the count form (word 0x020 = 0), in which
    /// Excel uses every row and column of the table, so it needs no blank margin.
    /// </summary>
    internal bool HoldsCountForm(int rows, int columns)
        => rows > 0 && GetWord(NonEmptyOffset) == 0 && RowCount == rows && ColumnCountInTable == columns;

    /// <summary>
    /// Sets the words Excel recomputes from the names and external documents when it saves (spec §6): 0x024, the
    /// number of names whose definition is a reference, and 0x03E, the 1-based position of the active-sheet
    /// external entry, or 0. (0x022 is only counted up by Define Name; Open and Save carry it through as it is.)
    /// </summary>
    internal void SetNameCounts(int references, int activeSheetEntry)
    {
        SetWord(0x024, (ushort)references);
        SetWord(0x03E, (ushort)activeSheetEntry);
    }

    /// <summary>
    /// Updates the extent words so they describe a cell table of the given size.
    /// </summary>
    internal void SetExtent(int rows, int columns)
    {
        // The grid size is stored as last row/column plus the word at 0x020. Excel normally stores the last
        // index and 1, but some files (LOAN1 from Excel 1.5) store the count and 0; keep whatever pair gives
        // the right size.
        if (RowCount == rows && ColumnCountInTable == columns)
        {
            return;
        }

        if (rows == 0 || columns == 0)
        {
            SetWord(LastRowOffset, 0);
            SetWord(LastColumnOffset, 0);
            SetWord(NonEmptyOffset, 0);
        }
        else
        {
            SetWord(LastRowOffset, (ushort)(rows - 1));
            SetWord(LastColumnOffset, (ushort)(columns - 1));
            SetWord(NonEmptyOffset, 1);
        }
    }

    /// <summary>
    /// Stores the extent words in the count form (word 0x020 = 0, spec §6.1): a table of exactly this size, with no
    /// blank margin, as Excel's Open leaves a file it imported.
    /// </summary>
    internal void SetCountForm(int rows, int columns)
    {
        SetWord(LastRowOffset, (ushort)rows);
        SetWord(LastColumnOffset, (ushort)columns);
        SetWord(NonEmptyOffset, 0);
    }

    /// <summary>
    /// Creates the state block of a new, empty sheet, using the values Excel 1.03 writes for one.
    /// </summary>
    public static ExcelSheetState CreateDefault()
    {
        var state = new ExcelSheetState(ReadOnlyMemory<byte>.Empty) { _data = new byte[Size] };
        state.MaxIterations = 100;
        state.CalculationMode = ExcelCalculationMode.Automatic;
        state.FullPrecision = true;
        state.ReferenceStyle = ExcelReferenceStyle.A1;
        state.MaxChange = 0.001;
        state.LastVisibleColumn = 255;

        // Null far-pointer markers Excel writes for an empty sheet.
        foreach (var offset in new[] { 0x26, 0x32, 0x36, 0x3A })
        {
            state.SetWord(offset, 0xFFFF);
        }

        state.SetWord(0x40, 1);
        for (int i = 0; i < ExcelCellGrid.MaxColumns; i++)
        {
            state.SetColumnWidth(i, 75);
        }

        state.StandardFont = 3;
        state.StandardFontSize = 10;

        // Cached Geneva 10 metrics (recomputed by Excel on open).
        state.SetWord(0x248, 5);
        state.SetWord(0x24A, 12);
        state.SetWord(0x24C, 13);
        state.SetWord(0x24E, 10);
        state.SetWord(MaxWidthOffset, 13 * MaxWidthUnit + 5);
        state.SetWord(0x252, 8);
        state.SetWord(0x254, 7);
        return state;
    }
}

/// <summary>The recalculation state: state word 0x018 (spec §6).</summary>
public enum ExcelRecalculationState : ushort
{
    /// <summary>The stored results are current.</summary>
    Clean = 0,

    /// <summary>The sheet needs recalculating.</summary>
    Needed = 1,

    /// <summary>A pending state Excel never lowers to <see cref="Needed"/>; it also recalculates on Open.</summary>
    Pending = 2,
}

/// <summary>The calculation mode: state word 0x002 (spec §6).</summary>
public enum ExcelCalculationMode : short
{
    /// <summary>Automatic except tables (CALCULATION(2)).</summary>
    AutomaticExceptTables = -1,

    /// <summary>Manual (CALCULATION(3)).</summary>
    Manual = 0,

    /// <summary>Automatic.</summary>
    Automatic = 1,
}

/// <summary>The reference style: state word 0x006 (spec §6).</summary>
public enum ExcelReferenceStyle : ushort
{
    /// <summary>R1C1 references.</summary>
    R1C1 = 0,

    /// <summary>A1 references.</summary>
    A1 = 1,
}
