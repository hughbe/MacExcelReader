using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

/// <summary>
/// A saved window (spec §13).
/// </summary>
public sealed class ExcelWindow
{
    /// <summary>The size of the window state block in version-17 files.</summary>
    public const int StateSize = 41;

    /// <summary>
    /// The size of the window state block in version-18 files (Excel 1.5): the 41 bytes, then 88 more bytes
    /// of the window record (spec §13).
    /// </summary>
    public const int Version18StateSize = 129;

    /// <summary>
    /// Creates a window with the given state block.
    /// </summary>
    public ExcelWindow(short top, short left, short bottom, short right, byte[] state)
    {
        ArgumentNullException.ThrowIfNull(state);
        if (state.Length is not (StateSize or Version18StateSize))
        {
            throw new ArgumentException($"The window state must be {StateSize} (or, for version 18, {Version18StateSize}) bytes.", nameof(state));
        }

        Top = top;
        Left = left;
        Bottom = bottom;
        Right = right;
        _state = state;
    }

    /// <summary>Gets or sets the top of the window rectangle (global coordinates).</summary>
    public short Top { get; set; }

    /// <summary>Gets or sets the left of the window rectangle.</summary>
    public short Left { get; set; }

    /// <summary>Gets or sets the bottom of the window rectangle.</summary>
    public short Bottom { get; set; }

    /// <summary>Gets or sets the right of the window rectangle.</summary>
    public short Right { get; set; }

    private byte[] _state;

    /// <summary>
    /// Gets the window state's bytes, read-only: 41, or 129 in a version-18 file. Its fields are the properties below.
    /// </summary>
    public ReadOnlySpan<byte> State => _state;

    /// <summary>Gets the selected areas.</summary>
    public List<ExcelRange> Selection { get; } = [];

    /// <summary>Gets or sets the active cell's column.</summary>
    public byte ActiveColumn { get => _state[0]; set => _state[0] = value; }

    /// <summary>
    /// Gets or sets the width of the row-heading strip in pixels (state offset 1, spec §13): 29 in every sample.
    /// </summary>
    public byte RowHeadingWidth { get => _state[1]; set => _state[1] = value; }

    /// <summary>Gets or sets the first row shown, in the upper panes: where the window is scrolled to (offset 3).</summary>
    public ushort TopRow
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(3));
        set => BinaryPrimitives.WriteUInt16BigEndian(_state.AsSpan(3), value);
    }

    /// <summary>Gets or sets the first column shown, in the left panes (offset 11).</summary>
    public byte LeftColumn { get => _state[11]; set => _state[11] = value; }

    /// <summary>Gets or sets the active pane, 0 to 3 (offset 2); it picks the pane's <see cref="GetPatternPhase"/>.</summary>
    public byte ActivePane { get => _state[2]; set => _state[2] = value; }

    /// <summary>Gets or sets the first row shown in the lower panes (offset 5).</summary>
    public ushort TopRowLowerPanes { get => Word(5); set => SetWord(5, value); }

    /// <summary>Gets or sets the last row shown in the upper panes (offset 7).</summary>
    public ushort BottomRow { get => Word(7); set => SetWord(7, value); }

    /// <summary>Gets or sets the last row shown in the lower panes (offset 9).</summary>
    public ushort BottomRowLowerPanes { get => Word(9); set => SetWord(9, value); }

    /// <summary>Gets or sets the first column shown in the right panes (offset 12).</summary>
    public byte LeftColumnRightPanes { get => _state[12]; set => _state[12] = value; }

    /// <summary>Gets or sets the last column the left panes show, even in part (offset 13).</summary>
    public byte RightColumn { get => _state[13]; set => _state[13] = value; }

    /// <summary>Gets or sets the last column the right panes show, even in part (offset 14).</summary>
    public byte RightColumnRightPanes { get => _state[14]; set => _state[14] = value; }

    /// <summary>
    /// Gets or sets the last column the left panes show whole, its right gridline aside (offset 15), which Excel
    /// compares with the last column that is not hidden (spec §13).
    /// </summary>
    public ushort LastWholeColumn { get => Word(15); set => SetWord(15, value); }

    /// <summary>Gets or sets the last column the right panes show whole (offset 17).</summary>
    public ushort LastWholeColumnRightPanes { get => Word(17); set => SetWord(17, value); }

    /// <summary>
    /// Gets a pane's pattern phase, 0 to 7 (offsets 19–22): how many bytes Excel rotates its patterns by before
    /// drawing in the pane, so that patterns stay aligned as it scrolls (spec §13).
    /// </summary>
    public int GetPatternPhase(int pane) => _state[19 + CheckPane(pane)] & 7;

    /// <summary>Sets a pane's pattern phase.</summary>
    public void SetPatternPhase(int pane, int phase) => _state[19 + CheckPane(pane)] = (byte)(phase & 7);

    /// <summary>
    /// Gets whether a row on screen, counting from 0, is marked to be redrawn (Excel 1.5, version-18 state offsets
    /// 41–120). Excel clears the marks when it redraws, so a saved window has none; a 41-byte state has none.
    /// </summary>
    public bool IsRowMarkedForRedraw(int screenRow)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(screenRow);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(screenRow, 80);
        return HasVersion18State && _state[41 + screenRow] != 0;
    }

    private static int CheckPane(int pane) => (uint)pane < 4 ? pane : throw new ArgumentOutOfRangeException(nameof(pane));

    private ushort Word(int offset) => BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(offset));

    private void SetWord(int offset, ushort value) => BinaryPrimitives.WriteUInt16BigEndian(_state.AsSpan(offset), value);

    /// <summary>Gets or sets the active cell's row.</summary>
    public ushort ActiveRow
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(35));
        set => BinaryPrimitives.WriteUInt16BigEndian(_state.AsSpan(35), value);
    }

    /// <summary>Gets or sets the index of the active area within <see cref="Selection"/>.</summary>
    public ushort ActiveArea
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(33));
        set => BinaryPrimitives.WriteUInt16BigEndian(_state.AsSpan(33), value);
    }

    /// <summary>Gets or sets whether formulas are displayed instead of values.</summary>
    public bool DisplayFormulas { get => _state[26] != 0; set => _state[26] = (byte)(value ? 1 : 0); }

    /// <summary>Gets or sets whether gridlines are displayed.</summary>
    public bool DisplayGridlines { get => _state[27] != 0; set => _state[27] = (byte)(value ? 1 : 0); }

    /// <summary>Gets or sets whether row and column headings are displayed.</summary>
    public bool DisplayHeadings { get => _state[28] != 0; set => _state[28] = (byte)(value ? 1 : 0); }

    /// <summary>
    /// Gets or sets the vertical pixel position of the horizontal split: 0 for none, negative for a split the window is
    /// too small to show, which shows again when the window grows to fit it (spec §13).
    /// </summary>
    public short HorizontalSplit
    {
        get => BinaryPrimitives.ReadInt16BigEndian(_state.AsSpan(37));
        set => BinaryPrimitives.WriteInt16BigEndian(_state.AsSpan(37), value);
    }

    /// <summary>
    /// Gets or sets the horizontal pixel position of the vertical split: 0 for none, negative for a split the window is
    /// too small to show, which shows again when the window grows to fit it (spec §13).
    /// </summary>
    public short VerticalSplit
    {
        get => BinaryPrimitives.ReadInt16BigEndian(_state.AsSpan(39));
        set => BinaryPrimitives.WriteInt16BigEndian(_state.AsSpan(39), value);
    }

    /// <summary>Gets whether the state block is the 129-byte one of a version-18 file (Excel 1.5).</summary>
    public bool HasVersion18State => _state.Length == Version18StateSize;

    /// <summary>
    /// Gets or sets whether the panes are frozen (Excel 1.5, version-18 state offset 121; spec §13). Always false
    /// for a 41-byte state.
    /// </summary>
    public bool PanesFrozen
    {
        get => HasVersion18State && _state[121] != 0;
        set => Version18State()[121] = (byte)(value ? 1 : 0);
    }

    /// <summary>
    /// Gets or sets the first row below the split where Excel 1.5 froze the panes (version-18 state offset 123;
    /// spec §13), or null for a 41-byte state. Left over from memory until the window's panes are first frozen.
    /// </summary>
    public ushort? FrozenRow
    {
        get => HasVersion18State ? BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(123)) : null;
        set => BinaryPrimitives.WriteUInt16BigEndian(Version18State().AsSpan(123), value ?? 0);
    }

    /// <summary>
    /// Gets or sets the first column right of the split where Excel 1.5 froze the panes (version-18 state offset
    /// 125; spec §13), or null for a 41-byte state. Left over from memory until the window's panes are first frozen.
    /// </summary>
    public ushort? FrozenColumn
    {
        get => HasVersion18State ? BinaryPrimitives.ReadUInt16BigEndian(_state.AsSpan(125)) : null;
        set => BinaryPrimitives.WriteUInt16BigEndian(Version18State().AsSpan(125), value ?? 0);
    }

    /// <summary>
    /// Gets or sets the gridline and heading colour (Excel 1.5, version-18 state offsets 127 and 128; spec §13), or
    /// null for automatic. A 41-byte state is always automatic.
    /// </summary>
    public ExcelColor? GridlineColor
    {
        get => HasVersion18State && _state[127] == 0 ? (ExcelColor)_state[128] : null;
        set
        {
            var state = Version18State();
            state[127] = (byte)(value is null ? 1 : 0);
            state[128] = (byte)(value ?? 0);
        }
    }

    // The 129-byte state, a 41-byte one extended first as Excel 1.5 sets up a new window (0f.1c: zeros, the gridline
    // colour automatic).
    private byte[] Version18State()
    {
        if (!HasVersion18State)
        {
            var state = new byte[Version18StateSize];
            _state.CopyTo(state, 0);
            state[AutomaticColorOffset] = 1;
            _state = state;
        }

        return _state;
    }

    // The version-18 state's byte that is 1 while the gridline colour is automatic.
    private const int AutomaticColorOffset = 127;

    /// <summary>
    /// Creates the window Excel 1.03 saves for a new sheet, with A1 selected.
    /// </summary>
    public static ExcelWindow CreateDefault(bool macroSheet)
    {
        // The state Excel 1.03 saved for the empty sample sheet, with the active cell moved to A1.
        byte[] state =
        [
            0x00, 0x1D, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x12, 0x00, 0x12, 0x00, 0x00, 0x05, 0x06, 0x00,
            0x05, 0x00, 0x06, 0x00, 0x00, 0x00, 0x00, 0xFF, 0x2F, 0x0C, 0x00, 0x01, 0x01, 0xFF, 0x4B, 0x0E,
            0x55, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        ];
        var window = new ExcelWindow(0x3D, 0x09, 0x14F, 0x1F6, state) { DisplayFormulas = macroSheet };
        window.Selection.Add(new ExcelRange(0, 0, 0, 0));
        return window;
    }

    internal static ExcelWindow Read(BigEndianReader reader, int stateSize)
    {
        var window = new ExcelWindow(reader.ReadInt16(), reader.ReadInt16(), reader.ReadInt16(), reader.ReadInt16(), reader.ReadBytes(stateSize));
        int count = reader.ReadUInt16();
        for (int i = 0; i < count; i++)
        {
            // On disk: first row word, last row word, first column byte, last column byte.
            ushort firstRow = reader.ReadUInt16(), lastRow = reader.ReadUInt16();
            byte firstColumn = reader.ReadByte(), lastColumn = reader.ReadByte();
            window.Selection.Add(new ExcelRange(firstRow, firstColumn, lastRow, lastColumn));
        }

        return window;
    }

    internal void Write(BigEndianWriter writer, bool version18 = false)
    {
        writer.WriteByte(0xFF);
        WriteBody(writer, version18);
    }

    // The rectangle, state and selection: everything after the record's marker byte. A version-18 file gets the
    // 129-byte state, a 41-byte one extended as Excel 1.5 sets up a new window (0f.1c: zeros, gridline colour
    // automatic); a version-17 file gets the first 41 bytes, which cannot hold frozen panes or a gridline colour.
    internal void WriteBody(BigEndianWriter writer, bool version18 = false)
    {
        writer.WriteInt16(Top);
        writer.WriteInt16(Left);
        writer.WriteInt16(Bottom);
        writer.WriteInt16(Right);
        if (version18 && !HasVersion18State)
        {
            writer.WriteBytes(State);
            Span<byte> extra = stackalloc byte[Version18StateSize - StateSize];
            extra.Clear();
            extra[AutomaticColorOffset - StateSize] = 1;
            writer.WriteBytes(extra);
        }
        else if (!version18 && HasVersion18State)
        {
            if (PanesFrozen || GridlineColor is not null)
            {
                throw new InvalidOperationException("Frozen panes and gridline colours need a version-18 file.");
            }

            writer.WriteBytes(_state.AsSpan(0, StateSize));
        }
        else
        {
            writer.WriteBytes(State);
        }
        writer.WriteUInt16((ushort)Selection.Count);
        foreach (var range in Selection)
        {
            // A selection read from a file is written back as it was, whatever it holds.
            range.ValidateStorable(nameof(Selection));
            writer.WriteUInt16((ushort)range.FirstRow);
            writer.WriteUInt16((ushort)range.LastRow);
            writer.WriteByte((byte)range.FirstColumn);
            writer.WriteByte((byte)range.LastColumn);
        }
    }
}

/// <summary>The eight colours of Excel 1.5, in the order of <c>STR#</c> 263 (spec §7, §13).</summary>
public enum ExcelColor
{
    /// <summary>Black.</summary>
    Black = 0,

    /// <summary>White.</summary>
    White = 1,

    /// <summary>Red.</summary>
    Red = 2,

    /// <summary>Green.</summary>
    Green = 3,

    /// <summary>Blue.</summary>
    Blue = 4,

    /// <summary>Yellow.</summary>
    Yellow = 5,

    /// <summary>Magenta.</summary>
    Magenta = 6,

    /// <summary>Cyan.</summary>
    Cyan = 7,
}
