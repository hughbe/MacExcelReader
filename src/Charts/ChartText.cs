using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader.Charts;

/// <summary>
/// What a chart text object is attached to.
/// </summary>
public enum ChartTextKind
{
    /// <summary>Not attached.</summary>
    Unattached = 0,

    /// <summary>The chart title.</summary>
    ChartTitle = 1,

    /// <summary>The category-axis title.</summary>
    CategoryAxisTitle = 2,

    /// <summary>The value-axis title.</summary>
    ValueAxisTitle = 3,

    /// <summary>A data label attached to a series or point.</summary>
    DataLabel = 4,

    /// <summary>Free text placed anywhere on the chart, or an arrow (see <see cref="ChartText.IsArrow"/>).</summary>
    FreeText = 6,
}

/// <summary>
/// A chart text object (spec §16.7): a 46-byte record and, unless the text is automatic, a string.
/// Disk offsets are the memory offsets minus 2 for bytes 8–37, minus 2 for 38–43 and minus 4 for 46–49.
/// </summary>
public sealed class ChartText
{
    /// <summary>The size of the record in bytes.</summary>
    public const int RecordSize = 46;

    /// <summary>
    /// Creates a text object from a raw record.
    /// </summary>
    public ChartText(byte[] record, string? text = null)
    {
        ArgumentNullException.ThrowIfNull(record);
        if (record.Length != RecordSize)
        {
            throw new ArgumentException($"A text record is {RecordSize} bytes.", nameof(record));
        }

        Data = record;
        Text = text;
    }

    /// <summary>
    /// Creates a text object of the given kind.
    /// </summary>
    public static ChartText Create(ChartTextKind kind, string text)
    {
        var item = new ChartText(new byte[RecordSize], text) { Kind = kind };
        return item;
    }

    /// <summary>Gets the raw record.</summary>
    internal byte[] Data { get; }

    /// <summary>Gets the text object record's bytes, read-only; its fields are the properties below.</summary>
    public ReadOnlySpan<byte> Record => Data;

    /// <summary>Gets or sets the text; null when <see cref="IsAutomaticText"/> is set.</summary>
    public string? Text
    {
        get => _text;
        set => _text = PascalText.CheckOptional(value, nameof(value));
    }

    private string? _text;

    private ushort Flags
    {
        get => BinaryPrimitives.ReadUInt16BigEndian(Data.AsSpan(8));
        set => BinaryPrimitives.WriteUInt16BigEndian(Data.AsSpan(8), value);
    }

    private void SetFlag(int bit, bool value) => Flags = (ushort)(value ? Flags | (1 << bit) : Flags & ~(1 << bit));

    /// <summary>Gets or sets what the text is attached to.</summary>
    public ChartTextKind Kind
    {
        get => (ChartTextKind)(Data[3] & 0xF);
        set => Data[3] = (byte)((Data[3] & 0xF0) | ((int)value & 0xF));
    }

    /// <summary>Gets or sets the series number of a data label.</summary>
    public byte SeriesNumber { get => Data[4]; set => Data[4] = value; }

    /// <summary>Gets or sets the point number of a data label (255 = the whole series).</summary>
    public byte PointNumber { get => Data[5]; set => Data[5] = value; }

    /// <summary>
    /// Gets or sets whether the object is an arrow rather than text (memory offset 17). An arrow is a free object
    /// with automatic text and no string; its two points are the arrow's ends (spec §16.7).
    /// </summary>
    public bool IsArrow { get => ArrowLine.Pattern != ChartPattern.None; set => ArrowLine.Pattern = value ? ChartPattern.Solid : ChartPattern.None; }

    /// <summary>
    /// Gets an arrow's line: its pattern (memory offset 17), which is <see cref="ChartPattern.None"/> for text, and
    /// its shaft weight.
    /// </summary>
    public ChartLineFormat ArrowLine => _arrowLine ??= new(Data, 14);


    private ChartLineFormat? _arrowLine;

    /// <summary>Gets the text box's area format: border, background and the box Excel last drew it in.</summary>
    public ChartAreaFormat Area => _area ??= new(Data, 20);


    private ChartAreaFormat? _area;

    /// <summary>Gets the text's font descriptor (spec §16.4).</summary>
    public ChartFontDescriptor Font => _font ??= new(Data, 10);

    private ChartFontDescriptor? _font;

    /// <summary>Gets or sets the text's Macintosh font number, which Excel saves at mem 20 (spec §16.7).</summary>
    public byte SavedFontNumber { get => Data[18]; set => Data[18] = value; }

    /// <summary>Gets or sets the text's point size, which Excel saves at mem 21; 0 is the System font's 12.</summary>
    public byte SavedFontSize { get => Data[SavedFontSizeOffset]; set => Data[SavedFontSizeOffset] = value; }

    // The saved font size's offset in the record (spec §16.7).
    internal const int SavedFontSizeOffset = 19;

    /// <summary>Gets the text's font as Excel draws it: the saved number and size, with the style's bold and italic.</summary>
    public ChartFont GetFont() => new(SavedFontNumber, SavedFontSize == 0 ? 12 : SavedFontSize, Font.IsBold, Font.IsItalic);

    /// <summary>Sets the text's font as Excel saves it: the codes, the number and size, and the style.</summary>
    public void SetFont(ChartFont font)
    {
        Font.SetCodes(font);
        SavedFontNumber = (byte)font.Family;
        SavedFontSize = (byte)font.Size;
    }

    /// <summary>
    /// Gets or sets the text's horizontal position in thousandths of the chart's drawing rectangle (mem 0), which
    /// Excel keeps in step with its box (spec §16.7).
    /// </summary>
    public short HorizontalPosition { get => (short)Word(0); set => SetWord(0, (ushort)value); }

    /// <summary>Gets or sets an arrow tip's horizontal position in thousandths of the drawing rectangle (mem 38).</summary>
    public short ArrowTipHorizontalPosition { get => (short)Word(36); set => SetWord(36, (ushort)value); }

    /// <summary>
    /// Gets or sets an arrow's tip, where its head is drawn, in twips (mem 46 and 48, spec §16.7). Its tail is the
    /// point of its box nearest the tip.
    /// </summary>
    public ChartPoint ArrowTip
    {
        get => new((short)Word(44), (short)Word(42));
        set
        {
            SetWord(44, (ushort)value.X);
            SetWord(42, (ushort)value.Y);
        }
    }

    /// <summary>Gets or sets an arrow's head width.</summary>
    public ArrowHeadWidth HeadWidth { get => (ArrowHeadWidth)((Word(18) >> 12) & 3); set => SetWord(18, (ushort)((Word(18) & ~0x3000) | (((int)value & 3) << 12))); }

    /// <summary>Gets or sets an arrow's head length; <see cref="ArrowHeadLength.None"/> means no head.</summary>
    public ArrowHeadLength HeadLength { get => (ArrowHeadLength)((Word(18) >> 8) & 3); set => SetWord(18, (ushort)((Word(18) & ~0x0300) | (((int)value & 3) << 8))); }

    /// <summary>
    /// Gets or sets an arrow's head style. Setting <see cref="ArrowHeadStyle.None"/> sets the length to
    /// <see cref="ArrowHeadLength.None"/>; setting a head on an arrow without one gives it a medium length.
    /// </summary>
    public ArrowHeadStyle HeadStyle
    {
        get => HeadLength == ArrowHeadLength.None ? ArrowHeadStyle.None : (Word(18) & 0x0080) != 0 ? ArrowHeadStyle.Open : ArrowHeadStyle.Filled;
        set
        {
            if (value == ArrowHeadStyle.None)
            {
                HeadLength = ArrowHeadLength.None;
                return;
            }

            if (HeadLength == ArrowHeadLength.None)
            {
                HeadLength = ArrowHeadLength.Medium;
            }

            SetWord(18, (ushort)(value == ArrowHeadStyle.Open ? Word(18) | 0x0080 : Word(18) & ~0x0080));
        }
    }

    private ushort Word(int offset) => System.Buffers.Binary.BinaryPrimitives.ReadUInt16BigEndian(Data.AsSpan(offset));

    private void SetWord(int offset, ushort value) => System.Buffers.Binary.BinaryPrimitives.WriteUInt16BigEndian(Data.AsSpan(offset), value);

    /// <summary>Gets or sets whether the text is generated automatically (no string is stored).</summary>
    public bool IsAutomaticText { get => (Flags & 0x2000) != 0; set => SetFlag(13, value); }

    /// <summary>Gets or sets vertical orientation.</summary>
    public bool IsVertical { get => (Flags & 0x1000) != 0; set => SetFlag(12, value); }

    /// <summary>Gets or sets the horizontal alignment (text options bits 11–9).</summary>
    public ChartHorizontalAlignment HorizontalAlignment
    {
        get => (ChartHorizontalAlignment)((Flags >> 9) & 7);
        set => Flags = (ushort)((Flags & ~0x0E00) | (((int)value & 7) << 9));
    }

    /// <summary>Gets or sets the vertical alignment (text options bits 8–6).</summary>
    public ChartVerticalAlignment VerticalAlignment
    {
        get => (ChartVerticalAlignment)((Flags >> 6) & 7);
        set => Flags = (ushort)((Flags & ~0x01C0) | (((int)value & 7) << 6));
    }

    /// <summary>Gets or sets "show key".</summary>
    public bool ShowKey { get => (Flags & 0x20) != 0; set => SetFlag(5, value); }

    /// <summary>Gets or sets "show value".</summary>
    public bool ShowValue { get => (Flags & 0x10) != 0; set => SetFlag(4, value); }

    /// <inheritdoc/>
    public override string ToString() => $"{Kind}: {Text}";
}
