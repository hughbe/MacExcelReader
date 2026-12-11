using System.Buffers.Binary;

namespace MacExcelReader.Charts;

/// <summary>
/// The chart type (chart header word 2).
/// </summary>
public enum ChartType : ushort
{
    /// <summary>Column chart, or bar chart when <see cref="Chart.IsBar"/> is set.</summary>
    ColumnOrBar = 1,

    /// <summary>Line chart.</summary>
    Line = 2,

    /// <summary>Pie chart.</summary>
    Pie = 3,

    /// <summary>Area chart.</summary>
    Area = 4,

    /// <summary>Scatter chart.</summary>
    Scatter = 5,
}

/// <summary>
/// An axis of a chart, as the scale methods of <see cref="ChartDocument"/> choose one.
/// </summary>
public enum ChartAxisKind
{
    /// <summary>The value axis.</summary>
    Value,

    /// <summary>The category axis: a scatter chart's X axis, which has a scale of its own.</summary>
    Category,
}

/// <summary>
/// A chart text's font as Excel opens it (spec §16.4): a Macintosh font number (0 the System font, 1 the application
/// font, Geneva), a point size, and the style.
/// </summary>
public readonly record struct ChartFont(int Family, int Size, bool Bold, bool Italic);

/// <summary>
/// The legend position (bits 15–13 of chart-structure word 156).
/// </summary>
public enum LegendPosition
{
    /// <summary>Bottom.</summary>
    Bottom = 0,

    /// <summary>Corner.</summary>
    Corner = 1,

    /// <summary>Top.</summary>
    Top = 2,

    /// <summary>Vertical (right).</summary>
    Vertical = 3,
}

/// <summary>
/// Tick mark style.
/// </summary>
public enum TickMarkType
{
    /// <summary>No tick marks.</summary>
    Invisible = 0,

    /// <summary>Inside the axis.</summary>
    Inside = 1,

    /// <summary>Outside the axis.</summary>
    Outside = 2,

    /// <summary>Crossing the axis.</summary>
    Cross = 3,
}

/// <summary>
/// Tick label position.
/// </summary>
public enum TickLabelPosition
{
    /// <summary>No labels.</summary>
    None = 0,

    /// <summary>Next to the axis.</summary>
    NextToAxis = 1,

    /// <summary>Low.</summary>
    Low = 2,

    /// <summary>High.</summary>
    High = 3,
}

/// <summary>
/// One chart of a chart document (spec §16.5): the main chart or the overlay chart.
/// </summary>
public sealed class Chart
{
    /// <summary>The size of the chart record in bytes.</summary>
    public const int RecordSize = 378;

    /// <summary>The size of a scale record in bytes.</summary>
    public const int ScaleSize = 44;

    /// <summary>On-disk offset of the category axis record.</summary>
    public const int CategoryAxisOffset = 40;

    /// <summary>On-disk offset of the value axis record.</summary>
    public const int ValueAxisOffset = 64;

    /// <summary>On-disk offset of the value-axis scale record.</summary>
    public const int ValueScaleOffset = 88;

    /// <summary>
    /// Creates a chart from a raw record.
    /// </summary>
    public Chart(byte[] record)
    {
        ArgumentNullException.ThrowIfNull(record);
        if (record.Length != RecordSize)
        {
            throw new ArgumentException($"A chart record is {RecordSize} bytes.", nameof(record));
        }

        Data = record;
        ChartArea = new(Data, 24);
        PlotArea = new(Data, 138);
        LegendArea = new(Data, 160);
        DropLines = new(Data, 254);
        HiLoLines = new(Data, 258);
        DefaultSeriesFormat = new(Data, 366);
        CategoryAxis = new(Data, CategoryAxisOffset);
        ValueAxis = new(Data, ValueAxisOffset);
        ValueScale = new(Data, ValueScaleOffset);
        LegendFont = new(Data, 156);
    }

    /// <summary>Gets the raw 378-byte chart record.</summary>
    internal byte[] Data { get; }

    /// <summary>Gets the chart record's bytes, read-only; its fields are the properties below (spec §16.5).</summary>
    public ReadOnlySpan<byte> Record => Data;

    /// <summary>Gets or sets the X-axis scale record of a scatter chart (44 bytes), or null.</summary>
    internal byte[]? XAxisScale
    {
        get => _xAxisScale;
        set
        {
            _xAxisScale = value;
            XScale = value is null ? null : new ChartScale(value, 0);
        }
    }

    private byte[]? _xAxisScale;

    /// <summary>Gets the text objects: titles first, then attached and free text.</summary>
    public List<ChartText> Texts { get; } = [];

    /// <summary>
    /// Gets a copy of built-in text object −2, the template for a series' data label (record offset 266, spec §16.5,
    /// §16.8): its font, alignment and box; or sets the template to a copy of a text object's record. Changing the
    /// copy changes the chart only once it is set back.
    /// </summary>
    public ChartText SeriesLabelTemplate
    {
        get => new(Data.AsSpan(SeriesLabelTemplateOffset, ChartText.RecordSize).ToArray());
        set => value.Record.CopyTo(Data.AsSpan(SeriesLabelTemplateOffset, ChartText.RecordSize));
    }

    /// <summary>
    /// Gets a copy of built-in text object −1, the template for each data point's label (record offset 312), or sets
    /// it to a copy of a text object's record.
    /// </summary>
    public ChartText PointLabelTemplate
    {
        get => new(Data.AsSpan(PointLabelTemplateOffset, ChartText.RecordSize).ToArray());
        set => value.Record.CopyTo(Data.AsSpan(PointLabelTemplateOffset, ChartText.RecordSize));
    }

    /// <summary>Gets the per-series word list (ignored by Excel on load).</summary>
    public List<ushort> SeriesWords { get; } = [];

    /// <summary>Gets the data-point formats: one for each series (or point) whose format is its own (spec §16.8).</summary>
    public List<ChartPointFormat> PointFormats { get; } = [];

    /// <summary>
    /// Gets the top and left margins, in twips, of the chart's drawing rectangle, which Excel centres in the window's
    /// drawing size when it draws the chart (record offsets 14 and 16).
    /// </summary>
    public (short Top, short Left) DrawingMargins
    {
        get => (unchecked((short)GetWord(14)), unchecked((short)GetWord(16)));
        set
        {
            SetWord(14, unchecked((ushort)value.Top));
            SetWord(16, unchecked((ushort)value.Left));
        }
    }

    /// <summary>Gets the chart area's format: border, background and the box Excel last drew it in.</summary>
    public ChartAreaFormat ChartArea { get; }

    /// <summary>Gets the plot area's format; its box is relative to the chart area.</summary>
    public ChartAreaFormat PlotArea { get; }

    /// <summary>Gets the legend's area format.</summary>
    public ChartAreaFormat LegendArea { get; }

    /// <summary>Gets the drop lines (line and area charts).</summary>
    public ChartLineFormat DropLines { get; }

    /// <summary>Gets the hi-lo lines (line charts).</summary>
    public ChartLineFormat HiLoLines { get; }

    /// <summary>
    /// Gets the number of categories, which Excel 1.00 and 1.03 work out when they draw the chart (header byte 4; 0 in
    /// overlays). Excel 1.5 writes the count as a word over bytes 4–5 instead: see <see cref="Excel15CategoryCount"/>.
    /// </summary>
    public byte CategoryCount => Data[4];

    /// <summary>
    /// Gets the header word at bytes 4–5, which is the number of categories in a chart Excel 1.5 saved last. Excel
    /// 1.00 and 1.03 never write byte 5, so in their files it is whatever the chart had before (spec §16.5).
    /// </summary>
    public ushort Excel15CategoryCount => GetWord(4);

    /// <summary>
    /// Gets or sets the four overlay option flags (bits 11–8 of record word 22): Excel sets all of them when it makes
    /// an overlay; bits 11–10 have no effect, and bits 9 and 8 are <see cref="SharesValueAxisScale"/> and
    /// <see cref="SharesXAxisScale"/> (spec §16.5).
    /// </summary>
    public int OverlayFlags { get => Data[22] & 0x0F; set => Data[22] = (byte)((Data[22] & 0xF0) | (value & 0x0F)); }

    /// <summary>
    /// Gets or sets whether an overlay chart's value axis is scaled over the data of both charts, so the overlay plots
    /// against the main chart's value axis (record offset 22, bit 9). Excel sets it when it makes an overlay.
    /// </summary>
    public bool SharesValueAxisScale { get => (Data[22] & 0x02) != 0; set => Data[22] = (byte)(value ? Data[22] | 0x02 : Data[22] & ~0x02); }

    /// <summary>
    /// Gets or sets the same for the X axis of a scatter overlay (record offset 22, bit 8).
    /// </summary>
    public bool SharesXAxisScale { get => (Data[22] & 0x01) != 0; set => Data[22] = (byte)(value ? Data[22] | 0x01 : Data[22] & ~0x01); }

    /// <summary>Gets the chart's default series format (the point-format record at offset 366).</summary>
    public ChartPointFormat DefaultSeriesFormat { get; }

    /// <summary>
    /// Adds a data-point format record for one series (or one point of a chart with one series), starting as a copy
    /// of the default series format.
    /// </summary>
    public ChartPointFormat AddPointFormat(byte seriesOrPoint)
    {
        var format = new ChartPointFormat(Data.AsSpan(366, ChartPointFormat.RecordSize).ToArray()) { SeriesOrPoint = seriesOrPoint };
        PointFormats.Add(format);
        return format;
    }

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(Data.AsSpan(offset));

    private void SetWord(int offset, ushort value) => BinaryPrimitives.WriteUInt16BigEndian(Data.AsSpan(offset), value);

    private bool GetBit(int offset, int bit) => (GetWord(offset) & (1 << bit)) != 0;

    private void SetBit(int offset, int bit, bool value)
    {
        ushort word = GetWord(offset);
        SetWord(offset, (ushort)(value ? word | (1 << bit) : word & ~(1 << bit)));
    }

    private int GetField(int offset, int shift, int bits) => (GetWord(offset) >> shift) & ((1 << bits) - 1);

    private void SetField(int offset, int shift, int bits, int value)
    {
        int mask = ((1 << bits) - 1) << shift;
        SetWord(offset, (ushort)((GetWord(offset) & ~mask) | ((value << shift) & mask)));
    }

    /// <summary>Gets or sets the chart type.</summary>
    public ChartType Type { get => (ChartType)GetWord(2); set => SetWord(2, (ushort)value); }

    /// <summary>Gets or sets whether a column chart is drawn as horizontal bars.</summary>
    public bool IsBar { get => GetBit(0, 12); set => SetBit(0, 12, value); }

    /// <summary>Gets or sets whether series are stacked.</summary>
    public bool IsStacked { get => GetBit(0, 13); set => SetBit(0, 13, value); }

    /// <summary>Gets or sets whether the chart has a legend (header word 0, bit 15; set by LEGEND and Chart > Add Legend).</summary>
    public bool HasLegend { get => GetBit(0, 15); set => SetBit(0, 15, value); }

    /// <summary>Gets or sets whether a stacked chart is drawn as 100%.</summary>
    public bool IsPercent { get => GetBit(0, 14); set => SetBit(0, 14, value); }

    /// <summary>Gets or sets whether colours vary by category.</summary>
    public bool VaryByCategory { get => GetBit(0, 11); set => SetBit(0, 11, value); }

    /// <summary>Gets or sets automatic series distribution (overlay chart).</summary>
    public bool AutomaticSeriesDistribution { get => GetBit(0, 10); set => SetBit(0, 10, value); }

    /// <summary>Gets or sets the first series in the overlay chart (overlay chart).</summary>
    public int FirstOverlaySeries { get => GetField(0, 2, 8); set => SetField(0, 2, 8, value); }

    /// <summary>
    /// Gets or sets how far below the room the chart area's border and title leave the plot area's upper edge lies, in
    /// twips, as Excel last laid the chart out: the legend and the labels' room above the plot area, or 0 (chart header
    /// word 6, spec §16.5). Excel stands the title on it when it draws the chart.
    /// </summary>
    public short GapAbovePlot { get => unchecked((short)GetWord(6)); set => SetWord(6, unchecked((ushort)value)); }

    /// <summary>Gets or sets the column/bar overlap percentage; negative when "Overlapped" is on.</summary>
    public short Overlap { get => unchecked((short)GetWord(8)); set => SetWord(8, unchecked((ushort)value)); }

    /// <summary>Gets or sets the column/bar cluster spacing percentage.</summary>
    public short ClusterSpacing { get => unchecked((short)GetWord(10)); set => SetWord(10, unchecked((ushort)value)); }

    /// <summary>Gets or sets the angle of the first pie slice in degrees.</summary>
    public short FirstSliceAngle { get => unchecked((short)GetWord(12)); set => SetWord(12, unchecked((ushort)value)); }

    /// <summary>Gets a view of the category axis record.</summary>
    public ChartAxis CategoryAxis { get; }

    /// <summary>Gets a view of the value axis record.</summary>
    public ChartAxis ValueAxis { get; }

    /// <summary>Gets a view of the value-axis scale.</summary>
    public ChartScale ValueScale { get; }

    /// <summary>
    /// Gives the chart an X-axis scale, as a scatter chart has, all automatic, unless it has one, and returns it.
    /// </summary>
    public ChartScale AddXScale()
    {
        if (XScale is { } existing)
        {
            return existing;
        }

        XAxisScale = new byte[ScaleSize];
        var x = XScale!;
        x.AutomaticMinimum = x.AutomaticMaximum = x.AutomaticMajorUnit = x.AutomaticMinorUnit = x.AutomaticCrossesAt = true;
        return x;
    }

    /// <summary>Removes the chart's X-axis scale.</summary>
    public void RemoveXScale() => XAxisScale = null;

    /// <summary>Gets a view of the X-axis scale of a scatter chart, or null.</summary>
    public ChartScale? XScale { get; private set; }

    /// <summary>Gets or sets the category number the value axis crosses at.</summary>
    public byte ValueAxisCrossesAtCategory { get => Data[132]; set => Data[132] = value; }

    /// <summary>Gets or sets whether the value axis crosses between categories.</summary>
    public bool ValueAxisCrossesBetweenCategories
    {
        get => (Data[133] & 0x80) != 0;
        set => Data[133] = (byte)(value ? Data[133] | 0x80 : Data[133] & ~0x80);
    }

    /// <summary>Gets or sets whether the value axis crosses at the maximum category.</summary>
    public bool ValueAxisCrossesAtMaximumCategory
    {
        get => (Data[133] & 0x40) != 0;
        set => Data[133] = (byte)(value ? Data[133] | 0x40 : Data[133] & ~0x40);
    }

    /// <summary>Gets or sets whether categories are in reverse order.</summary>
    public bool CategoriesInReverseOrder
    {
        get => (Data[133] & 0x20) != 0;
        set => Data[133] = (byte)(value ? Data[133] | 0x20 : Data[133] & ~0x20);
    }

    /// <summary>Gets or sets the number of categories between tick labels.</summary>
    public byte CategoriesBetweenTickLabels { get => Data[134]; set => Data[134] = value; }

    /// <summary>Gets or sets the legend position.</summary>
    public LegendPosition LegendPosition { get => (LegendPosition)GetField(154, 13, 3); set => SetField(154, 13, 3, (int)value); }

    /// <summary>
    /// Gets or sets the code for the space between the legend's entries and around them, (code + 2) × 40 twips:
    /// 1 in charts Excel makes, 0 in the library's (bits 12–10 of the legend word, spec §16.5).
    /// </summary>
    public int LegendSpacingCode { get => GetField(154, 10, 3); set => SetField(154, 10, 3, value); }

    /// <summary>Gets the space between the legend's entries and around them, in twips.</summary>
    public int LegendSpacing => (LegendSpacingCode + 2) * 40;

    /// <summary>
    /// Gets or sets the legend's Macintosh font number, which Excel hides in bits 8–1 of the legend word and restores
    /// on load when the chart version has bit 2 set (spec §16.4, §16.5).
    /// </summary>
    public int LegendSavedFontNumber { get => GetField(154, 1, 8); set => SetField(154, 1, 8, value); }

    /// <summary>Gets or sets the legend's point size, which Excel hides in byte 7 of the legend's area format; 0 is 12.</summary>
    public byte LegendSavedFontSize { get => Data[167]; set => Data[167] = value; }

    /// <summary>Gets the legend's font descriptor (spec §16.4).</summary>
    public ChartFontDescriptor LegendFont { get; }

    /// <summary>
    /// Gets the legend's font as Excel 1.00 opens it: the hidden number and size when the version has bit 2 set,
    /// otherwise converted from the Microsoft Chart codes (spec §16.4).
    /// </summary>
    public ChartFont GetLegendFont(int version) => LegendFont.Resolve(version, LegendSavedFontNumber, LegendSavedFontSize == 0 ? 12 : LegendSavedFontSize);

    /// <summary>Sets the legend's font as Excel saves it: the codes, the hidden number and size, and the style.</summary>
    public void SetLegendFont(ChartFont font)
    {
        LegendFont.SetCodes(font);
        LegendSavedFontNumber = font.Family;
        LegendSavedFontSize = (byte)font.Size;
    }

    /// <summary>Gets or sets the number of text objects as stored (updated on write).</summary>
    internal ushort StoredTextCount { get => GetWord(264); set => SetWord(264, value); }

    internal ushort StoredSeriesWordCount { get => GetWord(360); set => SetWord(360, value); }

    // The two words at 18 and 20 that Save builds for the file (spec §16.5): the first 1 for the overlay, the second 2
    // for a main chart that has one, both 0 for a lone chart.
    internal void SetOverlayRole(bool isOverlay, bool hasOverlay)
    {
        SetWord(18, (ushort)(isOverlay ? 1 : 0));
        SetWord(20, (ushort)(hasOverlay ? 2 : 0));
    }

    internal ushort StoredPointFormatCount { get => GetWord(364); set => SetWord(364, value); }

    // The head of Excel's in-memory list of data-point formats (spec §16.5, record offset 362). Open builds the list
    // only when the count at 364 is not 0, and otherwise keeps this word and walks it, so it must be 0 then.
    internal ushort PointFormatListHead { get => GetWord(362); set => SetWord(362, value); }

    internal bool HasXScaleMarker
    {
        get => GetWord(136) != 0;
        set => SetWord(136, (ushort)(value ? Math.Max(GetWord(136), (ushort)1) : 0));
    }

    /// <summary>
    /// Creates a chart record with the given type and Excel's usual option values.
    /// </summary>
    public static Chart Create(ChartType type)
    {
        var chart = new Chart(new byte[RecordSize]) { Type = type, ClusterSpacing = 50, CategoriesBetweenTickLabels = 1, ValueAxisCrossesAtCategory = 1 };
        chart.ValueAxisCrossesBetweenCategories = true;
        chart.CategoryAxis.TickLabelPosition = TickLabelPosition.NextToAxis;
        chart.ValueAxis.TickLabelPosition = TickLabelPosition.NextToAxis;
        chart.CategoryAxis.MajorTickMarks = TickMarkType.Outside;
        chart.ValueAxis.MajorTickMarks = TickMarkType.Outside;
        chart.CategoryAxis.Line.Pattern = ChartPattern.Solid;
        chart.ValueAxis.Line.Pattern = ChartPattern.Solid;
        // The default series format Excel writes: solid automatic line, hollow diamonds, automatic marker and area.
        // Without it the series are invisible (spec §16.8).
        Convert.FromHexString("00010C00000000" + "02B0000000").CopyTo(chart.Data, 366);
        // The data-label templates, built-in text objects -2 and -1, as a chart Excel 1.00 makes has them: data labels
        // in Geneva 9 with automatic text, the point labels showing their values (spec §16.5). Without them Excel
        // labels a series or point with the series' name.
        Convert.FromHexString("00054004000000006040000100C000000C00030900000C000000F000000000000000000000054004000000000000").CopyTo(chart.Data, 266);
        Convert.FromHexString("00054004000000006050000100C000000C00030900000C000000F000000000000000000000054004000000000000").CopyTo(chart.Data, 312);
        var scale = chart.ValueScale;
        scale.AutomaticMinimum = scale.AutomaticMaximum = scale.AutomaticMajorUnit = scale.AutomaticMinorUnit = scale.AutomaticCrossesAt = true;
        if (type == ChartType.Scatter)
        {
            chart.AddXScale();
        }

        return chart;
    }

    /// <summary>
    /// Creates the chart record Excel 1.00 makes for a new chart (spec §16.5, "A new chart"): a column chart with
    /// 50% cluster spacing, crossing tick marks, tick labels and legend in Geneva 9, a vertical legend in a white box,
    /// and the default series format with automatic line, area and marker. The fields Excel works out when it draws
    /// the chart (the category count, margins, boxes, tick lengths and positions, and the automatic scale) are 0.
    /// </summary>
    public static Chart CreateNew() => CreateNew(ExcelVersion.Excel100);

    /// <summary>
    /// Creates the chart record the given release makes for a new chart (spec §16.5, "A new chart"): Excel 1.00's, with
    /// every font Geneva 10 from Excel 1.03 on, and Excel 1.5's further bytes.
    /// </summary>
    public static Chart CreateNew(ExcelVersion version) => new(NewRecordFor(version));

    // A new chart's record in a release (`Chart Commands` in each release). Excel 1.03 gives a new font the default font
    // it reads from its resources, Geneva 10, where 1.00 sets Geneva 9 (docs/Display.md): the tick labels', the legend's
    // and the two label templates' saved sizes. Excel 1.5 also sets its colours and a few bytes of its own (below).
    private static byte[] NewRecordFor(ExcelVersion version)
    {
        var chart = new Chart(Convert.FromHexString(NewRecord));
        if (version >= ExcelVersion.Excel103)
        {
            chart.CategoryAxis.SavedFontSize = chart.ValueAxis.SavedFontSize = DefaultFontSize103;
            chart.LegendSavedFontSize = DefaultFontSize103;
            chart.Data[SeriesLabelTemplateOffset + ChartText.SavedFontSizeOffset] = DefaultFontSize103;
            chart.Data[PointLabelTemplateOffset + ChartText.SavedFontSizeOffset] = DefaultFontSize103;
        }

        if (version >= ExcelVersion.Excel150)
        {
            foreach (var (offset, value) in s_newRecord150)
            {
                chart.Data[offset] = value;
            }
        }

        return chart.Data;
    }

    // The size of the default font Excel 1.03 and later read from their resources.
    private const byte DefaultFontSize103 = 10;

    // The built-in text objects' offsets in the record (spec §16.5).
    private const int SeriesLabelTemplateOffset = 266, PointLabelTemplateOffset = 312;

    // The bytes Excel 1.5 sets in a new chart's record beyond 1.03's, the same in all 122 charts of `Chart Commands`:
    // the overlay-option word's low byte, byte 4 of the chart area's, plot area's and legend's area formats and of the
    // label templates' (their foreground colour 1), the chart area's automatic-area bit clear, and byte 10 of object −2.
    private static readonly (int Offset, byte Value)[] s_newRecord150 =
        [(23, 0x3F), (28, 0x10), (30, 0xE0), (142, 0x10), (164, 0x10), (276, 0x02), (290, 0x10), (336, 0x10)];

    // The offset and size of the default series format in the record.
    private const int DefaultSeriesFormatOffset = 366;

    /// <summary>
    /// Gives the chart a new chart's record again (spec §16.5, "A new chart"), as Gallery > Preferred does with the
    /// preferred format Excel starts with: the record's fields, data-point formats and X-axis scale. Its text objects
    /// and series stay.
    /// </summary>
    internal void RestoreNewRecord(ExcelVersion version)
    {
        NewRecordFor(version).CopyTo(Data, 0);
        PointFormats.Clear();
        XAxisScale = null;
    }

    /// <summary>Gives the chart a new chart's default series format again (spec §16.8).</summary>
    internal void RestoreNewDefaultSeriesFormat()
        => Convert.FromHexString(NewRecord.AsSpan(2 * DefaultSeriesFormatOffset)).CopyTo(Data, DefaultSeriesFormatOffset);

    // Excel 1.00's new chart record by section, as its 34 New charts in the experiments have it.
    private const string NewRecord =
        "040000010000000000000032000000000000" + // 0: header: automatic series distribution, column, spacing 50
        "000000000000" + // 18: built for the file
        "00000C000000F0000000000000000000" + // 24: chart area
        "3018000100C000000000000000010C0400000C2400000C00" + // 40: category axis
        "3018000100C000000000000000010C0400000C2400000C00" + // 64: value axis
        "00000000000000000000000000000000000000000000000000000000000000000000000000000000F8000000" + // 88: value scale, all automatic
        "01800100000000000C000000F00000000000000000006406000100C000010C000005F0090000000000000000" + // 132: crossing, plot area, legend
        "000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000" + // 176: zero
        "00000C0000000C00" + // 254: drop and hi-lo lines
        "00000000" + // 262: pointer, text count
        "00054004000000006040000100C000000C00030900000C000000F000000000000000000000054004000000000000" + // 266: text object -2
        "00054004000000006050000100C000000C00030900000C000000F000000000000000000000054004000000000000" + // 312: text object -1
        "0000000000000000" + // 358: pointer, counts
        "00010C0000000000B0000000"; // 366: default series format
}

/// <summary>
/// A view of an axis record inside a chart record (spec §16.5).
/// </summary>
public sealed class ChartAxis
{
    private readonly byte[] _data;
    private readonly int _offset;

    internal ChartAxis(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
        Line = new(data, offset + 12);
        MajorGridlines = new(data, offset + 16);
        MinorGridlines = new(data, offset + 20);
        Font = new(data, offset + 2);
    }

    private ushort Word => BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset));

    private void SetField(int shift, int value)
    {
        int mask = 0xF << shift;
        BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset), (ushort)((Word & ~mask) | ((value << shift) & mask)));
    }

    /// <summary>Gets or sets the major tick marks.</summary>
    public TickMarkType MajorTickMarks { get => (TickMarkType)((Word >> 12) & 0xF); set => SetField(12, (int)value); }

    /// <summary>Gets or sets the minor tick marks.</summary>
    public TickMarkType MinorTickMarks { get => (TickMarkType)((Word >> 8) & 0xF); set => SetField(8, (int)value); }

    /// <summary>Gets or sets the tick label position.</summary>
    public TickLabelPosition TickLabelPosition { get => (TickLabelPosition)((Word >> 4) & 0xF); set => SetField(4, (int)value); }

    /// <summary>Gets the axis line; <see cref="ChartPattern.None"/> hides the axis.</summary>
    public ChartLineFormat Line { get; }

    /// <summary>Gets the major gridlines; <see cref="ChartPattern.None"/> hides them.</summary>
    public ChartLineFormat MajorGridlines { get; }

    /// <summary>Gets the minor gridlines; <see cref="ChartPattern.None"/> hides them.</summary>
    public ChartLineFormat MinorGridlines { get; }

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + offset));

    private void SetWord(int offset, ushort value) => BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + offset), value);

    /// <summary>
    /// Gets or sets where Excel last drew the tick labels, in twips; 0 when the axis has no tick labels. A pie chart keeps
    /// the room its labels took: the category axis's, what came off each side of the pie; the value axis's, what came off
    /// above it.
    /// </summary>
    public short TickLabelsAt { get => unchecked((short)GetWord(8)); set => SetWord(8, unchecked((ushort)value)); }

    /// <summary>Gets or sets where Excel last drew the axis line, in twips, from the crossing settings.</summary>
    public short LineAt { get => unchecked((short)GetWord(10)); set => SetWord(10, unchecked((ushort)value)); }

    /// <summary>Gets or sets the tick-mark length in twips, which Excel works out when it draws the chart.</summary>
    public short TickLength { get => unchecked((short)GetWord(6)); set => SetWord(6, unchecked((ushort)value)); }

    /// <summary>Gets the tick labels' font descriptor (spec §16.4).</summary>
    public ChartFontDescriptor Font { get; }

    /// <summary>
    /// Gets or sets the tick labels' Macintosh font number that Excel hides in bits 9–2 of the axis line's word, and
    /// restores on load when the chart version has bit 2 set (spec §16.4). 0 is the System font.
    /// </summary>
    public int SavedFontNumber { get => GetHidden(14); set => SetHidden(14, value); }

    /// <summary>
    /// Gets or sets the tick labels' point size that Excel hides in bits 9–2 of the major gridlines' word (spec §16.4);
    /// 0 is the System font's size, 12.
    /// </summary>
    public int SavedFontSize { get => GetHidden(18); set => SetHidden(18, value); }

    /// <summary>
    /// Gets the tick labels' font as Excel 1.00 opens it: the hidden number and size when the chart version has bit
    /// 2 set, otherwise converted from the Microsoft Chart codes (spec §16.4).
    /// </summary>
    public ChartFont GetFont(int version) => Font.Resolve(version, SavedFontNumber, SavedFontSize == 0 ? 12 : SavedFontSize);

    /// <summary>Sets the tick labels' font as Excel saves it: the codes, the hidden number and size, and the style.</summary>
    public void SetFont(ChartFont font)
    {
        Font.SetCodes(font);
        SavedFontNumber = font.Family;
        SavedFontSize = font.Size;
    }

    private int GetHidden(int offset) => (BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + offset)) >> 2) & 0xFF;

    private void SetHidden(int offset, int value)
    {
        var span = _data.AsSpan(_offset + offset);
        ushort word = BinaryPrimitives.ReadUInt16BigEndian(span);
        BinaryPrimitives.WriteUInt16BigEndian(span, (ushort)((word & ~0x3FC) | ((value & 0xFF) << 2)));
    }
}

/// <summary>
/// A view of a 4-byte line format (spec §16.4): axis lines, gridlines, drop and hi-lo lines, arrow shafts.
/// </summary>
public sealed class ChartLineFormat
{
    private readonly byte[] _data;
    private readonly int _offset;

    internal ChartLineFormat(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
    }

    /// <summary>
    /// Gets or sets Excel 1.5's colour of the line (byte 0), which gives way to the automatic colour while the line is
    /// <see cref="Automatic"/>. Excel 1.00 to 1.04 write 0 in a new format (spec §16.4).
    /// </summary>
    public ExcelColor Color { get => (ExcelColor)_data[_offset]; set => _data[_offset] = (byte)value; }

    /// <summary>Gets or sets the pattern; <see cref="ChartPattern.None"/> means the line is not drawn.</summary>
    public ChartPattern Pattern { get => (ChartPattern)_data[_offset + 1]; set => _data[_offset + 1] = (byte)value; }

    /// <summary>Gets or sets the weight.</summary>
    public ChartLineWeight Weight
    {
        get => (ChartLineWeight)((BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + 2)) >> 12) & 0xF);
        set
        {
            ushort word = BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + 2));
            BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + 2), (ushort)((word & 0x0FFF) | (((int)value & 0xF) << 12)));
        }
    }

    /// <summary>
    /// Gets or sets whether the line or border is automatic (bit 10 of the word at offset 2, spec §16.4): Excel 1.5's
    /// Patterns dialog shows it as Automatic. Every release sets it when it makes a format; some of Excel 1.5's Gallery
    /// formats clear it in the gridlines they show.
    /// </summary>
    public bool Automatic
    {
        get => (BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + 2)) & AutomaticMask) != 0;
        set
        {
            ushort word = BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + 2));
            BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + 2), (ushort)(value ? word | AutomaticMask : word & ~AutomaticMask));
        }
    }

    private const int AutomaticMask = 0x0400;
}

/// <summary>
/// A view of a 16-byte area format (spec §16.4): the chart area, plot area, legend and text boxes.
/// </summary>
public sealed class ChartAreaFormat
{
    private readonly byte[] _data;
    private readonly int _offset;

    internal ChartAreaFormat(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
        Border = new(data, offset);
    }

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + offset));

    private void SetWord(int offset, ushort value) => BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + offset), value);

    /// <summary>Gets the border: its pattern and weight.</summary>
    public ChartLineFormat Border { get; }

    /// <summary>Gets or sets the background pattern; <see cref="ChartPattern.None"/> means none.</summary>
    public ChartPattern BackgroundPattern { get => (ChartPattern)_data[_offset + 5]; set => _data[_offset + 5] = (byte)value; }

    /// <summary>
    /// Gets or sets whether the area has a drop shadow: the value 4 in bits 11–8 of the word at offset 6, which is
    /// what Excel 1.00 tests for when it draws and lays out an area (<c>31.07</c>, <c>38.02</c>).
    /// </summary>
    public bool HasShadow { get => ((GetWord(6) >> 8) & 0xF) == 4; set => SetWord(6, (ushort)((GetWord(6) & ~0x0F00) | (value ? 0x0400 : 0))); }

    /// <summary>Gets or sets whether a text box sizes itself automatically (bit 14 of the word at offset 6).</summary>
    public bool AutomaticSize { get => (GetWord(6) & 0x4000) != 0; set => SetWord(6, (ushort)(value ? GetWord(6) | 0x4000 : GetWord(6) & ~0x4000)); }

    /// <summary>
    /// Gets or sets whether the area is automatic (bit 12 of the word at offset 6): Excel 1.5's Patterns dialog shows
    /// Area as Automatic, and Excel gives it its automatic colours. A new format has it; Excel 1.5 clears it when it
    /// draws an area with no pattern or with its two colours the same (spec §16.4).
    /// </summary>
    public bool AutomaticArea { get => (GetWord(6) & 0x1000) != 0; set => SetWord(6, (ushort)(value ? GetWord(6) | 0x1000 : GetWord(6) & ~0x1000)); }

    /// <summary>
    /// Gets or sets Excel 1.5's foreground colour for the area, the colour of a pattern's set pixels (bits 3–0 of byte
    /// 4): <see cref="ExcelColor.Black"/> in a new format. Excel 1.00 to 1.04 keep it as the file has it (spec §16.4).
    /// </summary>
    public ExcelColor ForegroundColor
    {
        get => (ExcelColor)(_data[_offset + 4] & 0x0F);
        set => _data[_offset + 4] = (byte)((_data[_offset + 4] & 0xF0) | ((int)value & 0xF));
    }

    /// <summary>
    /// Gets or sets Excel 1.5's background colour for the area, the colour of a pattern's clear pixels (bits 7–4 of
    /// byte 4): <see cref="ExcelColor.White"/> in a new format.
    /// </summary>
    public ExcelColor BackgroundColor
    {
        get => (ExcelColor)(_data[_offset + 4] >> 4);
        set => _data[_offset + 4] = (byte)((_data[_offset + 4] & 0x0F) | (((int)value & 0xF) << 4));
    }

    // 37.00: the whole format, as Excel gives an overlay the main chart's area.
    internal void CopyFrom(ChartAreaFormat other) => other._data.AsSpan(other._offset, Size).CopyTo(_data.AsSpan(_offset, Size));

    private const int Size = 16;

    /// <summary>Gets or sets the box in twips, as Excel last laid it out when it drew the chart.</summary>
    public ChartBox Box
    {
        get => new(unchecked((short)GetWord(8)), unchecked((short)GetWord(10)), unchecked((short)GetWord(12)), unchecked((short)GetWord(14)));
        set
        {
            SetWord(8, unchecked((ushort)value.Top));
            SetWord(10, unchecked((ushort)value.Left));
            SetWord(12, unchecked((ushort)value.Height));
            SetWord(14, unchecked((ushort)value.Width));
        }
    }
}

/// <summary>Excel 1.5's background for chart text (spec §16.4).</summary>
public enum ChartTextBackground
{
    /// <summary>White out the text's box when Excel 1.5 draws on a black-and-white screen, or when the text's colour is
    /// the colour of the area behind it.</summary>
    Automatic = 0,

    /// <summary>Draw the text over what is behind it.</summary>
    Transparent = 1,

    /// <summary>White out the text's box.</summary>
    WhiteOut = 2,
}

/// <summary>
/// A box in a chart, in twips, as Excel lays it out when it draws the chart.
/// </summary>
public readonly record struct ChartBox(short Top, short Left, short Height, short Width);

/// <summary>A point in a chart's drawing, in twips: across from its left, and up from its foot.</summary>
public readonly record struct ChartPoint(short X, short Y);

/// <summary>
/// A view of a 4-byte font descriptor (spec §16.4): on disk, Microsoft Chart's font and size codes, and in byte 3
/// the style Excel draws with.
/// </summary>
public sealed class ChartFontDescriptor
{
    private readonly byte[] _data;
    private readonly int _offset;

    internal ChartFontDescriptor(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
    }

    /// <summary>
    /// Gets or sets the Microsoft Chart font byte: 1 for Geneva, 16 for New York and 32 for anything else, plus 0x80
    /// for bold and 0x40 for italic.
    /// </summary>
    public byte FontCode { get => _data[_offset + 1]; set => _data[_offset + 1] = value; }

    /// <summary>Gets or sets the Microsoft Chart size index, 0 to 2.</summary>
    public byte SizeIndex { get => _data[_offset + 2]; set => _data[_offset + 2] = value; }

    /// <summary>
    /// Gets or sets Excel 1.5's colour for the text (bits 7–2 of byte 0), which it draws in when
    /// <see cref="AutomaticColor"/> is clear. Excel 1.00 to 1.04 keep it as the file has it (spec §16.4).
    /// </summary>
    public ExcelColor Color
    {
        get => (ExcelColor)(_data[_offset] >> 2);
        set => _data[_offset] = (byte)((_data[_offset] & 0x03) | (((int)value & 0x3F) << 2));
    }

    /// <summary>Gets or sets Excel 1.5's background for the text (bits 1–0 of byte 0).</summary>
    public ChartTextBackground Background
    {
        get => (ChartTextBackground)(_data[_offset] & 0x03);
        set => _data[_offset] = (byte)((_data[_offset] & 0xFC) | ((int)value & 0x03));
    }

    /// <summary>
    /// Gets or sets the style byte: bit 4 bold, bit 5 italic and bit 6 Excel 1.5's automatic colour. Excel sets bits
    /// 7–6 when it makes a descriptor.
    /// </summary>
    public byte Style { get => _data[_offset + 3]; set => _data[_offset + 3] = value; }

    /// <summary>
    /// Gets or sets whether Excel 1.5 draws the text in its automatic colour, black, rather than <see cref="Color"/>
    /// (style bit 6).
    /// </summary>
    public bool AutomaticColor { get => (Style & 0x40) != 0; set => Style = (byte)(value ? Style | 0x40 : Style & ~0x40); }

    /// <summary>Gets or sets whether the text is bold (style bit 4).</summary>
    public bool IsBold { get => (Style & 0x10) != 0; set => Style = (byte)(value ? Style | 0x10 : Style & ~0x10); }

    /// <summary>Gets or sets whether the text is italic (style bit 5).</summary>
    public bool IsItalic { get => (Style & 0x20) != 0; set => Style = (byte)(value ? Style | 0x20 : Style & ~0x20); }

    /// <summary>
    /// Gets the font Excel opens the codes as: any font byte below 16 is Geneva, below 32 New York, otherwise the
    /// System font; size index 0, 1 and 2 are 9, 12 and 18 points (12, 18 and 24 for the System font).
    /// </summary>
    public ChartFont FromCodes()
    {
        var (family, size) = ChartFontCodes.FromCodes(FontCode, SizeIndex);
        return new(family, size, (FontCode & 0x80) != 0, (FontCode & 0x40) != 0);
    }

    /// <summary>
    /// Sets the codes and style for a font as Excel's writer does: 16 for New York, 1 for Geneva and 32 for anything
    /// else, with 0x80 for bold and 0x40 for italic; the size index (size − 9) / 3 for Geneva and New York and
    /// (size − 12) / 6 otherwise, from 0 to 2.
    /// </summary>
    public void SetCodes(ChartFont font)
    {
        bool named = font.Family is 2 or 3;
        int code = font.Family == 2 ? 16 : font.Family == 3 ? 1 : 32;
        FontCode = (byte)(code | (font.Bold ? 0x80 : 0) | (font.Italic ? 0x40 : 0));
        SizeIndex = (byte)Math.Min(2, Math.Max(0, named ? font.Size - 9 : font.Size - 12) / (named ? 3 : 6));
        IsBold = font.Bold;
        IsItalic = font.Italic;
    }

    // With bit 2 of the version, the font hidden in the record and the style; otherwise the codes.
    internal ChartFont Resolve(int version, int savedNumber, int savedSize)
        => (version & 4) != 0 ? new(savedNumber, savedSize, IsBold, IsItalic) : FromCodes();
}

/// <summary>
/// A view of a 12-byte data-point format record, or the default series format (spec §16.8).
/// </summary>
public sealed class ChartPointFormat
{
    private readonly byte[] _data;
    private readonly int _offset;

    /// <summary>The size of a point-format record.</summary>
    public const int RecordSize = 12;

    internal ChartPointFormat(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
        Line = new(data, offset);
    }

    /// <summary>Creates a point format from its 12-byte record.</summary>
    public ChartPointFormat(byte[] record)
        : this(record, 0)
    {
        ArgumentNullException.ThrowIfNull(record);
        if (record.Length != RecordSize)
        {
            throw new ArgumentException($"A point-format record is {RecordSize} bytes.", nameof(record));
        }
    }

    /// <summary>Gets a copy of the record's bytes.</summary>
    public byte[] ToArray() => _data.AsSpan(_offset, RecordSize).ToArray();

    internal ReadOnlySpan<byte> Bytes => _data.AsSpan(_offset, RecordSize);

    private ushort GetWord(int offset) => BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + offset));

    private void SetBit(int offset, int bit, bool value)
    {
        ushort word = GetWord(offset);
        BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + offset), (ushort)(value ? word | (1 << bit) : word & ~(1 << bit)));
    }

    /// <summary>Gets the line or border: its pattern and weight.</summary>
    public ChartLineFormat Line { get; }

    /// <summary>Gets or sets whether the line or border is automatic.</summary>
    public bool AutomaticLine { get => (GetWord(2) & 0x0400) != 0; set => SetBit(2, 10, value); }

    /// <summary>Gets or sets the area pattern.</summary>
    public ChartPattern AreaPattern { get => (ChartPattern)_data[_offset + 4]; set => _data[_offset + 4] = (byte)value; }

    /// <summary>
    /// Gets or sets Excel 1.5's foreground colour of the area, the colour of its pattern's set pixels (byte 5), which
    /// gives way to the automatic colours while the area is automatic (spec §16.8).
    /// </summary>
    public ExcelColor AreaForegroundColor { get => (ExcelColor)_data[_offset + 5]; set => _data[_offset + 5] = (byte)value; }

    /// <summary>
    /// Gets or sets Excel 1.5's background colour of the area, the colour of its pattern's clear pixels (byte 9, the low
    /// byte of the flags word).
    /// </summary>
    public ExcelColor AreaBackgroundColor { get => (ExcelColor)_data[_offset + 9]; set => _data[_offset + 9] = (byte)value; }

    /// <summary>
    /// Gets or sets which series the record applies to, or which point (category) in a chart with one series, such
    /// as a pie.
    /// </summary>
    public byte SeriesOrPoint { get => _data[_offset + 6]; set => _data[_offset + 6] = value; }

    /// <summary>Gets or sets the marker; 0 means none.</summary>
    public ChartMarker Marker { get => (ChartMarker)_data[_offset + 7]; set => _data[_offset + 7] = (byte)value; }

    /// <summary>Gets or sets whether the marker is automatic.</summary>
    public bool AutomaticMarker { get => (GetWord(8) & 0x8000) != 0; set => SetBit(8, 15, value); }

    /// <summary>Gets or sets whether the area is automatic.</summary>
    public bool AutomaticArea { get => (GetWord(8) & 0x1000) != 0; set => SetBit(8, 12, value); }

    /// <summary>Gets or sets whether the series has a data label, made from built-in text object −2.</summary>
    public bool SeriesLabel { get => (GetWord(8) & 0x0800) != 0; set => SetBit(8, 11, value); }

    /// <summary>Gets or sets whether each data point has a data label, made from built-in text object −1.</summary>
    public bool PointLabels { get => (GetWord(8) & 0x0400) != 0; set => SetBit(8, 10, value); }

    /// <summary>Gets or sets whether the labels show percentages (with <see cref="PointLabels"/>, on a pie).</summary>
    public bool PercentLabels { get => (GetWord(8) & 0x0200) != 0; set => SetBit(8, 9, value); }

    /// <summary>Gets or sets how far a pie slice is pulled out, as a percentage of the radius (the word at 10).</summary>
    public ushort Explosion
    {
        get => GetWord(10);
        set => BinaryPrimitives.WriteUInt16BigEndian(_data.AsSpan(_offset + 10), value);
    }
}

/// <summary>
/// A view of a scale record (spec §16.5).
/// </summary>
public sealed class ChartScale
{
    private readonly byte[] _data;
    private readonly int _offset;

    internal ChartScale(byte[] data, int offset)
    {
        _data = data;
        _offset = offset;
    }

    private double Get(int index) => MicrosoftDecimal.FromBytes(_data.AsSpan(_offset + 8 * index)).ToDouble();

    private void Set(int index, double value) => MicrosoftDecimal.FromDouble(value).WriteTo(_data.AsSpan(_offset + 8 * index));

    private bool GetFlag(int bit) => (BinaryPrimitives.ReadUInt16BigEndian(_data.AsSpan(_offset + 40)) & (1 << bit)) != 0;

    private void SetFlag(int bit, bool value)
    {
        var span = _data.AsSpan(_offset + 40);
        ushort word = BinaryPrimitives.ReadUInt16BigEndian(span);
        BinaryPrimitives.WriteUInt16BigEndian(span, (ushort)(value ? word | (1 << bit) : word & ~(1 << bit)));
    }

    /// <summary>Gets or sets the minimum.</summary>
    public double Minimum { get => Get(0); set => Set(0, value); }

    /// <summary>Gets or sets the maximum.</summary>
    public double Maximum { get => Get(1); set => Set(1, value); }

    /// <summary>Gets or sets the major unit.</summary>
    public double MajorUnit { get => Get(2); set => Set(2, value); }

    /// <summary>Gets or sets the minor unit.</summary>
    public double MinorUnit { get => Get(3); set => Set(3, value); }

    /// <summary>Gets or sets where the other axis crosses.</summary>
    public double CrossesAt { get => Get(4); set => Set(4, value); }

    /// <summary>Gets or sets automatic minimum.</summary>
    public bool AutomaticMinimum { get => GetFlag(15); set => SetFlag(15, value); }

    /// <summary>Gets or sets automatic maximum.</summary>
    public bool AutomaticMaximum { get => GetFlag(14); set => SetFlag(14, value); }

    /// <summary>Gets or sets automatic major unit.</summary>
    public bool AutomaticMajorUnit { get => GetFlag(13); set => SetFlag(13, value); }

    /// <summary>Gets or sets automatic minor unit.</summary>
    public bool AutomaticMinorUnit { get => GetFlag(12); set => SetFlag(12, value); }

    /// <summary>Gets or sets automatic crossing point.</summary>
    public bool AutomaticCrossesAt { get => GetFlag(11); set => SetFlag(11, value); }

    /// <summary>Gets or sets a logarithmic scale.</summary>
    public bool IsLogarithmic { get => GetFlag(10); set => SetFlag(10, value); }

    /// <summary>Gets or sets values in reverse order.</summary>
    public bool ValuesInReverseOrder { get => GetFlag(9); set => SetFlag(9, value); }

    /// <summary>
    /// Sets the fields marked automatic as Excel 1.00 does when it draws the chart, from the data's range: the
    /// minimum, maximum, units and crossing point it then saves (docs/Display.md, "Automatic axis scales"). Fixed
    /// fields are left as they are and bound the automatic ones. A logarithmic scale holds exponents.
    /// </summary>
    /// <param name="dataMinimum">The smallest value the axis shows (<see cref="ChartDocument.GetDataRange"/>).</param>
    /// <param name="dataMaximum">The largest value the axis shows.</param>
    /// <param name="labelSpaces">How many tick labels fit along the axis (<see cref="ChartDocument.GetLabelSpaces"/>).
    /// A linear scale takes 1 to 10 intervals from it.</param>
    /// <param name="scatter">Whether the chart is a scatter chart, whose scale never moves to zero and whose single
    /// value widens both ways.</param>
    public void SetAutomaticValues(double dataMinimum, double dataMaximum, int labelSpaces, bool scatter = false)
        => ChartAutomaticScale.Apply(this, dataMinimum, dataMaximum, labelSpaces, scatter);
}
