using System.Runtime.InteropServices;
using MacExcelReader.Internal;

namespace MacExcelReader.Charts;

/// <summary>
/// An Excel 1.x chart document, saved in Microsoft Chart format (Finder type MCBN, spec §16).
/// </summary>
public sealed partial class ChartDocument
{
    /// <summary>The magic number of chart files.</summary>
    public const ushort Magic = 0x018C;

    /// <summary>The Finder type of a chart.</summary>
    public const string FinderType = "MCBN";

    /// <summary>The format version Excel writes.</summary>
    public const ushort CurrentVersion = 12;

    /// <summary>The code signature Excel writes in chart files.</summary>
    public const ushort ChartSignature = 0x13E8;

    private const int HeaderSize = 128;

    /// <summary>
    /// Gets or sets the format version: 12 from Excel, 1 from Excel 1.5 for a chart with more than 102 categories
    /// (same layout; earlier releases refuse it), and 2 or 3 for older Microsoft Chart files (spec §16.2).
    /// </summary>
    public ushort Version { get; set; } = CurrentVersion;

    /// <summary>Gets or sets the code signature.</summary>
    public ushort Signature { get; set; } = ChartSignature;

    /// <summary>Gets or sets the embedded p-code segment (empty for documents created here).</summary>
    public ReadOnlyMemory<byte> CodeSegment { get; set; }

    // The 8-byte chart-set header: two pointers left over from memory, the number of charts (written from Charts), a
    // byte left over from memory and 0x11. Open skips it; it is kept so that a document writes back byte for byte
    // (spec §16.6).
    private byte[] _chartSetHeader = [0, 0, 0, 0, 0, 1, 0, 0x11];

    /// <summary>Gets the 8-byte chart-set header as read, for diagnostics: words left over from memory, the number of
    /// charts, and the byte <c>0x11</c> (spec §16.6).</summary>
    public ReadOnlySpan<byte> RawChartSetHeader => _chartSetHeader;

    /// <summary>
    /// Gets the charts in file order: when there is an overlay chart it comes first, then the main chart.
    /// </summary>
    public List<Chart> Charts { get; } = [];

    /// <summary>Gets the main chart (the last in file order).</summary>
    /// <exception cref="InvalidOperationException"><see cref="Charts"/> is empty.</exception>
    public Chart MainChart => Charts.Count > 0 ? Charts[^1] : throw new InvalidOperationException("The document has no charts.");

    /// <summary>Gets the overlay chart, or null.</summary>
    public Chart? OverlayChart => Charts.Count > 1 ? Charts[0] : null;

    /// <summary>Gets or sets the top of the chart window's contents, in global (screen) coordinates (spec §16.6).</summary>
    public short WindowTop { get; set; }

    /// <summary>Gets or sets the left of the chart window's contents, in global coordinates.</summary>
    public short WindowLeft { get; set; }

    /// <summary>Gets or sets the height of the chart window's contents, in pixels.</summary>
    public short WindowHeight { get; set; }

    /// <summary>Gets or sets the width of the chart window's contents, in pixels.</summary>
    public short WindowWidth { get; set; }

    /// <summary>
    /// Gets or sets the chart's drawing width in twips (1/1440 inch): the window's content width less 16 pixels of
    /// scroll bar, at 72 pixels to the inch (spec §16.6). Excel scales the chart's fonts from it.
    /// </summary>
    public short ChartWidth { get; set; }

    /// <summary>Gets or sets the chart's drawing height in twips, likewise.</summary>
    public short ChartHeight { get; set; }

    /// <summary>Gets or sets the chart's page setup, or null if it has none (spec §16.6).</summary>
    public ChartPageSetup? PageSetup { get; set; }

    /// <summary>Gets the series, in file order.</summary>
    public List<ChartSeries> Series { get; } = [];

    /// <summary>
    /// Creates a chart document with one chart of the given type.
    /// </summary>
    public static ChartDocument Create(ChartType type)
    {
        // The window Excel 1.5 saved for PROFIT CHART: at (58, 4), 276 by 500 pixels, so a chart drawing of
        // 484 by 260 pixels, in twips.
        var document = new ChartDocument { WindowTop = 58, WindowLeft = 4, WindowHeight = 276, WindowWidth = 500, ChartWidth = 9680, ChartHeight = 5200 };
        document.Charts.Add(Chart.Create(type));
        return document;
    }

    /// <summary>
    /// Creates the chart Excel 1.00's New makes of a range of a sheet (docs/Calculation.md, "New charts"): a column
    /// chart whose series run along the rows or the columns, with names and categories taken from the first column or
    /// row when they hold labels, each series keeping a copy of its values and its references to the sheet.
    /// </summary>
    /// <param name="sheet">The sheet the range is on.</param>
    /// <param name="range">The cells to chart.</param>
    /// <param name="sheetTitle">The sheet's window title, which the series name as their document (<c>Test:Sales</c>).</param>
    /// <param name="version">The release whose new chart to make: its fonts and bytes differ (spec §16.5).</param>
    /// <param name="language">The language of the category labels' built-in formats; null for the release's own.</param>
    public static ChartDocument CreateFromRange(ExcelDocument sheet, ExcelRange range, string sheetTitle, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentException.ThrowIfNullOrEmpty(sheetTitle);
        return NewChart.Create(sheet, range, sheetTitle, version, language ?? ExcelLanguage.For(version));
    }

    /// <summary>Reads a chart document from a file.</summary>
    public static ChartDocument Load(string path) => Read(File.ReadAllBytes(path));

    /// <summary>
    /// Loads a chart file asynchronously.
    /// </summary>
    public static async Task<ChartDocument> LoadAsync(string path, CancellationToken cancellationToken = default)
        => Read(await File.ReadAllBytesAsync(path, cancellationToken).ConfigureAwait(false));

    /// <summary>
    /// Reads a chart document from its bytes.
    /// </summary>
    public static ChartDocument Read(byte[] data)
    {
        ArgumentNullException.ThrowIfNull(data);
        var reader = new BigEndianReader(data);
        if (data.Length < HeaderSize || reader.ReadUInt16() != Magic)
        {
            throw new ExcelFormatException("Not an Excel chart (bad magic number).");
        }

        var document = new ChartDocument { Version = reader.ReadUInt16(), Signature = reader.ReadUInt16() };
        reader.Skip(6);
        int segmentCount = reader.ReadUInt16();
        int segmentLength = reader.ReadUInt16();
        int segmentOffset = reader.ReadUInt16();
        int chartCount = reader.ReadUInt16();
        int dataOffset = reader.ReadUInt16();
        reader.ReadUInt16();
        int seriesCount = reader.ReadUInt16();
        int seriesOffset = reader.ReadUInt16();
        if (segmentCount > 0)
        {
            document.CodeSegment = new BigEndianReader(data, segmentOffset).ReadBytes(segmentLength);
        }

        // A chart file holds the main chart and, if there is one, the overlay (spec §16.1).
        if (chartCount is 0 or > 2)
        {
            throw new ExcelFormatException($"A chart file has one or two charts, not {chartCount}.");
        }

        reader.Position = dataOffset;
        document._chartSetHeader = reader.ReadBytes(8);
        for (int i = 0; i < chartCount; i++)
        {
            document.Charts.Add(ReadChart(reader));
        }

        document.WindowTop = reader.ReadInt16();
        document.WindowLeft = reader.ReadInt16();
        document.WindowHeight = reader.ReadInt16();
        document.WindowWidth = reader.ReadInt16();
        document.ChartWidth = reader.ReadInt16();
        document.ChartHeight = reader.ReadInt16();
        bool hasPageSetup = reader.ReadUInt16() != 0;
        var pageSetup = reader.ReadBytes(ChartPageSetup.BodySize);
        document.PageSetup = hasPageSetup ? new ChartPageSetup(pageSetup) : null;

        if (seriesCount > 0)
        {
            int position = seriesOffset;
            for (int i = 0; i < seriesCount; i++)
            {
                document.Series.Add(ReadSeries(data, ref position));
            }
        }

        return document;
    }

    private static Chart ReadChart(BigEndianReader reader)
    {
        var chart = new Chart(reader.ReadBytes(Chart.RecordSize));
        if (chart.Type == ChartType.Scatter || chart.HasXScaleMarker)
        {
            chart.XAxisScale = reader.ReadBytes(Chart.ScaleSize);
        }

        int textCount = chart.StoredTextCount;
        for (int i = 0; i < textCount; i++)
        {
            chart.Texts.Add(new ChartText(reader.ReadBytes(ChartText.RecordSize)));
        }

        foreach (var text in chart.Texts)
        {
            text.Text = text.IsAutomaticText ? null : reader.ReadPascalString();
        }

        for (int i = 0; i < chart.StoredSeriesWordCount; i++)
        {
            chart.SeriesWords.Add(reader.ReadUInt16());
        }

        for (int i = 0; i < chart.StoredPointFormatCount; i++)
        {
            chart.PointFormats.Add(new ChartPointFormat(reader.ReadBytes(ChartPointFormat.RecordSize)));
        }

        return chart;
    }

    private static ChartSeries ReadSeries(byte[] data, ref int position)
    {
        var reader = new BigEndianReader(data, position);
        int start = position;
        int totalLength = reader.ReadUInt16();

        // The offset of the second array from the start of the record (the first array may hold strings).
        int secondArrayOffset = reader.ReadUInt16();
        var series = new ChartSeries(reader.ReadBytes(ChartSeries.HeaderSize));
        int count = series.StoredPointCount;
        for (int i = 0; i < count; i++)
        {
            if (series.SeriesType == ChartSeriesType.Text)
            {
                series.CategoryTexts.Add(reader.ReadPascalString());
            }
            else
            {
                series.CategoryValues.Add(MicrosoftDecimal.FromBytes(reader.ReadBytes(8)));
            }
        }

        reader.Position = start + secondArrayOffset;
        for (int i = 0; i < count; i++)
        {
            series.Values.Add(MicrosoftDecimal.FromBytes(reader.ReadBytes(8)));
        }

        series.Name = reader.ReadPascalString();
        series.FirstLabel = reader.ReadPascalString();
        series.SecondLabel = reader.ReadPascalString();
        series.SourceMarker = reader.ReadPascalString();
        series.SourceDocument = reader.ReadPascalString();
        series.ValuesReference = reader.ReadPascalString();
        series.CategoriesReference = reader.ReadPascalString();
        for (int i = 0; i < series.TrailingStrings.Length; i++)
        {
            series.TrailingStrings[i] = reader.ReadPascalString();
        }

        // Records that overlap would let a small damaged file hold any number of points.
        if (totalLength != 0 && start + totalLength < reader.Position)
        {
            throw new ExcelFormatException("A chart's series record is longer than its length says.");
        }

        position = totalLength != 0 ? start + totalLength : reader.Position;
        return series;
    }

    /// <summary>Writes the chart to a file (Finder type MCBN).</summary>
    public void Save(string path) => File.WriteAllBytes(path, ToArray());

    /// <summary>
    /// Writes the chart to a file asynchronously.
    /// </summary>
    public Task SaveAsync(string path, CancellationToken cancellationToken = default)
        => File.WriteAllBytesAsync(path, ToArray(), cancellationToken);


    /// <summary>Reads a chart document from its bytes. The bytes are copied.</summary>
    public static ChartDocument Read(ReadOnlySpan<byte> data) => Read(data.ToArray());

    /// <summary>Reads a chart document from a stream, from its current position to its end.</summary>
    public static ChartDocument Read(Stream stream) => Read(StreamBytes.ReadToEnd(stream));

    /// <summary>Reads a chart document from a stream asynchronously, from its current position to its end.</summary>
    public static async Task<ChartDocument> ReadAsync(Stream stream, CancellationToken cancellationToken = default)
        => Read(await StreamBytes.ReadToEndAsync(stream, cancellationToken).ConfigureAwait(false));

    /// <summary>Writes a chart document to a stream.</summary>
    public void Write(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        stream.Write(ToArray());
    }

    /// <summary>Writes a chart document to a stream asynchronously.</summary>
    public async Task WriteAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        await stream.WriteAsync(ToArray(), cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Serialises the chart document.
    /// </summary>
    public byte[] ToArray()
    {
        if (Charts.Count is 0 or > 2)
        {
            throw new InvalidOperationException("A chart document has one or two charts.");
        }

        foreach (var chart in Charts)
        {
            RequireLength(chart.XAxisScale, Chart.ScaleSize, "Chart X-axis scale", allowNull: true);
        }

        var writer = new BigEndianWriter();
        writer.WriteUInt16(Magic);
        writer.WriteUInt16(Version);
        writer.WriteUInt16(Signature);
        writer.WriteZeros(6);
        writer.WriteUInt16(1);
        writer.WriteUInt16((ushort)CodeSegment.Length);
        writer.WriteUInt16(HeaderSize);
        writer.WriteUInt16((ushort)Charts.Count);
        int dataOffset = HeaderSize + CodeSegment.Length;
        writer.WriteUInt16(checked((ushort)dataOffset));
        writer.WriteUInt16((ushort)(Series.Count == 0 ? 0 : Series.Max(s => s.PointCount)));
        writer.WriteUInt16((ushort)Series.Count);
        int seriesOffsetPosition = writer.Position;
        writer.WriteUInt16(0);
        writer.WriteZeros(HeaderSize - writer.Position);
        writer.WriteBytes(CodeSegment.Span);

        writer.WriteBytes(_chartSetHeader.AsSpan(0, 4));
        writer.WriteUInt16((ushort)Charts.Count);
        writer.WriteBytes(_chartSetHeader.AsSpan(6, 2));
        for (int i = 0; i < Charts.Count; i++)
        {
            // The words Save builds for the file (spec §16.5): (1, 0) for the overlay, (0, 2) for a main chart with one.
            Charts[i].SetOverlayRole(isOverlay: Charts.Count == 2 && i == 0, hasOverlay: Charts.Count == 2 && i == 1);
            WriteChart(writer, Charts[i]);
        }

        writer.WriteUInt16((ushort)WindowTop);
        writer.WriteUInt16((ushort)WindowLeft);
        writer.WriteUInt16((ushort)WindowHeight);
        writer.WriteUInt16((ushort)WindowWidth);
        writer.WriteUInt16((ushort)ChartWidth);
        writer.WriteUInt16((ushort)ChartHeight);
        writer.WriteUInt16((ushort)(PageSetup is null ? 0 : 1));
        if (PageSetup is null)
        {
            writer.WriteZeros(ChartPageSetup.BodySize);
        }
        else
        {
            writer.WriteBytes(PageSetup.Bytes);
        }

        if (Series.Count > 0)
        {
            writer.PatchUInt16(seriesOffsetPosition, checked((ushort)writer.Position));
            for (int i = 0; i < Series.Count; i++)
            {
                bool lastInList = i == Series.Count - 1 || Series[i + 1].InFirstList != Series[i].InFirstList;
                WriteSeries(writer, Series[i], lastInList);
            }
        }

        writer.WriteUInt16(0);
        return writer.ToArray();
    }

    private static void RequireLength(byte[]? data, int? length, string name, bool allowNull = false)
    {
        if (data is null)
        {
            if (allowNull)
            {
                return;
            }

            throw new InvalidOperationException($"{name} cannot be null.");
        }

        if (length is { } expected && data.Length != expected)
        {
            throw new InvalidOperationException($"{name} must be {expected} bytes, not {data.Length}.");
        }
    }

    private static void WriteChart(BigEndianWriter writer, Chart chart)
    {
        chart.StoredTextCount = (ushort)chart.Texts.Count;
        chart.StoredSeriesWordCount = (ushort)chart.SeriesWords.Count;
        chart.StoredPointFormatCount = (ushort)chart.PointFormats.Count;
        if (chart.PointFormats.Count == 0)
        {
            chart.PointFormatListHead = 0;
        }

        chart.HasXScaleMarker = chart.XAxisScale is not null;
        writer.WriteBytes(chart.Record);
        if (chart.XAxisScale is not null)
        {
            writer.WriteBytes(chart.XAxisScale);
        }

        foreach (var text in chart.Texts)
        {
            writer.WriteBytes(text.Record);
        }

        foreach (var text in chart.Texts)
        {
            if (!text.IsAutomaticText)
            {
                writer.WritePascalString(text.Text ?? string.Empty);
            }
        }

        foreach (var word in chart.SeriesWords)
        {
            writer.WriteUInt16(word);
        }

        foreach (var format in chart.PointFormats)
        {
            writer.WriteBytes(format.Bytes);
        }
    }

    private static void WriteSeries(BigEndianWriter writer, ChartSeries series, bool lastInList)
    {
        int count = series.PointCount;
        if (count > ushort.MaxValue)
        {
            throw new InvalidOperationException($"Series '{series.Name}' has {count} points; a chart file holds at most {ushort.MaxValue}.");
        }

        using var body = new BigEndianWriter(pooled: true);
        body.WriteBytes(series.HeaderWithPointCount((ushort)count));
        for (int i = 0; i < count; i++)
        {
            if (series.SeriesType == ChartSeriesType.Text)
            {
                body.WritePascalString(i < series.CategoryTexts.Count ? series.CategoryTexts[i] : string.Empty);
            }
            else
            {
                body.WriteBytes((i < series.CategoryValues.Count ? series.CategoryValues[i] : MicrosoftDecimal.FromDouble(i + 1)).ToBytes());
            }
        }

        int secondArrayOffset = 4 + body.Position;
        for (int i = 0; i < count; i++)
        {
            body.WriteBytes((i < series.Values.Count ? series.Values[i] : MicrosoftDecimal.Zero).ToBytes());
        }

        body.WritePascalString(series.Name);
        body.WritePascalString(series.FirstLabel);
        body.WritePascalString(series.SecondLabel);
        body.WritePascalString(series.SourceMarker);
        body.WritePascalString(series.SourceDocument);
        body.WritePascalString(series.ValuesReference);
        body.WritePascalString(series.CategoriesReference);
        foreach (var text in series.TrailingStrings)
        {
            body.WritePascalString(text);
        }

        var bytes = body.WrittenSpan;
        // The record's length and its second array's offset are words. The last record has no length to store.
        int length = lastInList ? 0 : 4 + bytes.Length;
        if (length > ushort.MaxValue || secondArrayOffset > ushort.MaxValue)
        {
            throw new InvalidOperationException($"Series '{series.Name}' is too large for a chart file, whose series records hold at most 64 KB: it has {count} points.");
        }

        writer.WriteUInt16((ushort)length);
        writer.WriteUInt16((ushort)secondArrayOffset);
        writer.WriteBytes(bytes);
    }

    /// <summary>
    /// Gets the series a chart plots: all of them for a lone chart; with an overlay, the main chart has those before
    /// the overlay's first series (<see cref="Chart.FirstOverlaySeries"/>, counted from 1) and the overlay the rest. A
    /// pie plots only the first of its series (<c>37.13</c>), and counts as a chart of one series.
    /// </summary>
    public IReadOnlyList<ChartSeries> GetSeries(Chart chart) => SeriesOf(chart).ToArray();

    internal ReadOnlySpan<ChartSeries> SeriesOf(Chart chart)
    {
        var all = CollectionsMarshal.AsSpan(Series);
        if (OverlayChart is { } overlay)
        {
            int first = Math.Clamp(overlay.FirstOverlaySeries - 1, 0, all.Length);
            all = chart == overlay ? all[first..] : all[..first];
        }

        return chart.Type == ChartType.Pie && all.Length > 1 ? all[..1] : all;
    }

    /// <summary>
    /// Gets a chart text's font as Excel 1.00 opens it: the Macintosh font number and size Excel hides in the axis
    /// record (<see cref="ChartAxis.SavedFontNumber"/>, <see cref="ChartAxis.SavedFontSize"/>), or for a Microsoft Chart
    /// file, whose version lacks bit 2, the font converted back from its codes (spec §16.4).
    /// </summary>
    public ChartFont GetLabelFont(ChartAxis axis) => axis.GetFont(OpenedVersion);

    /// <summary>
    /// Gets the version Excel reads the chart as: Excel 1.00 to 1.06 take 2 and 3 as 12, and Excel 1.5, the only
    /// release that opens version 1, takes 1 as 12 (spec §16.2). Bit 2 says the real fonts are hidden in the records,
    /// and bit 3 that the file is from Excel rather than Microsoft Chart.
    /// </summary>
    public int OpenedVersion => Version is 1 or 2 or 3 ? CurrentVersion : Version;

    // The title Excel draws on a chart whose title has no text of its own: the main chart's one series' name, when
    // the overlay holds no series (docs/Display.md, "Layout"); null when there is none.
    internal string? AutomaticTitle
    {
        get
        {
            var series = SeriesOf(MainChart);
            return series.Length == 1 && series[0].Name.Length > 0 && (OverlayChart is not { } overlay || SeriesOf(overlay).IsEmpty)
                ? series[0].Name : null;
        }
    }

    // The automatic title's font: Geneva 10, as Excel 1.03 and later set a new font descriptor (docs/Display.md).
    internal static ChartFont AutomaticTitleFont => new(3, 10, Bold: false, Italic: false);

    /// <summary>
    /// Gets or sets the worksheet the series come from, if it is known. A series' number format of 19 or more is one of
    /// that sheet's user formats, which a chart file does not hold: Excel formats the value labels with it while the
    /// sheet is open (Excel 1.5's `PROFIT CHART` from `BREAKEVEN`, format 21 `0.0%`). Without it such a format shows as
    /// General.
    /// </summary>
    public ExcelDocument? NumberFormatSource { get; set; }

    /// <summary>
    /// Gets the range of the data an axis of a chart shows, as Excel 1.00 takes it for an automatic scale
    /// (<c>37.16</c>, <c>37.2f</c>): the smallest and largest values; for a stacked chart 0 and the largest total of
    /// a category's values, each counted positive; 0 and 100 for a 100% chart. A scatter chart's category axis takes
    /// the series' category numbers (or 1, 2, … for a series without them). A logarithmic axis leaves out values that
    /// are not positive, and has 1 where a linear one has 0. With no values both ends are 0 (1 on a logarithmic
    /// axis). When the overlay shares the axis, both charts get the range of their data together.
    /// </summary>
    public (double Minimum, double Maximum) GetDataRange(Chart chart, ChartAxisKind axis = ChartAxisKind.Value)
    {
        if (OverlayChart is { } overlay && Shares(overlay, axis))
        {
            if (SeriesOf(MainChart).IsEmpty)
            {
                return GetOwnDataRange(overlay, axis);
            }

            var (min, max) = GetOwnDataRange(MainChart, axis);
            if (SeriesOf(overlay).IsEmpty)
            {
                return (min, max);
            }

            var (overlayMin, overlayMax) = GetOwnDataRange(overlay, axis);
            return (min - overlayMin < 0 ? min : overlayMin, max - overlayMax > 0 ? max : overlayMax);
        }

        return GetOwnDataRange(chart, axis);
    }

    /// <summary>
    /// Gets how many tick labels Excel 1.00 reckons fit along an axis of a chart it has drawn (<c>37.0a</c>), from the
    /// layout it saved: the plot area it counts against is the saved one plus the room the axis labels and ticks took
    /// (<c>37.0e</c>), with category labels wrapped to their slots, all measured in the axes' fonts. Along a vertical
    /// axis it is that height, less two of the other axis's label heights, over a label height; along a horizontal one
    /// that width over three widths of 0. A linear scale takes 1 to 10 intervals from it.
    /// </summary>
    /// <param name="chart">The main chart or the overlay.</param>
    /// <param name="fonts">The System's fonts, in which Excel measures the labels.</param>
    /// <param name="axis">The value axis, or a scatter chart's category (X) axis.</param>
    /// <param name="version">The release that drew it, which decides an automatic title's font.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public int GetLabelSpaces(Chart chart, Rendering.MacFontSet fonts, ChartAxisKind axis = ChartAxisKind.Value, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
        => new ChartLayoutEngine(this, chart, fonts, version, language: language).GetLabelSpacesFromSaved(axis == ChartAxisKind.Category);

    /// <summary>
    /// Lays a chart out as Excel 1.00 does when it draws it, from its chart area (or, for a chart Excel has not
    /// drawn, the default 15/16 of the drawing's width by 23/25 of its height): the border, the title, the tick
    /// length, the legend, the axis titles, how many tick labels fit, and the plot area left when the labels have
    /// taken their room. The labels are measured from the scales as they are;
    /// <see cref="UpdateAutomaticScales(Rendering.MacFontSet, ExcelVersion, ExcelLanguage?)"/> works them out. With an overlay, both charts are laid out and plot where
    /// their plot areas overlap (<c>37.00</c>, <c>37.31</c>).
    /// </summary>
    /// <param name="chart">The main or overlay chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="version">The release laying it out: an automatic title is Geneva 10 from 1.03 on, Geneva 9 in 1.00.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public ChartLayout LayOut(Chart chart, Rendering.MacFontSet fonts, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
        => LayOut(chart, fonts, version, ChartDevice.Screen, language);

    /// <summary>
    /// Lays a chart out as Excel 1.00 draws it for the printer (docs/Display.md, "Printing a chart"): as
    /// <see cref="LayOut(Chart, Rendering.MacFontSet, ExcelVersion, ExcelLanguage?)"/> does on screen, but with its text measured in the
    /// printer's dots, in the sizes <see cref="ChartPrinting.FontSize"/> gives, and mapped onto the drawing's twips as
    /// the dots of <see cref="ChartPrinting.Rectangle"/> cover them.
    /// </summary>
    /// <param name="chart">The main or overlay chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">How the chart prints, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release laying it out.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public ChartLayout LayOut(Chart chart, Rendering.MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(printing);
        return LayOut(chart, fonts, version, printing.Device, language);
    }

    /// <summary>
    /// Lays a chart out as Excel 1.00 leaves it once COPY.CHART has copied it as shown when printed, the layout the chart
    /// is then saved with (docs/Display.md, "Printing a chart"): Excel draws it again with the printer's dots still mapped
    /// onto the twips but the fonts back at their own sizes, so its text is measured in screen pixels counted as the
    /// printer's dots.
    /// </summary>
    /// <param name="chart">The main or overlay chart.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">How the chart prints, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release laying it out.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public ChartLayout LayOutAfterCopyAsPrinted(Chart chart, Rendering.MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(printing);
        return LayOut(chart, fonts, version, printing.DeviceAfterCopy, language);
    }

    // 37.00: with an overlay, Excel lays the overlay out in the main chart's area, then the main chart, and 37.31 gives
    // both the plot area where their own overlap (37.32, 37.33).
    private ChartLayout LayOut(Chart chart, Rendering.MacFontSet fonts, ExcelVersion version, ChartDevice device, ExcelLanguage? language)
    {
        var layout = new ChartLayoutEngine(this, chart, fonts, version, device, language).LayOut();
        if (OverlayChart is not { } overlay)
        {
            return layout;
        }

        var other = new ChartLayoutEngine(this, chart == overlay ? MainChart : overlay, fonts, version, device, language).LayOut();
        return layout with { PlotArea = Overlap(layout.PlotArea, other.PlotArea) };
    }

    // 37.32, 37.33: the edges nearer the middle of two plot areas, each way.
    private static ChartBox Overlap(ChartBox a, ChartBox b)
    {
        int top = Math.Max(a.Top, b.Top), left = Math.Max(a.Left, b.Left);
        int height = Math.Min(a.Top + a.Height, b.Top + b.Height) - top, width = Math.Min(a.Left + a.Width, b.Left + b.Width) - left;
        return new ChartBox((short)top, (short)left, (short)height, (short)width);
    }

    /// <summary>
    /// Lays the main chart out as Excel 1.00 does when it draws it in its window, and writes back what Excel saves from
    /// that drawing (docs/Display.md, "Laying out a chart"): the chart and plot areas, the margins, the gap above the
    /// plot area, the tick lengths, the axes' lines, the automatic scales, the legend's box, the titles' boxes and a pie's
    /// labels' room. A chart without series is left as it is.
    /// </summary>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="version">The release drawing it.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public void UpdateLayout(Rendering.MacFontSet fonts, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        UpdateLayout(fonts, ChartDevice.Screen, version, language);
    }

    /// <summary>
    /// Lays the main chart out as Excel 1.00 does when it prints it (docs/Display.md, "Printing a chart"), and writes
    /// back what that drawing leaves, as <see cref="UpdateLayout(Rendering.MacFontSet, ExcelVersion, ExcelLanguage?)"/> does on screen.
    /// </summary>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">How the chart prints, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release drawing it.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public void UpdateLayout(Rendering.MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        ArgumentNullException.ThrowIfNull(printing);
        UpdateLayout(fonts, printing.Device, version, language);
    }

    /// <summary>
    /// Leaves the main chart as Excel 1.00's COPY.CHART(2), as shown when printed, leaves it, and so saves it
    /// (docs/Display.md, "Printing a chart"): the chart is drawn for the printer, which places its title, then laid out
    /// again with the printer's dots still mapped onto the twips but the fonts at their own sizes (<c>5a.0c</c>), which
    /// writes back the rest, the scales among them, and resizes the title without moving it.
    /// </summary>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="printing">How the chart prints, from <see cref="ChartPrinting.Create"/>.</param>
    /// <param name="version">The release drawing it.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public void UpdateLayoutAfterCopyAsPrinted(Rendering.MacFontSet fonts, ChartPrinting printing, ExcelVersion version = ExcelVersion.Excel100,
        ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        ArgumentNullException.ThrowIfNull(printing);
        UpdateLayout(fonts, printing.Device, version, language);
        var title = MainChart.Texts.FirstOrDefault(t => t.Kind == ChartTextKind.ChartTitle);
        var placed = title?.Area.Box;
        UpdateLayout(fonts, printing.DeviceAfterCopy, version, language);
        if (title is not null && placed is { } box)
        {
            title.Area.Box = title.Area.Box with { Top = box.Top, Left = box.Left };
        }
    }

    // 37.03, 37.08: the counts of labels against the provisional plot area decide the scales, from which the labels
    // are measured and the plot area laid out.
    internal void UpdateLayout(Rendering.MacFontSet fonts, ChartDevice device, ExcelVersion version, ExcelLanguage? language = null)
    {
        UpdateSharedScales();
        var main = MainChart;
        if (SeriesOf(main).IsEmpty)
        {
            return;
        }

        // 37.00: an overlay takes the main chart's area and margins and is laid out first, then the main chart.
        var overlay = OverlayChart;
        if (overlay is not null)
        {
            overlay.ChartArea.CopyFrom(main.ChartArea);
            overlay.DrawingMargins = main.DrawingMargins;
        }

        ReadOnlySpan<Chart> charts = overlay is null ? [main] : [overlay, main];
        Span<ChartLayout> layouts = new ChartLayout[charts.Length];
        var engines = new ChartLayoutEngine[charts.Length];
        for (int i = 0; i < charts.Length; i++)
        {
            var chart = charts[i];
            if (HasScales(chart))
            {
                var counts = new ChartLayoutEngine(this, chart, fonts, version, device, language).LayOut();
                UpdateScale(chart, ChartAxisKind.Value, counts.ValueLabelSpaces);
                if (chart.XScale is not null)
                {
                    UpdateScale(chart, ChartAxisKind.Category, counts.CategoryLabelSpaces);
                }
            }

            engines[i] = new ChartLayoutEngine(this, chart, fonts, version, device, language);
            layouts[i] = engines[i].LayOut();
        }

        // 37.31: both charts plot in the plot area where their own overlap.
        if (overlay is not null)
        {
            var plot = Overlap(layouts[0].PlotArea, layouts[1].PlotArea);
            layouts[0] = layouts[0] with { PlotArea = plot };
            layouts[1] = layouts[1] with { PlotArea = plot };
        }

        for (int i = 0; i < charts.Length; i++)
        {
            engines[i].Save(layouts[i]);
        }
    }

    /// <summary>
    /// Gets the size, in twips, of the box Excel 1.00 lays out for an axis's largest tick label (<c>37.09</c>): its
    /// lines of text and widest line with a pixel of margin all round. Number labels run from the scale's minimum to its
    /// maximum in major units, in General, on one line each. Category labels wrap to a category's share of the plot
    /// area's width (a third of the chart's width in a bar chart): a word at a time, a word running to the next space
    /// or hyphen, and a word too wide for a line breaking between characters. A hidden axis, or one without labels,
    /// has none.
    /// </summary>
    /// <param name="chart">The main chart or the overlay.</param>
    /// <param name="fonts">The System's fonts, in which Excel measures the labels.</param>
    /// <param name="axis">The value axis, or the category axis (a scatter chart's X axis).</param>
    public (int Height, int Width) GetTickLabelSize(Chart chart, Rendering.MacFontSet fonts, ChartAxisKind axis = ChartAxisKind.Value)
        => new ChartLayoutEngine(this, chart, fonts).GetTickLabelSize(axis == ChartAxisKind.Category);

    /// <summary>
    /// Works out every automatic scale field of the document's charts as Excel 1.00 does when it draws them in their
    /// windows (a chart Excel has not drawn, at the default layout of <see cref="LayOut(Chart, Rendering.MacFontSet, ExcelVersion, ExcelLanguage?)"/>): first whether the overlay shares the main chart's scales (<c>37.34</c>), then each value axis and
    /// scatter X axis from its data (<see cref="GetDataRange"/>) and the tick labels that fit along it
    /// (<see cref="GetLabelSpaces"/>). Fixed fields stay as they are. A pie chart, which has no axes, and a chart with
    /// no series keep their scales.
    /// </summary>
    /// <param name="fonts">The System's fonts, in which Excel measures the labels.</param>
    /// <param name="version">The release drawing the charts, which decides an automatic title's font.</param>
    /// <param name="language">The language whose built-in formats its numbers are measured in; null for the release's own.</param>
    public void UpdateAutomaticScales(Rendering.MacFontSet fonts, ExcelVersion version = ExcelVersion.Excel100, ExcelLanguage? language = null)
    {
        ArgumentNullException.ThrowIfNull(fonts);
        UpdateSharedScales();
        foreach (var chart in Charts)
        {
            if (HasScales(chart))
            {
                // Both counts come from the saved layout, before either scale changes; a chart Excel has not drawn is
                // laid out afresh, which the counts do not depend on the scales for.
                int value, category;
                if (chart.PlotArea.Box.Height > 0 && chart.PlotArea.Box.Width > 0)
                {
                    value = GetLabelSpaces(chart, fonts, version: version, language: language);
                    category = chart.XScale is null ? 0 : GetLabelSpaces(chart, fonts, ChartAxisKind.Category, version, language);
                }
                else
                {
                    var layout = LayOut(chart, fonts, version, language);
                    (value, category) = (layout.ValueLabelSpaces, layout.CategoryLabelSpaces);
                }

                UpdateScale(chart, ChartAxisKind.Value, value);
                if (chart.XScale is not null)
                {
                    UpdateScale(chart, ChartAxisKind.Category, category);
                }
            }
        }
    }

    /// <summary>
    /// Works out every automatic scale field of the document's charts as <see cref="UpdateAutomaticScales(Rendering.MacFontSet, ExcelVersion, ExcelLanguage?)"/>
    /// does, with the same number of tick labels fitting along every axis: 10 or more gives a linear scale up to 10
    /// intervals, as Excel draws a chart in a window of its usual size.
    /// </summary>
    public void UpdateAutomaticScales(int labelSpaces = 10)
    {
        UpdateSharedScales();
        foreach (var chart in Charts)
        {
            if (HasScales(chart))
            {
                UpdateScale(chart, ChartAxisKind.Value, labelSpaces);
                if (chart.XScale is not null)
                {
                    UpdateScale(chart, ChartAxisKind.Category, labelSpaces);
                }
            }
        }
    }

    private bool HasScales(Chart chart) => chart.Type != ChartType.Pie && !SeriesOf(chart).IsEmpty;

    private static bool Shares(Chart overlay, ChartAxisKind axis)
        => axis == ChartAxisKind.Category ? overlay.SharesXAxisScale : overlay.SharesValueAxisScale;

    // 37.0a for one axis. On a shared axis, the scale is a scatter chart's only when both charts are scatter charts.
    private void UpdateScale(Chart chart, ChartAxisKind axis, int labelSpaces)
    {
        var scale = axis == ChartAxisKind.Category ? chart.XScale! : chart.ValueScale;
        var (min, max) = GetDataRange(chart, axis);
        bool scatter = chart.Type == ChartType.Scatter;
        if (OverlayChart is { } overlay && Shares(overlay, axis))
        {
            scatter &= MainChart.Type == ChartType.Scatter && overlay.Type == ChartType.Scatter;
        }

        scale.SetAutomaticValues(min, max, labelSpaces, scatter);
    }

    // 37.34: with an overlay and series in both charts, whether the overlay shares each axis. The value axis is shared
    // when either chart's value axis is hidden, neither is a pie, and both are bars or neither, and 100% or neither;
    // the category axis when both are scatter charts, or when either's category axis is hidden, neither is a pie or a
    // scatter chart, and both are bars or neither. The chart whose axis is hidden takes the other's logarithmic and
    // reverse-order settings, and on a shared category axis the overlay takes the main chart's crossing.
    internal void UpdateSharedScales()
    {
        if (OverlayChart is not { } overlay || SeriesOf(MainChart).IsEmpty || SeriesOf(overlay).IsEmpty)
        {
            return;
        }

        var main = MainChart;
        bool noPie = main.Type != ChartType.Pie && overlay.Type != ChartType.Pie;
        bool overlayValueHidden = overlay.ValueAxis.Line.Pattern == ChartPattern.None;
        overlay.SharesValueAxisScale = (overlayValueHidden || main.ValueAxis.Line.Pattern == ChartPattern.None)
            && noPie && main.IsBar == overlay.IsBar && main.IsPercent == overlay.IsPercent;
        if (overlay.SharesValueAxisScale)
        {
            var (from, to) = overlayValueHidden ? (main.ValueScale, overlay.ValueScale) : (overlay.ValueScale, main.ValueScale);
            to.IsLogarithmic = from.IsLogarithmic;
            to.ValuesInReverseOrder = from.ValuesInReverseOrder;
        }

        bool overlayCategoryHidden = overlay.CategoryAxis.Line.Pattern == ChartPattern.None;
        bool mainScatter = main.Type == ChartType.Scatter, overlayScatter = overlay.Type == ChartType.Scatter;
        overlay.SharesXAxisScale = mainScatter && overlayScatter
            || (overlayCategoryHidden || main.CategoryAxis.Line.Pattern == ChartPattern.None) && noPie
                && !mainScatter && !overlayScatter && main.IsBar == overlay.IsBar;
        if (overlay.SharesXAxisScale)
        {
            var (from, to) = overlayCategoryHidden ? (main, overlay) : (overlay, main);
            bool reverse = from.XScale is { } fromScale ? fromScale.ValuesInReverseOrder : from.CategoriesInReverseOrder;
            if (to.XScale is { } toScale)
            {
                toScale.ValuesInReverseOrder = reverse;
            }
            else
            {
                to.CategoriesInReverseOrder = reverse;
            }

            if (overlayScatter && from.XScale is { } fromX && to.XScale is { } toX)
            {
                toX.IsLogarithmic = fromX.IsLogarithmic;
            }

            overlay.ValueAxisCrossesBetweenCategories = main.ValueAxisCrossesBetweenCategories;
        }
    }

    // 37.16 for one chart.
    private (double Minimum, double Maximum) GetOwnDataRange(Chart chart, ChartAxisKind axis)
    {
        bool scatter = chart.Type == ChartType.Scatter;
        bool category = axis == ChartAxisKind.Category;
        var scale = category ? chart.XScale ?? chart.ValueScale : chart.ValueScale;
        bool log = scale.IsLogarithmic;
        double empty = log ? 1 : 0;
        bool stacked = !scatter && chart.IsStacked;
        if (stacked && chart.IsPercent)
        {
            return (empty, 100);
        }

        var series = SeriesOf(chart);
        double min = double.PositiveInfinity, max = double.NegativeInfinity;
        if (stacked)
        {
            int points = 0;
            foreach (var s in series)
            {
                points = Math.Max(points, s.Values.Count);
            }

            for (int i = 0; i < points; i++)
            {
                double total = 0;
                foreach (var s in series)
                {
                    if (i < s.Values.Count)
                    {
                        total += Math.Abs(s.Values[i].ToDouble());
                    }
                }

                Add(total, ref min, ref max);
            }
        }
        else
        {
            foreach (var s in series)
            {
                for (int i = 0; i < s.Values.Count; i++)
                {
                    Add(!category ? s.Values[i].ToDouble()
                        : s.SeriesType != ChartSeriesType.Text && i < s.CategoryValues.Count ? s.CategoryValues[i].ToDouble() : i + 1, ref min, ref max);
                }
            }
        }

        return min > max ? (empty, empty) : (stacked ? empty : min, max);

        void Add(double value, ref double min, ref double max)
        {
            if (log && value <= 0)
            {
                return;
            }

            min = Math.Min(min, value);
            max = Math.Max(max, value);
        }
    }
}
