using MacExcelReader.Charts;
using static MacExcelReader.Tests.TestData;

namespace MacExcelReader.Tests;

public class ChartDocumentTests
{
    [Theory]
    [InlineData(1.0, "4110000000000000")]
    [InlineData(0.0, "0000000000000000")]
    [InlineData(-2.5, "C125000000000000")]
    [InlineData(123.456, "4312345600000000")]
    public void MicrosoftDecimal_EncodesKnownValues(double value, string hex)
    {
        var encoded = MicrosoftDecimal.FromDouble(value);
        Assert.Equal(hex, Convert.ToHexString(encoded.ToBytes()));
        Assert.Equal(value, encoded.ToDouble());
    }

    [Theory]
    [InlineData(1e-30)]
    [InlineData(6.02214076e23)]
    [InlineData(-0.000123)]
    public void MicrosoftDecimal_RoundTrips(double value)
    {
        Assert.Equal(value, MicrosoftDecimal.FromDouble(value).ToDouble(), 12);
    }

    [Fact]
    public void MicrosoftDecimal_HandlesBoundsAndValidation()
    {
        Assert.Throws<ArgumentException>(() => MicrosoftDecimal.FromBytes(new byte[7]));
        Assert.Throws<ArgumentOutOfRangeException>(() => MicrosoftDecimal.FromDouble(double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => MicrosoftDecimal.FromDouble(double.PositiveInfinity));
        Assert.Equal(MicrosoftDecimal.Zero, MicrosoftDecimal.FromDouble(-0));
        Assert.True(MicrosoftDecimal.FromDouble(2) == MicrosoftDecimal.FromDouble(2));
        Assert.True(MicrosoftDecimal.FromDouble(2) != MicrosoftDecimal.FromDouble(3));
        Assert.True(MicrosoftDecimal.FromDouble(2).Equals((object)MicrosoftDecimal.FromDouble(2)));
        Assert.False(MicrosoftDecimal.FromDouble(2).Equals(2));
        Assert.Equal(MicrosoftDecimal.FromDouble(2).GetHashCode(), MicrosoftDecimal.FromDouble(2).GetHashCode());
        Assert.Equal("2", MicrosoftDecimal.FromDouble(2).ToString());
        Assert.Equal(9.9999999999999E+62, MicrosoftDecimal.FromDouble(1E+100).ToDouble());
        Assert.Equal(1E-64, MicrosoftDecimal.FromDouble(1E-100).ToDouble());
    }

    [Fact]
    public void ChartOptions_RoundTrip()
    {
        var document = ChartDocument.Create(ChartType.ColumnOrBar);
        var chart = document.MainChart;
        chart.IsBar = true;
        chart.IsStacked = true;
        chart.IsPercent = true;
        chart.VaryByCategory = true;
        chart.AutomaticSeriesDistribution = true;
        chart.FirstOverlaySeries = 7;
        chart.Overlap = -25;
        chart.ClusterSpacing = 80;
        chart.FirstSliceAngle = 45;
        chart.ValueAxisCrossesAtCategory = 9;
        chart.ValueAxisCrossesBetweenCategories = false;
        chart.ValueAxisCrossesAtMaximumCategory = true;
        chart.CategoriesInReverseOrder = true;
        chart.CategoriesBetweenTickLabels = 3;
        var axis = chart.CategoryAxis;
        axis.MinorTickMarks = TickMarkType.Cross;
        axis.MajorGridlines.Pattern = ChartPattern.LightGray;
        axis.MinorGridlines.Pattern = ChartPattern.DarkGray;
        axis.SetFont(new ChartFont(2, 12, true, true));
        chart.SetLegendFont(new ChartFont(3, 15, false, true));
        chart.LegendSpacingCode = 3;
        chart.OverlayFlags = 0x0C;
        chart.GapAbovePlot = 266;
        var scale = chart.ValueScale;
        scale.Minimum = -10;
        scale.Maximum = 20;
        scale.MajorUnit = 5;
        scale.MinorUnit = 1;
        scale.CrossesAt = 2;
        scale.AutomaticMinimum = false;
        scale.AutomaticMaximum = false;
        scale.AutomaticMajorUnit = false;
        scale.AutomaticMinorUnit = false;
        scale.AutomaticCrossesAt = false;
        scale.IsLogarithmic = true;
        scale.ValuesInReverseOrder = true;

        var reread = ChartDocument.Read(document.ToArray()).MainChart;
        Assert.True(reread.IsBar && reread.IsStacked && reread.IsPercent);
        Assert.True(reread.VaryByCategory && reread.AutomaticSeriesDistribution);
        Assert.Equal(7, reread.FirstOverlaySeries);
        Assert.Equal(-25, reread.Overlap);
        Assert.Equal(80, reread.ClusterSpacing);
        Assert.Equal(45, reread.FirstSliceAngle);
        Assert.Equal(9, reread.ValueAxisCrossesAtCategory);
        Assert.False(reread.ValueAxisCrossesBetweenCategories);
        Assert.True(reread.ValueAxisCrossesAtMaximumCategory);
        Assert.True(reread.CategoriesInReverseOrder);
        Assert.Equal(3, reread.CategoriesBetweenTickLabels);
        Assert.Equal(TickMarkType.Cross, reread.CategoryAxis.MinorTickMarks);
        Assert.Equal(ChartPattern.LightGray, reread.CategoryAxis.MajorGridlines.Pattern);
        Assert.Equal(ChartPattern.DarkGray, reread.CategoryAxis.MinorGridlines.Pattern);
        Assert.Equal(-10, reread.ValueScale.Minimum);
        Assert.Equal(20, reread.ValueScale.Maximum);
        Assert.Equal(5, reread.ValueScale.MajorUnit);
        Assert.Equal(1, reread.ValueScale.MinorUnit);
        Assert.Equal(2, reread.ValueScale.CrossesAt);
        Assert.True(reread.ValueScale.IsLogarithmic && reread.ValueScale.ValuesInReverseOrder);
        // A font set as Excel saves it reads back from the hidden fields, and from the codes for older versions,
        // where 15 points comes back as 18 (spec §16.4).
        Assert.Equal(new ChartFont(2, 12, true, true), reread.CategoryAxis.GetFont(12));
        Assert.Equal(new ChartFont(2, 12, true, true), reread.CategoryAxis.GetFont(8));
        Assert.Equal(new ChartFont(3, 15, false, true), reread.GetLegendFont(12));
        Assert.Equal(new ChartFont(3, 18, false, true), reread.GetLegendFont(8));
        Assert.Equal(200, reread.LegendSpacing);
        Assert.Equal(0x0C, reread.OverlayFlags);
        Assert.Equal(266, reread.GapAbovePlot);
        Assert.False(reread.SharesValueAxisScale);
    }

    [Fact]
    public void ChartTextOptions_RoundTrip()
    {
        var document = ChartDocument.Create(ChartType.Line);
        var text = ChartText.Create(ChartTextKind.DataLabel, "Sales");
        text.SeriesNumber = 2;
        text.PointNumber = 255;
        text.IsVertical = true;
        text.HorizontalAlignment = ChartHorizontalAlignment.Right;
        text.VerticalAlignment = ChartVerticalAlignment.Center;
        text.ShowKey = true;
        text.ShowValue = true;
        text.SetFont(new ChartFont(2, 10, true, false));
        text.ArrowTip = new ChartPoint(1234, -56);
        text.HorizontalPosition = 500;
        text.ArrowTipHorizontalPosition = 750;
        document.MainChart.Texts.Add(text);
        var reread = ChartDocument.Read(document.ToArray()).MainChart.Texts.Single();

        Assert.Equal(new ChartFont(2, 10, true, false), reread.GetFont());
        Assert.Equal(new ChartPoint(1234, -56), reread.ArrowTip);
        Assert.Equal((500, 750), (reread.HorizontalPosition, reread.ArrowTipHorizontalPosition));

        Assert.Equal(ChartTextKind.DataLabel, reread.Kind);
        Assert.Equal(2, reread.SeriesNumber);
        Assert.Equal(255, reread.PointNumber);
        Assert.True(reread.IsVertical);
        Assert.Equal(ChartHorizontalAlignment.Right, reread.HorizontalAlignment);
        Assert.Equal(ChartVerticalAlignment.Center, reread.VerticalAlignment);
        Assert.True(reread.ShowKey && reread.ShowValue);
        Assert.Equal("DataLabel: Sales", reread.ToString());
        Assert.Throws<ArgumentException>(() => new ChartText(new byte[45]));
    }

    [Fact]
    public void ChartDocument_PreservesOptionalCollectionsAndStreams()
    {
        var document = ChartDocument.Create(ChartType.ColumnOrBar);
        document.CodeSegment = new byte[] { 1, 2, 3 };
        document.PageSetup = new ChartPageSetup { TopMargin = 0.5, PrintHeight = 0.75, LeftMargin = 1, PrintWidth = 1.25, Header = "&f", Footer = "Page &p", FitToPage = true };
        document.PageSetup.SetPrintRecord(Enumerable.Range(0, ChartPageSetup.PrintRecordSize).Select(i => (byte)i).ToArray());
        document.Charts.Insert(0, Chart.Create(ChartType.Line));
        document.MainChart.SeriesWords.AddRange([10, 20]);
        document.MainChart.PointFormats.Add(new ChartPointFormat(new byte[ChartPointFormat.RecordSize]));

        var textSeries = ChartSeries.Create("Categories", [], "Data", "R2C1:R2C2", "R1C1:R1C2");
        textSeries.SeriesType = ChartSeriesType.Text;
        textSeries.CategoryTexts.AddRange(["One", "Two"]);
        textSeries.Values.AddRange([MicrosoftDecimal.FromDouble(3), MicrosoftDecimal.FromDouble(4)]);
        document.Series.Add(textSeries);

        var path = Path.GetTempFileName();
        try
        {
            document.Save(path);
            var reread = ChartDocument.Load(path);
            Assert.NotNull(reread.OverlayChart);
            Assert.Equal([1, 2, 3], reread.CodeSegment.ToArray());
            Assert.Equal(document.PageSetup.ToArray(), reread.PageSetup!.ToArray());
            Assert.Equal((0.5, 0.75, 1.0, 1.25), (reread.PageSetup.TopMargin, reread.PageSetup.PrintHeight, reread.PageSetup.LeftMargin, reread.PageSetup.PrintWidth));
            Assert.Equal(("&f", "Page &p", true), (reread.PageSetup.Header, reread.PageSetup.Footer, reread.PageSetup.FitToPage));
            Assert.Equal(Enumerable.Range(0, ChartPageSetup.PrintRecordSize).Select(i => (byte)i), reread.PageSetup.PrintRecord.ToArray());
            Assert.Equal([10, 20], reread.MainChart.SeriesWords);
            Assert.Single(reread.MainChart.PointFormats);
            Assert.Equal(["One", "Two"], reread.Series[0].CategoryTexts);
            Assert.Equal([3, 4], reread.Series[0].Values.Select(v => v.ToDouble()));
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    public void ChartDocument_ReadsVersion1AndRejectsBadChartCounts()
    {
        // Version 1 is Excel 1.5's mark for a chart with more than 102 categories, laid out as version 12.
        var versionOne = ChartDocument.Create(ChartType.Line).ToArray();
        versionOne[3] = 1;
        Assert.Equal(1, ChartDocument.Read(versionOne).Version);

        var noCharts = ChartDocument.Create(ChartType.Line);
        noCharts.Charts.Clear();
        Assert.Throws<InvalidOperationException>(() => noCharts.ToArray());
        noCharts.Charts.AddRange([Chart.Create(ChartType.Line), Chart.Create(ChartType.Line), Chart.Create(ChartType.Line)]);
        Assert.Throws<InvalidOperationException>(() => noCharts.ToArray());
    }

    [Fact]
    public void ChartValueTypes_ValidateConstructorsAndFlags()
    {
        Assert.Throws<ArgumentNullException>(() => new Chart(null!));
        Assert.Throws<ArgumentNullException>(() => new ChartSeries(null!));
        Assert.Throws<ArgumentNullException>(() => new ChartText(null!));
        Assert.Throws<ArgumentException>(() => new Chart(new byte[Chart.RecordSize - 1]));
        Assert.Throws<ArgumentException>(() => new ChartSeries(new byte[ChartSeries.HeaderSize - 1]));

        var chart = Chart.Create(ChartType.Line);
        Assert.Null(chart.XScale);
        var x = chart.AddXScale();
        Assert.Same(x, chart.AddXScale());
        Assert.True(x.AutomaticMinimum);
        chart.RemoveXScale();
        Assert.Null(chart.XScale);
        var text = ChartText.Create(ChartTextKind.ChartTitle, "x");
        text.IsAutomaticText = true;
        text.IsAutomaticText = false;
    }

    [Fact]
    public void ChartDocument_RejectsInvalidFixedSizeBuffers()
    {
        var pageSetup = new ChartPageSetup();
        Assert.Throws<ArgumentException>(() => pageSetup.SetPrintRecord(new byte[ChartPageSetup.PrintRecordSize - 1]));
        Assert.Throws<ArgumentException>(() => pageSetup.Header = new string('x', 256));

        Assert.Throws<ArgumentException>(() => new ChartPointFormat(new byte[ChartPointFormat.RecordSize - 1]));
    }

    [Fact]
    public void Create_WriteAndRead_RoundTrips()
    {
        var document = ChartDocument.Create(ChartType.ColumnOrBar);
        var chart = document.MainChart;
        chart.IsStacked = true;
        chart.LegendPosition = LegendPosition.Vertical;
        chart.ValueScale.AutomaticMaximum = false;
        chart.ValueScale.Maximum = 250;
        chart.Texts.Add(ChartText.Create(ChartTextKind.ChartTitle, "Sales"));
        var label = ChartText.Create(ChartTextKind.DataLabel, string.Empty);
        label.IsAutomaticText = true;
        label.Text = null;
        chart.Texts.Add(label);

        var first = ChartSeries.Create("Q1", [1, 2.5, 4], "Data", "R1C1:R1C3");
        first.InFirstList = true;
        document.Series.Add(first);
        document.Series.Add(ChartSeries.Create("Q2", [10, 20], "Data", "R2C1:R2C2"));

        var bytes = document.ToArray();
        var reread = ChartDocument.Read(bytes);

        Assert.Equal(ChartType.ColumnOrBar, reread.MainChart.Type);
        Assert.True(reread.MainChart.IsStacked);
        Assert.Equal(LegendPosition.Vertical, reread.MainChart.LegendPosition);
        Assert.Equal(250, reread.MainChart.ValueScale.Maximum);
        Assert.Equal("Sales", reread.MainChart.Texts[0].Text);
        Assert.Null(reread.MainChart.Texts[1].Text);
        Assert.Equal(2, reread.Series.Count);
        Assert.Equal([1, 2.5, 4], reread.Series[0].Values.Select(v => v.ToDouble()));
        Assert.Equal("Q2", reread.Series[1].Name);
        Assert.Equal("R2C1:R2C2", reread.Series[1].ValuesReference);
        Assert.Equal("Data", reread.Series[1].SourceDocument);
        Assert.Equal(bytes, reread.ToArray());
    }

    [Fact]
    public void SeriesFormats_RoundTripAndResolve()
    {
        // With version bit 3 the stored indices; without it, the class and sub-code, or a date series' flags
        // (spec §16.9).
        var series = ChartSeries.Create("S", [1, 2], "Data", "R1C1:R1C2", "R2C1:R2C2", [1, 2]);
        series.CategoryFormatIndex = 14;
        series.ValueFormatIndex = 8;
        (series.CategoryFormatClass, series.CategoryFormatSubCode) = (4, 0);
        (series.ValueFormatClass, series.ValueFormatSubCode) = (5, 3);
        var document = ChartDocument.Create(ChartType.Line);
        document.Series.Add(series);
        var reread = ChartDocument.Read(document.ToArray()).Series.Single();
        Assert.Equal(ChartReferenceKind.Formula, reread.CategoriesHeldAs);
        Assert.Equal(ChartReferenceKind.Formula, reread.ValuesHeldAs);
        Assert.Equal((14, 8), (reread.GetCategoryFormat(12), reread.GetValueFormat(12)));
        Assert.Equal((5, 8), (reread.GetCategoryFormat(4), reread.GetValueFormat(4)));
        reread.SeriesType = ChartSeriesType.Dates;
        reread.DateFlags = 12;
        Assert.Equal(12, reread.GetCategoryFormat(4));
    }

    [Fact]
    public void Create_Scatter_HasXScale()
    {
        var bytes = ChartDocument.Create(ChartType.Scatter).ToArray();
        var reread = ChartDocument.Read(bytes);
        Assert.NotNull(reread.MainChart.XScale);
        Assert.True(reread.MainChart.XScale!.AutomaticMinimum);
    }

    [Fact]
    public void Read_WorksheetBytes_Throws()
    {
        Assert.Throws<ExcelFormatException>(() => ChartDocument.Read(new byte[200]));
    }

    public static TheoryData<string> Charts => AllCharts();

    [Theory]
    [MemberData(nameof(Charts))]
    public void PointFormats_LeaveTheUnusedBytesAtZero(string sample)
    {
        // Excel 1.00 clears a point format when it makes one and never touches bytes 0 and 5 or bits 14 and 8-0 of
        // word 8 (spec §16.8). Bytes 0, 5 and 9 are Excel 1.5's colours, which the library chose in one sample.
        if (sample.EndsWith("Draw Colour Series Explicit 1.5", StringComparison.Ordinal))
        {
            return;
        }

        var document = ChartDocument.Read(File.ReadAllBytes(SampleFile(sample)));
        foreach (var chart in document.Charts)
        {
            var formats = chart.PointFormats.Append(chart.DefaultSeriesFormat).Select(f => f.ToArray());
            Assert.All(formats, format =>
            {
                Assert.Equal(0, format[0]);
                Assert.Equal(0, format[5]);
                Assert.Equal(0, format[8] & 0x41);
                Assert.Equal(0, format[9]);
            });
        }
    }

    [Theory]
    [MemberData(nameof(Charts))]
    public void FontDescriptors_CodeTheirStyleBits(string sample)
    {
        // Excel's writer adds 0x80 to the font byte for style bit 4 (bold) and 0x40 for bit 5 (italic), and leaves
        // bits 3-0 of the style clear. It sets bits 7-6 together when it makes a descriptor (spec §16.4).
        var document = ChartDocument.Read(File.ReadAllBytes(SampleFile(sample)));
        foreach (var chart in document.Charts)
        {
            var descriptors = new List<ChartFontDescriptor> { chart.CategoryAxis.Font, chart.ValueAxis.Font, chart.LegendFont };
            descriptors.AddRange(chart.Texts.Select(t => t.Font));
            Assert.All(descriptors, font =>
            {
                Assert.Equal(font.IsBold, (font.FontCode & 0x80) != 0);
                Assert.Equal(font.IsItalic, (font.FontCode & 0x40) != 0);
                Assert.Equal(0, font.Style & 0x0F);
                Assert.Contains(font.Style & 0xC0, new[] { 0, 0xC0 });
            });
        }
    }

    [Theory]
    [InlineData(1, 0, 3, 9, false)]
    [InlineData(0x81, 2, 3, 18, true)]
    [InlineData(16, 1, 2, 12, false)]
    [InlineData(32, 2, 0, 24, false)]
    [InlineData(0, 1, 3, 12, false)]
    public void LabelFont_WithoutHiddenFonts_ConvertsTheCodesAsExcelDoes(int code, int index, int family, int size, bool bold)
    {
        // A chart version without bit 2 opens its fonts from the Microsoft Chart codes, which do not undo every size:
        // 15-point Geneva (index 2) opens as 18 (spec §16.4).
        var document = ChartDocument.Create(ChartType.Line);
        document.Version = 8;
        (document.MainChart.CategoryAxis.Font.FontCode, document.MainChart.CategoryAxis.Font.SizeIndex) = ((byte)code, (byte)index);
        Assert.Equal(new ChartFont(family, size, bold, false), document.GetLabelFont(document.MainChart.CategoryAxis));
    }

    [Fact]
    public void Clock_HourLabelsAreBold()
    {
        // CLOCK.CH's hour labels are bold: style bit 4 and font code 0x80, as Excel 1.00 draws them (spec §16.4).
        var document = ChartDocument.Load(SamplePath("CLOCK.CH"));
        var labels = document.MainChart.Texts.Where(t => t.Kind == ChartTextKind.FreeText && !t.IsArrow).ToList();
        Assert.NotEmpty(labels);
        Assert.All(labels, t => Assert.True(t.Font.IsBold && !t.Font.IsItalic));
    }

    [Fact]
    public void MainChart_WithNoCharts_Throws()
    {
        var document = ChartDocument.Create(ChartType.ColumnOrBar);
        document.Charts.Clear();
        Assert.Throws<InvalidOperationException>(() => document.MainChart);
        Assert.Null(document.OverlayChart);
    }

    [Fact]
    public async Task StreamsAndSpans_RoundTrip()
    {
        var bytes = Sample("PROFIT CHART");
        var stream = new MemoryStream();
        ChartDocument.Read(bytes.AsSpan()).Write(stream);
        Assert.Equal(bytes, stream.ToArray());
        stream.Position = 0;
        var reread = await ChartDocument.ReadAsync(stream);
        var output = new MemoryStream();
        await reread.WriteAsync(output);
        Assert.Equal(bytes, output.ToArray());
    }

    [Fact]
    public void SetAutomaticValues_PicksTheMajorUnitFromTheTable()
    {
        // 10 intervals over 0 to 101: 10.1% of 100 each, so 20% of it, 20 (37.0a).
        var scale = Chart.Create(ChartType.Line).ValueScale;
        scale.SetAutomaticValues(0, 101, 10);
        Assert.Equal((0.0, 120.0, 20.0, 4.0, 0.0), (scale.Minimum, scale.Maximum, scale.MajorUnit, scale.MinorUnit, scale.CrossesAt));

        // Fewer label spaces, wider units: 2 intervals over 0 to 7 need 350% each, so 500%.
        scale.SetAutomaticValues(0, 7, 2);
        Assert.Equal((0.0, 10.0, 5.0), (scale.Minimum, scale.Maximum, scale.MajorUnit));
    }

    [Fact]
    public void SetAutomaticValues_KeepsFixedFields()
    {
        var scale = Chart.Create(ChartType.Line).ValueScale;
        scale.AutomaticMinimum = false;
        scale.Minimum = 2;
        scale.SetAutomaticValues(0, 10, 10);
        Assert.Equal((2.0, 10.0, 1.0, 2.0), (scale.Minimum, scale.Maximum, scale.MajorUnit, scale.CrossesAt));
    }

    [Fact]
    public void GetSeries_SplitsAtTheOverlaysFirstSeries()
    {
        var document = ChartDocument.Create(ChartType.ColumnOrBar);
        var overlay = Chart.Create(ChartType.Line);
        overlay.FirstOverlaySeries = 3;
        document.Charts.Insert(0, overlay);
        for (int i = 0; i < 4; i++)
        {
            document.Series.Add(ChartSeries.Create($"S{i}", [i, i + 1], "Data", $"R{i + 1}C1:R{i + 1}C2"));
        }

        Assert.Equal(["S0", "S1"], document.GetSeries(document.MainChart).Select(s => s.Name));
        Assert.Equal(["S2", "S3"], document.GetSeries(overlay).Select(s => s.Name));
        Assert.Equal((0.0, 2.0), document.GetDataRange(document.MainChart));
        Assert.Equal((2.0, 4.0), document.GetDataRange(overlay));
    }

    [Fact]
    public void AxisFont_ReadsTheHiddenNumberAndSize()
    {
        // Geneva 9 on the value axis of a library chart: the codes are 1 and 0, the real number and size hide in the
        // axis line's and major gridlines' words (spec §16.4).
        var document = ChartDocument.Load(TestData.SamplePath("Scale Window Geneva 9"));
        var axis = document.MainChart.ValueAxis;
        Assert.Equal(3, axis.SavedFontNumber);
        Assert.Equal(9, axis.SavedFontSize);
        Assert.Equal(new ChartFont(3, 9, false, false), document.GetLabelFont(axis));

        // A Microsoft Chart file (version without bit 2) is read from the codes: Geneva, size index 0.
        document.Version = 3;
        Assert.Equal(new ChartFont(3, 9, false, false), document.GetLabelFont(axis));

        // A library chart's labels are the System font at its size; the saved number and size can be set.
        var library = ChartDocument.Create(ChartType.Line);
        Assert.Equal(new ChartFont(0, 12, false, false), library.GetLabelFont(library.MainChart.ValueAxis));
        library.MainChart.ValueAxis.SavedFontNumber = 4;
        library.MainChart.ValueAxis.SavedFontSize = 10;
        Assert.Equal(new ChartFont(4, 10, false, false), library.GetLabelFont(library.MainChart.ValueAxis));
    }

    [Theory]
    [InlineData("R1C1", ChartReferenceKind.Formula)]
    [InlineData("r2c3:R4c5", ChartReferenceKind.Formula)]
    [InlineData("R1:3C2", ChartReferenceKind.Formula)]
    [InlineData("R2C1:3", ChartReferenceKind.Formula)]
    [InlineData("R1:2C3:4", ChartReferenceKind.Formula)]
    [InlineData("", ChartReferenceKind.ChartData)]
    [InlineData("R1C1 ", ChartReferenceKind.Text)]
    [InlineData("R1C1:", ChartReferenceKind.Text)]
    [InlineData("A1", ChartReferenceKind.Text)]
    [InlineData("RC1", ChartReferenceKind.Text)]
    [InlineData("R1C1:R2", ChartReferenceKind.Text)]
    [InlineData("Sales", ChartReferenceKind.Text)]
    public void ChartSeries_AMicrosoftChartFileHoldsAMarkedReferenceByItsText(string reference, ChartReferenceKind kind)
    {
        // In a Microsoft Chart file a marked series' reference is a formula when it reads as R1C1 cells or Multiplan's
        // ranges, the chart's own data when empty and literal text otherwise; an unmarked series has no document and
        // holds both as the chart's own data (spec §16.9).
        const int microsoftChart = 4;
        var series = ChartSeries.Create("S", [1, 2, 3], "Data", "R9C9", reference);
        Assert.Equal((ChartReferenceKind.ChartData, ChartReferenceKind.ChartData, string.Empty), (series.GetCategoriesHeldAs(microsoftChart), series.GetValuesHeldAs(microsoftChart), series.GetSourceDocument(microsoftChart)));

        series.MultiplanLink = true;
        Assert.Equal((kind, ChartReferenceKind.Formula, "Data"), (series.GetCategoriesHeldAs(microsoftChart), series.GetValuesHeldAs(microsoftChart), series.GetSourceDocument(microsoftChart)));
        Assert.Equal((series.CategoriesHeldAs, series.ValuesHeldAs), (series.GetCategoriesHeldAs(ChartDocument.CurrentVersion), series.GetValuesHeldAs(ChartDocument.CurrentVersion)));
    }
}
