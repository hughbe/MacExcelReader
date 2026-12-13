namespace MacExcelReader.Charts;

// The chart Excel 1.00's New makes of a range of a sheet (docs/Calculation.md, "New charts"): how the range divides
// into series, names, categories and values, and the chart record and window Excel gives it.
internal static class NewChart
{
    // The window Excel 1.00 opens a new chart in (30.01 in 1.00): its contents 200 by 310 pixels, at the standard
    // window's top left stepped past windows already there, which on a Mac Plus with Worksheet1 open is 73, 17 (`New
    // Charts`, `New Chart Windows`). The drawing is the contents less the scroll bars, in twips (spec §16.6).
    private const short WindowTop = 73, WindowLeft = 17;
    internal const short WindowHeight = 200, WindowWidth = 310;
    private const int ScrollBar = 16, TwipsPerPixel = 20;

    /// <summary>The drawing's width or height in twips for a window's contents that wide or high (spec §16.6).</summary>
    internal static short DrawingSize(int contents) => (short)((contents - ScrollBar) * TwipsPerPixel);

    // Each series' label strings are its name, ".", and one of these (spec §16.9).
    private const string FirstLabelPart = "X", SecondLabelPart = "Y";

    // What a cell in the first row or column says about it: a label is text, or a number in a date format.
    private enum Label
    {
        None,
        Text,
        Date,
    }

    // How the range divides: series along its rows or its columns, and whether the first cell across each series is
    // its name and the first series' row or column holds the categories.
    private readonly record struct Shape(bool SeriesInRows, bool Names, bool Categories);

    public static ChartDocument Create(ExcelDocument sheet, ExcelRange range, string sheetTitle, ExcelVersion version, ExcelLanguage language)
    {
        var shape = Divide(sheet, range);
        bool inRows = shape.SeriesInRows;
        int firstRow = range.FirstRow, firstColumn = range.FirstColumn;
        int seriesCount = inRows ? range.RowCount : range.ColumnCount;
        ExcelRange? categories = null;
        if (shape.Categories)
        {
            // The categories are the first row (or column) across the whole range, and the series start after it.
            seriesCount--;
            categories = inRows
                ? new ExcelRange(firstRow, firstColumn, firstRow, range.LastColumn)
                : new ExcelRange(firstRow, firstColumn, range.LastRow, firstColumn);
            if (inRows)
            {
                firstRow++;
            }
            else
            {
                firstColumn++;
            }
        }

        if (shape.Names)
        {
            // The names come first along each series, so its values and the categories start one cell later.
            if (inRows)
            {
                firstColumn++;
                categories = categories is { } c ? new ExcelRange(c.FirstRow, c.FirstColumn + 1, c.LastRow, c.LastColumn) : null;
            }
            else
            {
                firstRow++;
                categories = categories is { } c ? new ExcelRange(c.FirstRow + 1, c.FirstColumn, c.LastRow, c.LastColumn) : null;
            }
        }

        var document = new ChartDocument
        {
            WindowTop = WindowTop,
            WindowLeft = WindowLeft,
            WindowHeight = WindowHeight,
            WindowWidth = WindowWidth,
            ChartWidth = DrawingSize(WindowWidth),
            ChartHeight = DrawingSize(WindowHeight),
        };
        var chart = Chart.CreateNew(version);
        document.Charts.Add(chart);
        for (int i = 0; i < seriesCount; i++)
        {
            var values = inRows
                ? new ExcelRange(firstRow + i, firstColumn, firstRow + i, range.LastColumn)
                : new ExcelRange(firstRow, firstColumn + i, range.LastRow, firstColumn + i);
            string name = shape.Names ? Text(sheet, inRows ? firstRow + i : firstRow - 1, inRows ? firstColumn - 1 : firstColumn + i, language) : string.Empty;
            document.Series.Add(CreateSeries(sheet, sheetTitle, name, values, categories, language));
            chart.SeriesWords.Add((ushort)(i + 1));
        }

        return document;
    }

    private static ChartSeries CreateSeries(ExcelDocument sheet, string sheetTitle, string name, ExcelRange values, ExcelRange? categories, ExcelLanguage language)
    {
        var numbers = new double[values.RowCount * values.ColumnCount];
        int n = 0;
        foreach (var cell in Cells(values))
        {
            numbers[n++] = Number(sheet.Cells.Find(cell));
        }

        var series = ChartSeries.Create(name, numbers, sheetTitle, Reference(values), categories is { } c ? Reference(c) : null);
        series.FirstLabel = LabelText(name, FirstLabelPart);
        series.SecondLabel = LabelText(name, SecondLabelPart);
        series.SetValueFormat(Format(sheet, values));
        if (categories is not { } range)
        {
            series.CategoriesHeldAs = ChartReferenceKind.None;
            series.SetCategoryFormat(0);
            return series;
        }

        series.SetCategoryFormat(Format(sheet, range));
        bool text = false;
        foreach (var cell in Cells(range))
        {
            text |= sheet.Cells.Find(cell)?.Value.Kind == ExcelValueKind.Text;
        }

        series.CategoryValues.Clear();
        foreach (var cell in Cells(range))
        {
            if (text)
            {
                series.CategoryTexts.Add(Text(sheet, cell.Row, cell.Column, language));
            }
            else
            {
                series.CategoryValues.Add(MicrosoftDecimal.FromDouble(Number(sheet.Cells.Find(cell))));
            }
        }

        if (text)
        {
            series.SeriesType = ChartSeriesType.Text;
        }

        return series;
    }

    // Excel's division of the range (docs/Calculation.md, "New charts").
    private static Shape Divide(ExcelDocument sheet, ExcelRange range)
    {
        int rows = range.RowCount, columns = range.ColumnCount;
        int top = range.FirstRow, left = range.FirstColumn;
        if (rows == 1)
        {
            return new Shape(SeriesInRows: true, Names: columns > 1 && LabelOf(sheet, top, left) != Label.None, Categories: false);
        }

        if (columns == 1)
        {
            return new Shape(SeriesInRows: false, Names: LabelOf(sheet, top, left) != Label.None, Categories: false);
        }

        if (sheet.Cells.Find(top, left) is not { HasValue: true })
        {
            return new Shape(SeriesInRows: rows <= columns, Names: true, Categories: true);
        }

        // The first label along the first row, after the corner, makes that row labels; then likewise down the first
        // column. Each takes one row or column off the size that decides the direction.
        var rowLabel = Label.None;
        for (int column = left + 1; column <= range.LastColumn && rowLabel == Label.None; column++)
        {
            rowLabel = LabelOf(sheet, top, column);
        }

        var columnLabel = Label.None;
        for (int row = top + 1; row <= range.LastRow && columnLabel == Label.None; row++)
        {
            columnLabel = LabelOf(sheet, row, left);
        }

        bool rowLabels = rowLabel != Label.None, columnLabels = columnLabel != Label.None;
        if (rowLabels)
        {
            rows--;
        }

        if (columnLabels)
        {
            columns--;
        }

        // Dates along one edge only make the categories, so the series run the other way; otherwise they run along the
        // longer side, rows when it is square.
        bool inRows = (rowLabel == Label.Date) != (columnLabel == Label.Date) ? rowLabel == Label.Date : rows <= columns;
        if (!rowLabels && !columnLabels && LabelOf(sheet, top, left) != Label.None)
        {
            // Only the corner is a label: it names the first series.
            columnLabels = inRows;
            rowLabels = !inRows;
        }

        return new Shape(inRows, Names: inRows ? columnLabels : rowLabels, Categories: inRows ? rowLabels : columnLabels);
    }

    private static Label LabelOf(ExcelDocument sheet, int row, int column)
        => sheet.Cells.Find(row, column) switch
        {
            { Value.Kind: ExcelValueKind.Text } => Label.Text,
            { Value.Kind: ExcelValueKind.Number } cell when ExcelValueFormatter.IsDateFormat(cell.NumberFormat, sheet) => Label.Date,
            _ => Label.None,
        };

    // A cell as a chart value: a number, 1 or 0 for TRUE and FALSE, and 0 for anything else.
    private static double Number(ExcelCell? cell)
        => cell?.Value is { } value ? value.Kind switch
        {
            ExcelValueKind.Number => value.Number,
            ExcelValueKind.Boolean => value.Boolean ? 1 : 0,
            _ => 0,
        } : 0;

    // A cell as a series name or text category: its text, or its number, TRUE and FALSE as 1 and 0, or an error as 0,
    // in the cell's format; nothing for an empty cell.
    private static string Text(ExcelDocument sheet, int row, int column, ExcelLanguage language)
    {
        if (sheet.Cells.Find(row, column) is not { HasValue: true } cell)
        {
            return string.Empty;
        }

        var value = cell.Value;
        return value.Kind switch
        {
            ExcelValueKind.Text => value.Text,
            ExcelValueKind.Empty => string.Empty,
            _ => ExcelValueFormatter.Format(Number(cell), cell.NumberFormat, sheet, ExcelVersion.Excel100, language),
        };
    }

    // The format the cells share, or MixedFormats.
    private static int Format(ExcelDocument sheet, ExcelRange range)
    {
        int format = -1;
        foreach (var address in Cells(range))
        {
            int cellFormat = sheet.Cells.Find(address)?.NumberFormat ?? 0;
            if (format >= 0 && cellFormat != format)
            {
                return ChartSeries.MixedFormats;
            }

            format = cellFormat;
        }

        return format;
    }

    // A label string: the name, ".", and the part, cut to a Pascal string's 255 characters.
    private static string LabelText(string name, string part)
    {
        string label = name + "." + part;
        return label.Length <= byte.MaxValue ? label : label[..byte.MaxValue];
    }

    private static string Reference(ExcelRange range)
        => $"R{range.FirstRow + 1}C{range.FirstColumn + 1}:R{range.LastRow + 1}C{range.LastColumn + 1}";

    private static IEnumerable<ExcelCellAddress> Cells(ExcelRange range)
    {
        for (int row = range.FirstRow; row <= range.LastRow; row++)
        {
            for (int column = range.FirstColumn; column <= range.LastColumn; column++)
            {
                yield return new ExcelCellAddress(row, column);
            }
        }
    }
}
