using MacExcelReader.Internal;

namespace MacExcelReader;

// The commands that format cells, fill them, name them and change the document's settings (docs/Calculation.md,
// `Format Commands`).
internal sealed partial class CommandSession
{
    // COLUMN.WIDTH(width, columns): the columns of the reference, or of the selection, set to the width in characters
    // (ExcelSheetState.SetColumnWidthInCharacters), 10 with none given. A protected document, or a width over 765
    // pixels, gives #VALUE! (07.1e in 1.00).
    private Operand ColumnWidth(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (widthArgument, columnsArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        if (active.Document.State.IsProtected)
        {
            return Operand.Of(ExcelError.Value);
        }

        double width = StandardColumnWidth;
        if (arguments.Length > 0 && !e.TryNumber(e.ToValue(widthArgument), out width, out _))
        {
            return Operand.Missing;
        }

        // Excel 1.5 checks the width before the columns (`Macro Fuzz`: COLUMN.WIDTH(255,-1) is #VALUE!, #REF! in 1.00).
        var state = active.Document.State;
        if (e.Version >= ExcelVersion.Excel150 && !state.IsColumnWidthInCharacters(width))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (columnsArgument.IsGiven())
        {
            // Text naming no cells gives #REF! (`Reference Arguments`: COLUMN.WIDTH(12,"a")).
            var areas = new List<CellArea>();
            if (!TryReferenceAreas(columnsArgument, active, areas))
            {
                return Operand.Of(ExcelError.Reference);
            }

            // Cells on another document stand for their columns of this one (`Other Documents`: COLUMN.WIDTH(12,$A$1) of
            // the macro sheet sets column A).
            foreach (var area in areas)
            {
                if (!state.SetColumnWidthInCharacters(area.FirstColumn, area.LastColumn, width))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }
        else
        {
            foreach (var range in Runner.Selection)
            {
                if (!state.SetColumnWidthInCharacters(range.FirstColumn, range.LastColumn, width))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }

        Refreeze(active.Document);
        PrintNames.Update(active.Document, Runner.Printer.Type);
        Runner.Changed.Add(active.Document);
        return Operand.Of(true);
    }

    // The width COLUMN.WIDTH gives with none: the standard 10 characters.
    private const double StandardColumnWidth = 10;

    // BORDER(outline, left, right, top, bottom): each selected cell's edges set by TRUE and cleared by FALSE, one left
    // out staying as it was, and with outline TRUE the edges on the outside of its range set (`Format Commands`: D2:D3
    // outlined are LRT and LRB; `Open Commands`: LRTB then BORDER(FALSE,FALSE,FALSE,TRUE) is TB, and outline FALSE and
    // BORDER() change nothing). Outline sets the outside edges even where they are given FALSE, which clears the
    // inside ones (`Last Commands`: D2:E3 with every edge, then BORDER(TRUE,FALSE,FALSE,FALSE,FALSE), LT RT LB RB).
    private Operand Border(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (outlineArgument, leftArgument, rightArgument, topArgument, bottomArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        bool outline = Logical(e, outlineArgument) ?? false;
        bool? left = Logical(e, leftArgument), right = Logical(e, rightArgument), top = Logical(e, topArgument), bottom = Logical(e, bottomArgument);
        var document = active.Document;
        var ranges = FormatRanges(document);
        for (int i = 0; i < ranges.Count; i++)
        {
            // The outline is the selected range's, beyond the cells it reaches.
            var (range, selected) = (ranges[i], Runner.Selection[i]);
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    var cell = document.Cells[row, column];
                    cell.LeftBorder = (left ?? cell.LeftBorder) || outline && column == selected.FirstColumn;
                    cell.RightBorder = (right ?? cell.RightBorder) || outline && column == selected.LastColumn;
                    cell.TopBorder = (top ?? cell.TopBorder) || outline && row == selected.FirstRow;
                    cell.BottomBorder = (bottom ?? cell.BottomBorder) || outline && row == selected.LastRow;
                }
            }
        }

        Runner.Changed.Add(document);
        return Operand.Of(true);
    }

    // CELL.PROTECTION(locked, hidden): the selection locked or not, its formulas hidden or not; one left out stays.
    private Operand CellProtection(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (lockedArgument, hiddenArgument) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        bool? locked = Logical(e, lockedArgument), hidden = Logical(e, hiddenArgument);
        foreach (var cell in SelectedCells(active.Document))
        {
            cell.IsLocked = locked ?? cell.IsLocked;
            cell.IsHidden = hidden ?? cell.IsHidden;
        }

        Runner.Changed.Add(active.Document);
        return Operand.Of(true);
    }

    // FONT(name, size): the active document's standard font (ExcelSheetState.SetStandardFont), its row height floored
    // by the Mac's screen width. A font the library has no metrics for is not carried out.
    private Operand Font(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        // The size, from 4 to 127 points, is taken as a word (07.19 in 1.00): FONT("Geneva", 10.5) is 10 points, and one
        // out of range gives #VALUE!.
        const int SmallestSize = 4, LargestSize = 127;
        var (nameArgument, sizeArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        if (!TryWord(e, sizeArgument, active.Document.State.StandardFontSize, SmallestSize, LargestSize, out int size))
        {
            return Operand.Of(ExcelError.Value);
        }

        // A font the System does not have gives #VALUE! (`Command Arguments`: FONT("Nowhere",10)); one left out keeps the
        // standard font (`Macro Sweep`: FONT(,10) is TRUE).
        int font = active.Document.State.StandardFont;
        if (nameArgument.IsGiven())
        {
            if (!e.TryText(e.ToValue(nameArgument), out string name, out _) || MacFont.FamilyNumber(name) is not { } named)
            {
                return Operand.Of(ExcelError.Value);
            }

            font = named;
        }

        if (!active.Document.State.SetStandardFont(font, size, active.Document.Fonts, Runner.Mac.ScreenWidth ?? MacFont.MacPlusScreenWidth))
        {
            return Operand.Missing;
        }

        // Its windows' row headings take the new digits' width, and the windows show the rows and columns that then fit
        // (`Window Commands`, P03 and P05).
        var document = active.Document;
        for (int i = 0; i < document.Windows.Count; i++)
        {
            var window = document.Windows[i];
            window.RowHeadingWidth = WindowPane.HeadingWidthFor(document.State.BoldDigitWidth, window.BottomRow);
            WindowPane.Refresh(window, document.State, Runner.ScreenRect(window), active: i == 0);
        }

        Refreeze(document);
        Runner.Changed.Add(document);
        return Operand.Of(true);
    }

    // DELETE.FORMAT(text): removes a number format the document added; the cells that had it become General, and those
    // with a later one keep theirs (`Format Commands`). A built-in format is not carried out, nor in Excel 1.00 one the
    // document lacks.
    private Operand DeleteFormat(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (textArgument, _) = arguments;
        if (active is null || !e.TryText(e.ToValue(textArgument), out string text, out _))
        {
            return Operand.Missing;
        }

        // No format, or empty text, removes nothing (`Macro Sweep`: DELETE.FORMAT() and DELETE.FORMAT("") are TRUE). Text
        // that is not a format gives #VALUE!, and so does a built-in format, or in Excel 1.00 any the document lacks;
        // Excel 1.5 gives TRUE for another it lacks and removes nothing (`Command Arguments`: DELETE.FORMAT(99) and
        // DELETE.FORMAT("a"); `Macro Sweep`: DELETE.FORMAT("0.00") in 1.00, DELETE.FORMAT(0) and DELETE.FORMAT("TRUE")
        // in 1.5).
        if (text.Length == 0)
        {
            return Operand.Of(true);
        }

        bool is15 = Runner.Version >= ExcelVersion.Excel150;
        if (!TryParseFormat(text, out var format))
        {
            return Operand.Of(ExcelError.Value);
        }

        var document = active.Document;
        int index = document.NumberFormats.FindIndex(f => f.Equals(format));
        if (index < 0)
        {
            return !is15 || IsBuiltIn(text) ? Operand.Of(ExcelError.Value) : Operand.Of(true);
        }

        int deleted = ExcelNumberFormat.BuiltIn.Count + index;
        document.NumberFormats.RemoveAt(index);
        foreach (var entry in document.Cells.NonEmptyCells)
        {
            var cell = entry.GetCell();
            if (cell.NumberFormat == deleted)
            {
                cell.NumberFormat = 0;
            }
            else if (cell.NumberFormat > deleted)
            {
                cell.NumberFormat--;
            }
        }

        Runner.Changed.Add(document);
        return Operand.Of(true);
    }

    // PASTE.SPECIAL(paste, operation): what COPY took, at the selection (CellEditing.PasteSpecial). A worksheet's
    // ignores a third argument, and a protected document gives #VALUE! (3e.02 in 1.00 and 1.5).
    private Operand PasteSpecial(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (partArgument, operationArgument) = arguments;
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null)
        {
            return Operand.Missing;
        }

        var part = PastePart.All;
        var operation = PasteOperation.None;
        if (partArgument.IsGiven() && !TryCode(e, partArgument, PastePart.All, PastePart.Formats, out part)
            || operationArgument.IsGiven() && !TryCode(e, operationArgument, PasteOperation.None, PasteOperation.Divide, out operation))
        {
            return Operand.Of(ExcelError.Value);
        }

        // With nothing copied it gives #VALUE! (`Reference Arguments`: PASTE.SPECIAL(1)).
        if (Runner.Clipboard is not var (source, range, _))
        {
            return Operand.Of(ExcelError.Value);
        }

        // After CUT it pastes as after COPY, the cut cells staying and still cut for a PASTE after it (`Series
        // Defaults`: PASTE.SPECIAL(3); `Array Editing` W01–W09).
        if (source != active.Document)
        {
            return Operand.Missing;
        }

        ref var arithmetic = ref e.Arithmetic;
        return Done(active, CellEditing.PasteSpecial(source, range, Runner.Selection[0], part, operation, Runner.Version, ref arithmetic));
    }

    // FORMULA.FILL(text): FORMULA's entry in every selected cell, an R1C1 formula's relative references from each.
    private Operand FormulaFill(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (valueArgument, _) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        if (!valueArgument.IsGiven())
        {
            return Operand.Of(true);
        }

        if (!TryEntryCells(e, arguments, active, out var target, out var ranges, out var refused))
        {
            return refused;
        }

        var document = target.Document;
        ReadOnlySpan<ExcelRange> cells = ranges ?? [.. Runner.Selection];
        if (ChangesPartOfShared(document, cells))
        {
            return Operand.Of(ExcelError.Value);
        }

        var value = EntryValue(e, valueArgument);
        foreach (var range in cells)
        {
            document.TakeIn(range);
            for (int row = range.FirstRow; row <= range.LastRow; row++)
            {
                for (int column = range.FirstColumn; column <= range.LastColumn; column++)
                {
                    var address = new ExcelCellAddress(row, column);
                    if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
                    {
                        if (R1C1Formula.TryParse(value.Text, address, document, addExternalDocuments: true, Runner.Version, Runner.Language) is not { } formula)
                        {
                            return Operand.Of(ExcelError.Value);
                        }

                        document.Cells[address].SetFormula(formula);
                        document.TakeInReferences(address);
                        Runner.GrowReferencedSheets(document, formula);
                    }
                    else if (value.Kind == ExcelValueKind.Text && value.Text!.Length == 0)
                    {
                        // Empty text empties the cells, as FORMULA("") does (`Macro Fuzz`: FORMULA.FILL("")).
                        document.Cells.Find(row, column)?.Clear();
                    }
                    else
                    {
                        Enter(document, document.Cells[address], value, e.Version, e.Language, e.LocalNow.Year);
                    }
                }
            }
        }

        Recalculate(target);
        return Operand.Of(true);
    }

    // FORMULA.ARRAY(text): an array formula over the selection's first range (from Excel 1.5 the cells the second
    // argument gives), its R1C1 references relative to the active cell; an array constant makes one too. Any other
    // constant is entered in each cell, as FORMULA.FILL enters it (`Macro Sweep`: FORMULA.ARRAY(5) is TRUE).
    private Operand FormulaArray(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (textArgument, _) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        if (!textArgument.IsGiven())
        {
            return Operand.Of(true);
        }

        if (!TryEntryCells(e, arguments, active, out var target, out var ranges, out var refused))
        {
            return refused;
        }

        var value = EntryValue(e, textArgument);
        if (value.Kind != ExcelValueKind.Text || !value.Text!.StartsWith('='))
        {
            return FormulaFill(e, arguments, active);
        }

        var range = ranges is null ? Runner.Selection[0] : ranges[0];
        var origin = ranges is null ? Runner.ActiveCell : new ExcelCellAddress(range.FirstRow, range.FirstColumn);
        if (!R1C1Formula.TryToA1(value.Text, origin, out string a1, out _, language: Runner.Language))
        {
            return Operand.Missing;
        }

        if (ChangesPartOfShared(target.Document, [range]))
        {
            return Operand.Of(ExcelError.Value);
        }

        try
        {
            target.Document.SetArrayFormula(range, a1, target.Version, Runner.Language);
            Runner.Entered(target.Document, range);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return Operand.Of(ExcelError.Value);
        }

        Recalculate(target);
        return Operand.Of(true);
    }

    // DATA.SERIES(rows or columns, type, date unit, step, stop): each row (or column) of the selection continued from
    // its first cell, adding the step (linear) or multiplying by it (growth), each value entered as typed, until one
    // would pass the stop (`Format Commands`: 1, 3, 5, 7, 9 and 2, 6, 18, 54 stopping before 162). A date series
    // (`Edge Commands`, `Open Commands`) steps in days, in weekdays, or in months or years counted from the first date,
    // each taking the first cell's number format and keeping its time of day. A first cell that is not a number is not
    // carried out.
    private Operand DataSeries(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (inArgument, typeArgument, unitArgument, stepArgument, stopArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        // A protected document gives #VALUE! (4b.07 in 1.00).
        if (active.Document.State.IsProtected)
        {
            return Operand.Of(ExcelError.Value);
        }

        // Left out, the direction is rows, the unit days and the step 1, whatever was used last; the type is dates when
        // the selection's first cell has a date format and otherwise linear (4b.07 in 1.00; `Series Defaults`: after
        // DATA.SERIES(2,2,1,2), DATA.SERIES() steps a row by 1).
        var start = Runner.Selection[0];
        bool dated = ExcelValueFormatter.IsDateFormat(active.Document.Cells.Find(start.FirstRow, start.FirstColumn)?.NumberFormat ?? 0, active.Document);
        var (unit, direction, type) = (DateUnit.Day, SeriesIn.Rows, dated ? SeriesType.Date : SeriesType.Linear);

        // A code out of range gives #VALUE!, each checked in turn (4b.07 in 1.00; `Command Arguments`: DATA.SERIES(99)).
        if (inArgument.IsGiven() && !TryCode(e, inArgument, SeriesIn.Rows, SeriesIn.Columns, out direction)
            || typeArgument.IsGiven() && !TryCode(e, typeArgument, SeriesType.Linear, SeriesType.Date, out type)
            || unitArgument.IsGiven() && !TryCode(e, unitArgument, DateUnit.Day, DateUnit.Year, out unit))
        {
            return Operand.Of(ExcelError.Value);
        }

        // A table cell in the selection, or an array formula not inside one of its rows, refuses the series with an
        // alert, the command still giving TRUE (`Array Editing` R12, R23); a whole one-row array is overwritten (R27).
        foreach (var area in Runner.Selection)
        {
            if (SharedFormulas.SplitsLines(active.Document, area, rows: true))
            {
                return Operand.Of(true);
            }
        }

        double step = 1;
        if (stepArgument.IsGiven() && !e.TryNumber(e.ToValue(stepArgument), out step, out _))
        {
            return Operand.Missing;
        }

        double? stop = null;
        if (stopArgument.IsGiven())
        {
            if (!e.TryNumber(e.ToValue(stopArgument), out double last, out _))
            {
                return Operand.Missing;
            }

            stop = last;
        }

        var document = active.Document;
        var range = Runner.Selection[0];
        bool down = direction == SeriesIn.Columns;
        int lines = down ? range.LastColumn - range.FirstColumn + 1 : range.LastRow - range.FirstRow + 1;
        int length = down ? range.LastRow - range.FirstRow + 1 : range.LastColumn - range.FirstColumn + 1;
        ref var arithmetic = ref e.Arithmetic;
        document.TakeIn(range);
        for (int line = 0; line < lines; line++)
        {
            int row = down ? range.FirstRow : range.FirstRow + line, column = down ? range.FirstColumn + line : range.FirstColumn;
            // A line whose first cell is not a number, blank or text, is left as it is (4b.0b in 1.00; `Edge Arguments`).
            if (active.GetCellValue(row, column) is not { Kind: ExcelValueKind.Number } first)
            {
                continue;
            }

            bool calendar = type == SeriesType.Date && unit != DateUnit.Day;

            int format = document.Cells.Find(row, column)?.NumberFormat ?? 0;
            for (int i = 1; i < length; i++)
            {
                var cell = document.Cells[down ? row + i : row, down ? column : column + i];

                // Each number comes from the first, not from the one before it, so rounding errors do not build up (4b.0b in
                // 1.00, `Precision Fill`: 1 on 0.4 twice is 1.8, not 1.7999999999999998).
                double value;
                if (!calendar)
                {
                    value = type == SeriesType.Growth
                        ? arithmetic.Multiply(first.Number, arithmetic.Power(step, i))
                        : arithmetic.Add(arithmetic.Multiply(i, step), first.Number);
                }
                else if (!TryNextDate(first.Number, unit, step, i, Runner.Version, out value))
                {
                    return Operand.Missing;
                }

                // One that overflows is #NUM!, and the series goes on.
                if (arithmetic.Failed)
                {
                    arithmetic = default;
                    cell.SetValue(ExcelValue.FromError(ExcelError.Number));
                    continue;
                }

                if (stop is { } last && (step >= 0 || type == SeriesType.Growth ? value > last : value < last))
                {
                    break;
                }

                cell.SetValue(value);
                if (type == SeriesType.Date)
                {
                    cell.NumberFormat = format;
                }
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // The i-th date of a series by weekdays, months or years, from the first: the step times i, rounded down (1.5: 1,
    // 3, 4, 6; −0.5: −1, −1, −2, −2), counted in weekdays (the days, and two more for each weekend passed: Saturday
    // 2/4/84 on one is Tuesday 2/7, Monday back one Friday), or added to the month or year, a day past the month's end
    // running on into the next (1/31/84 on one month is 3/2/84, back two 12/1/83; 2/29/84 on a year 3/1/85). The time
    // of day is kept (`Edge Commands`, `Open Commands`, `Last Commands`).
    private static bool TryNextDate(double first, DateUnit unit, double step, int i, ExcelVersion version, out double next)
    {
        next = first;
        double day = Math.Floor(first);
        double places = Math.Floor(i * step);
        if (places is < -MaxSeriesPlaces or > MaxSeriesPlaces)
        {
            return false;
        }

        int k = (int)places;
        if (unit == DateUnit.Weekday)
        {
            int weekday = (Weekday(day) + DaysPerWeek - Monday) % DaysPerWeek;
            next = first + k + WeekendDays * Math.Floor((weekday + k) / (double)Weekdays);
            return true;
        }

        if (!ExcelDates.TryParts(day, version, out var parts))
        {
            return false;
        }

        int months = k * (unit == DateUnit.Year ? MonthsPerYear : 1);
        int total = parts.Year * MonthsPerYear + parts.Month - 1 + months;
        int year = Math.DivRem(total, MonthsPerYear, out int month);
        if (month < 0)
        {
            year--;
            month += MonthsPerYear;
        }

        if (year is < FirstYear or > LastYear)
        {
            return false;
        }

        next = ExcelDates.Serial(year, month + 1, 1) + (parts.Day - 1) + (first - day);
        return true;
    }

    // The most places a date series steps: far past the last date Excel has.
    private const double MaxSeriesPlaces = 1 << 20;

    // Weeks, and the years DATA.SERIES can step to: those Excel's dates reach.
    private const int DaysPerWeek = 7, Weekdays = 5, WeekendDays = 2, MonthsPerYear = 12, FirstYear = 1904, LastYear = 2040;

    // The day of the week of a serial, 0 Sunday: day 0, 1 January 1904, was a Friday.
    private const int Monday = 1, FirstDayWeekday = 5;

    private static int Weekday(double serial) => (int)((Math.Floor(serial) + FirstDayWeekday) % DaysPerWeek);

    // CREATE.NAMES(top row, left column): names each column of the selection after the text in its top row, for the
    // cells below it, and each row after its left column's text, for the cells right of it; with both, the corner's
    // text names all the cells below and right of it (NameFromLabel: `Format Commands`: Alpha =$P$2, Gamma =$T$1;
    // `Open Commands`: Corner2 =$Q$7:$R$8, numbers in P1:P2 skipped). Excel 1.00 takes no bottom row or right column.
    private Operand CreateNames(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (topArgument, leftArgument) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        bool top = Logical(e, topArgument) ?? false, left = Logical(e, leftArgument) ?? false;
        var range = Runner.Selection[0];
        int firstRow = range.FirstRow + (top ? 1 : 0), firstColumn = range.FirstColumn + (left ? 1 : 0);
        if (firstRow > range.LastRow || firstColumn > range.LastColumn)
        {
            // Labels and nothing to name, as from one cell, give #VALUE! (`Command Arguments`: CREATE.NAMES(99) on H30).
            return Operand.Of(ExcelError.Value);
        }

        if (top && left && !NameFromLabel(active, range.FirstRow, range.FirstColumn, new CellArea(firstRow, range.LastRow, firstColumn, range.LastColumn)))
        {
            return Operand.Missing;
        }

        for (int column = firstColumn; top && column <= range.LastColumn; column++)
        {
            if (!NameFromLabel(active, range.FirstRow, column, new CellArea(firstRow, range.LastRow, column, column)))
            {
                return Operand.Missing;
            }
        }

        for (int row = firstRow; left && row <= range.LastRow; row++)
        {
            if (!NameFromLabel(active, row, range.FirstColumn, new CellArea(row, row, firstColumn, range.LastColumn)))
            {
                return Operand.Missing;
            }
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    // Defines the name a label cell holds as an area, its spaces made underscores (Total Sales is Total_Sales); a label
    // that is not text, or not a name (2nd, a-b, _ok, B2, R1C1, TRUE, ßeta, Âge), names nothing (`Last Commands`, `Goto
    // Commands`).
    private bool NameFromLabel(ExcelCalculator active, int row, int column, CellArea area)
    {
        if (active.GetCellValue(row, column) is not { Kind: ExcelValueKind.Text } label)
        {
            return true;
        }

        string text = label.Text!.Replace(' ', '_');
        if (!IsLabelName(text, Runner.Language))
        {
            return true;
        }

        var document = active.Document;
        var name = FindName(document, text);
        if (name is null)
        {
            name = new ExcelDefinedName(text);
            document.Names.Add(name);
        }

        try
        {
            name.SetDefinition("=" + Absolute(area), default, document);
            return true;
        }
        catch (ExcelFormulaSyntaxException)
        {
            return false;
        }
    }

    // Whether text is a name CREATE.NAMES makes: a letter (an accented one among them, Café, Élan, Œuvre), or in Excel
    // 1.5 an underscore, then letters, digits, periods and underscores, not reading as a reference or a logical value.
    internal static bool IsLabelName(string text, ExcelLanguage language, bool underscoreFirst = false)
    {
        if (text.Length == 0
            || !(char.IsAsciiLetter(text[0]) || NameKey.IsAccentedLetter(text[0]) || underscoreFirst && text[0] == '_')
            || language.TryParseBoolean(text, out _) || FormulaEvaluator.ReadsAsReference(text, language))
        {
            return false;
        }

        foreach (char c in text)
        {
            if (!char.IsAsciiLetterOrDigit(c) && !NameKey.IsAccentedLetter(c) && c is not ('.' or '_'))
            {
                return false;
            }
        }

        return true;
    }

    // The names SET.DATABASE and SET.CRITERIA define, which every new document has without a definition, in the
    // running release's language: the French 1.01 has Base_de_données and Critères, and no English names.
    private string DatabaseName => Runner.Language.DatabaseName;

    private string CriteriaName => Runner.Language.CriteriaName;

    // SET.DATABASE() and SET.CRITERIA(): define Database or Criteria as the selection's first range.
    private Operand DefineSelection(ExcelCalculator? active, string nameText)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        var range = Runner.Selection[0];
        if (!NameFromArea(active, nameText, new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn)))
        {
            return Operand.Missing;
        }

        Recalculate(active);
        return Operand.Of(true);
    }

    private bool NameFromArea(ExcelCalculator active, string nameText, CellArea area)
    {
        var document = active.Document;
        var name = FindName(document, nameText);
        if (name is null)
        {
            name = new ExcelDefinedName(nameText);
            document.Names.Add(name);
        }

        name.SetDefinition("=" + Absolute(area), default, document);
        return true;
    }

    // CALCULATION(type, iteration, maximum iterations, maximum change), PRECISION(full) and A1.R1C1(A1): Excel's own
    // settings, which every open document saves (`Format Commands`: a document opened after them saves them too); the
    // runner sets them on every document it has open.
    private Operand Settings(FormulaEvaluator e, FunctionNumber number, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (first, second, third, fourth) = arguments;
        if (active is null || arguments.Length == 0)
        {
            return Operand.Missing;
        }

        Action<ExcelSheetState>? apply = null;
        switch (number)
        {
            case FunctionNumber.Calculation:
            {
                // CALCULATION(1 automatic, 2 automatic except tables or 3 manual, iteration, maximum iterations, maximum
                // change) (27.07 in 1.00): the type a word from 1 to 3; with iteration on, given or kept, the count a word
                // from 1 to 32767 and the change a number not below 0, neither looked at with iteration off
                // (`Command Arguments`: CALCULATION(1,FALSE,0)). One out of range gives #VALUE!; a count that passes is
                // kept even when the change then fails.
                const int Automatic = 1, ExceptTables = 2, Manual = 3;
                var state = active.Document.State;
                int current = state.CalculationMode switch
                {
                    ExcelCalculationMode.Automatic => Automatic,
                    ExcelCalculationMode.AutomaticExceptTables => ExceptTables,
                    _ => Manual,
                };
                if (!TryWord(e, first, current, Automatic, Manual, out int type))
                {
                    return Operand.Of(ExcelError.Value);
                }

                var mode = type switch { Automatic => ExcelCalculationMode.Automatic, ExceptTables => ExcelCalculationMode.AutomaticExceptTables, _ => ExcelCalculationMode.Manual };
                bool iteration = Logical(e, second) ?? state.Iteration;
                int maxIterations = state.MaxIterations;
                double maxChange = state.MaxChange;
                if (iteration)
                {
                    if (!TryWord(e, third, maxIterations, 1, short.MaxValue, out maxIterations))
                    {
                        return Operand.Of(ExcelError.Value);
                    }

                    if (fourth.IsGiven() && (!e.TryNumber(e.ToValue(fourth), out maxChange, out _) || maxChange < 0))
                    {
                        int kept = maxIterations;
                        foreach (var document in Runner.OpenDocuments)
                        {
                            document.State.MaxIterations = (ushort)kept;
                            Runner.Changed.Add(document);
                        }

                        return Operand.Of(ExcelError.Value);
                    }
                }

                apply = state =>
                {
                    state.CalculationMode = mode;
                    state.Iteration = iteration;
                    state.MaxIterations = (ushort)maxIterations;
                    state.MaxChange = maxChange;
                };
                break;
            }

            case FunctionNumber.Precision or FunctionNumber.A1R1C1:
            {
                if (Logical(e, first) is not { } on)
                {
                    return Operand.Missing;
                }

                apply = number == FunctionNumber.Precision
                    ? state => state.FullPrecision = on
                    : state => state.ReferenceStyle = on ? ExcelReferenceStyle.A1 : ExcelReferenceStyle.R1C1;
                break;
            }
        }

        foreach (var document in Runner.OpenDocuments)
        {
            bool wasManual = document.State.CalculationMode == ExcelCalculationMode.Manual;
            bool wasFull = document.State.FullPrecision;
            apply!(document.State);
            Runner.Changed.Add(document);

            // PRECISION does something only when it changes the setting (07.1c in 1.00, `Precision Twice`). Turning
            // precision as displayed on rounds every number constant for good and recalculates every formula, even with
            // calculation manual (`Precision Grid`, `Recalculation` PM1); turning it off recalculates every formula unless
            // calculation is manual (`Precision Full Again`, `Recalculation` PUa).
            bool recalculateAll = document.State.FullPrecision != wasFull && (wasFull || !wasManual);
            if (recalculateAll)
            {
                document.RoundConstants(Runner.Language);
            }

            // A1.R1C1 recalculates nothing and CALCULATION only the formulas waiting (`Recalculation` F2a, F3a, PZa), such
            // as those a circular reference left, which it iterates once it turns iteration on (`Loop Off On`). Leaving
            // manual calculation with a change made meanwhile recalculates every formula, the change's dependents and the
            // rest (PWa).
            bool leavesManual = wasManual && document.State.CalculationMode != ExcelCalculationMode.Manual && Runner.HasChanges(document);
            if ((recalculateAll || leavesManual) && document.Kind != ExcelDocumentKind.MacroSheet)
            {
                Runner.RecalculateAll(document);
                Runner.RecalculateChanges(Runner.CalculatorFor(document));
            }
            else if (number == FunctionNumber.Calculation && document.State.CalculationMode != ExcelCalculationMode.Manual
                && document.Kind != ExcelDocumentKind.MacroSheet)
            {
                Runner.CalculatorFor(document).Recalculate(changed: [], kept: null);
            }
        }

        return Operand.Of(true);
    }

    // DISPLAY(formulas, gridlines, headings): the active window's, one left out unchanged; the window then shows the
    // rows and columns that fit without headings or with formulas' double columns (`Window Commands`, P01, P08). Excel
    // 1.5 (0d.1f) reads the gridlines and headings as numbers, so text such as "TRUE" gives #VALUE!; it checks a
    // fourth argument is a number and then ignores it, and takes a fifth as the gridline colour, 0 automatic and 1 to 8
    // the colours (`Macro Sweep`).
    private Operand Display(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        const int AutomaticColor = 0, LastColor = 8;
        var (formulasArgument, gridlinesArgument, headingsArgument, ignoredArgument, colorArgument) = arguments;
        bool is15 = e.Version >= ExcelVersion.Excel150;
        if (active is null || active.Document.Windows.Count == 0 || arguments.Length == 0 || arguments.Length > (is15 ? 5 : 3))
        {
            return Operand.Missing;
        }

        bool? gridlines = Logical(e, gridlinesArgument), headings = Logical(e, headingsArgument);
        if (is15 && (IsLogicalText(e, gridlinesArgument) || IsLogicalText(e, headingsArgument) || IsLogicalText(e, ignoredArgument)))
        {
            return Operand.Of(ExcelError.Value);
        }

        int color = AutomaticColor;
        if (is15 && colorArgument.IsGiven() && !TryWord(e, colorArgument, AutomaticColor, AutomaticColor, LastColor, out color))
        {
            return Operand.Of(ExcelError.Value);
        }

        var window = active.Document.Windows[0];
        window.DisplayFormulas = Logical(e, formulasArgument) ?? window.DisplayFormulas;
        window.DisplayGridlines = gridlines ?? window.DisplayGridlines;
        window.DisplayHeadings = headings ?? window.DisplayHeadings;
        if (is15 && colorArgument.IsGiven())
        {
            window.GridlineColor = color == AutomaticColor ? null : (ExcelColor)(color - 1);
        }
        WindowPane.Refresh(window, active.Document.State, Runner.ScreenRect(window));
        Refreeze(active.Document);
        Runner.Changed.Add(active.Document);
        return Operand.Of(true);
    }

    // Whether an argument is text that reads as a logical value but not as a number ("TRUE"), which Excel 1.5 refuses
    // where it reads a number.
    private static bool IsLogicalText(FormulaEvaluator e, in Operand argument)
        => argument.IsGiven() && e.ToValue(argument) is { Kind: ExcelValueKind.Text } value
            && e.Language.TryParseBoolean(value.Text!, out _)
            && !ExcelNumberText.TryParse(value.Text!, e.Version, e.Language.International, e.LocalNow.Year, out _, out _);

    // PROTECT.DOCUMENT(protect): protects the active document's contents, with no password, or takes the protection
    // off.
    private Operand ProtectDocument(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (protectArgument, _) = arguments;
        if (active is null || Logical(e, protectArgument) is not { } protect)
        {
            return Operand.Missing;
        }

        active.Document.State.IsProtected = protect;
        active.Document.State.PasswordHash = 0;
        Runner.Changed.Add(active.Document);
        return Operand.Of(true);
    }

    // A code from first to last, taken as a word, as an enum.
    private static bool TryCode<T>(FormulaEvaluator e, in Operand argument, T first, T last, out T code) where T : struct, Enum
    {
        code = first;
        if (!TryCode(e, argument, Convert.ToInt32(first), Convert.ToInt32(last), out int number))
        {
            return false;
        }

        code = (T)Enum.ToObject(typeof(T), number);
        return true;
    }

    // A code from first to last, given and taken as a word (15.0b in 1.00): 1.5 is 1, and 0.5 is out of range.
    private static bool TryCode(FormulaEvaluator e, in Operand argument, int first, int last, out int code)
    {
        code = 0;
        return argument.IsGiven() && TryWord(e, argument, first, first, last, out code);
    }

    // FORMAT.NUMBER(format text): the selection's cells take the format, found or added. Text the release does not take
    // as a format gives #VALUE! (`Command Arguments`: FORMAT.NUMBER(99) in 1.00; Excel 1.5 takes 99 as a format).
    private Operand FormatNumber(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        // With no argument the dialog's own choice, the selection's format, is taken, which changes nothing
        // (`Macro Sweep`: FORMAT.NUMBER() is TRUE).
        if (active is not null && arguments.Length == 0)
        {
            return Operand.Of(true);
        }

        if (active is null || !e.TryText(e.ToValue(arguments[0]), out string text, out _))
        {
            return Operand.Missing;
        }

        if (!TryParseFormat(text, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (FormatIndex(active.Document, text) is not { } index)
        {
            return Operand.Missing;
        }

        // With precision as displayed the new format rounds a number constant for good and has a formula worked out again
        // (07.23 in 1.00, `Precision Format`).
        var document = active.Document;
        bool rounds = document.RoundsToDisplayed;
        foreach (var cell in SelectedCells(document))
        {
            if (cell.NumberFormat == index)
            {
                continue;
            }

            cell.NumberFormat = index;
            if (!rounds)
            {
                continue;
            }

            if (cell.Formula is not null)
            {
                Runner.Entered(document, cell.GridAddress);
            }
            else
            {
                document.RoundConstant(cell, Runner.Language);
            }
        }

        if (rounds)
        {
            Recalculate(active);
        }

        return Operand.Of(true);
    }

    // Format text as the running release's Format Number compiles it, or false when it refuses the text.
    // Whether format text is one of the built-in formats, compared as the release compiles both.
    private bool IsBuiltIn(string text)
    {
        if (!TryParseFormat(text, out var format))
        {
            return false;
        }

        foreach (var builtIn in Runner.Language.BuiltInFormats)
        {
            if (TryParseFormat(builtIn.ToText(Runner.Version, Runner.Language), out var compiled) && compiled.Equals(format))
            {
                return true;
            }
        }

        return false;
    }

    private bool TryParseFormat(string text, out ExcelNumberFormat format)
    {
        try
        {
            format = ExcelNumberFormat.Parse(text, Runner.Version, Runner.Language);
            return true;
        }
        catch (FormatException)
        {
            format = default!;
            return false;
        }
    }

    // The index of a number format: a built-in one, one the document has, or a new one added to it; null when the
    // document can hold no more.
    private int? FormatIndex(ExcelDocument document, string text) => document.FindOrAddNumberFormat(text, Runner.Version, Runner.Language, Runner.Language);
}
