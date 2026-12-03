namespace MacExcelReader;

/// <summary>
/// The pane of a sheet's window that scrolling moves, and what scrolling it does to the window's record (spec §13;
/// docs/Calculation.md, "Window commands"). The upper-left pane of a window, split or not, shows from the heading row
/// to the horizontal split, or to the horizontal scroll bar without one, and from the row headings to the vertical
/// split or scroll bar, as GET.WINDOW reads them. With frozen panes the lower-right one scrolls, from a pixel past each
/// freeze line to the scroll bars, and never shows the frozen rows or columns.
/// </summary>
internal readonly struct WindowPane
{
    // The panes, as spec §13 numbers them: bit 0 right, bit 1 lower, so the pane beside one differs in bit 0 and the
    // pane above or below it in bit 1.
    private const int UpperLeftPane = 0, LowerRightPane = 3, RowPartner = 1, ColumnPartner = 2;

    // The 8-byte pattern's phases (spec §13), and the longest scroll that moves a phase by its distance.
    private const int PatternPhases = 8, MaxScrollPixels = short.MaxValue;

    // What a scroll longer than MaxScrollPixels adds to a phase, whichever way it goes (`Window Commands`).
    private const int LongScrollPhase = 7;

    // A row heading holds at least this many digits of the font's bold width, and has this much room besides them: a
    // pixel and two margins of two (17.16 in 1.00).
    private const int MinHeadingDigits = 3, HeadingMargin = 5;

    private readonly ExcelWindow _window;
    private readonly ExcelSheetState _state;

    private WindowPane(ExcelWindow window, ExcelSheetState state, bool frozen, WindowRect screen, bool active)
    {
        _window = window;
        _state = state;
        Frozen = frozen;
        Active = active;
        RowHeight = state.CachedRowHeight;
        int height = screen.Height, width = screen.Width;

        // A window behind the front one shows no scroll bars, so it shows more of its cells (`Window Commands`: W's first
        // window showed 21 rows behind its second, 19 in front; `Three Windows`).
        int scrollBar = active ? WindowGeometry.ScrollBar : 0;
        int pixels;
        if (frozen)
        {
            pixels = height - scrollBar - window.HorizontalSplit;
            CellsLeft = window.VerticalSplit + WindowGeometry.Frame;
            RightEdge = width - scrollBar;
            (Top, Left) = (window.TopRowLowerPanes, window.LeftColumnRightPanes);
            (FirstRow, FirstColumn) = (window.BottomRow + 1, window.RightColumn + 1);
            ShownRows = (pixels + RowHeight - 1) / RowHeight;
        }
        else
        {
            // The rows end at the split or the scroll bar's top line; a row whose top line alone shows there does not
            // count as shown, but its last pixel row may fall on that line and the row still counts as whole.
            int bottomEdge = window.HorizontalSplit != 0 ? window.HorizontalSplit : height - scrollBar;
            pixels = bottomEdge - (window.DisplayHeadings ? RowHeight : 0) + WindowGeometry.Frame;
            CellsLeft = window.DisplayHeadings ? window.RowHeadingWidth : 0;
            RightEdge = window.VerticalSplit != 0 ? window.VerticalSplit : width - scrollBar;
            (Top, Left) = (window.TopRow, window.LeftColumn);
            ShownRows = (pixels - WindowGeometry.Frame + RowHeight - 1) / RowHeight;
        }

        WholeRows = pixels / RowHeight;
    }

    /// <summary>
    /// Gets the window's scrolling pane, as the window shows on the screen (its own rectangle, or the one FULL zoomed it
    /// to) and in front or behind; false for a pane Excel's experiments have not scrolled.
    /// </summary>
    public static bool TryGet(ExcelWindow window, ExcelSheetState state, out WindowPane pane, WindowRect? screen = null, bool active = true)
    {
        bool frozen = window.PanesFrozen;
        if (state.CachedRowHeight == 0 || (frozen ? window.ActivePane != LowerRightPane || window.HorizontalSplit == 0 || window.VerticalSplit == 0 : window.ActivePane != UpperLeftPane))
        {
            pane = default;
            return false;
        }

        pane = new WindowPane(window, state, frozen, screen ?? WindowRect.Of(window), active);
        return pane.WholeRows > 0;
    }

    /// <summary>
    /// Works out again the rows and columns a window of one pane shows, after its size or place on the screen changed or
    /// it came to the front or went behind.
    /// </summary>
    public static void Refresh(ExcelWindow window, ExcelSheetState state, WindowRect? screen = null, bool active = true)
    {
        if (TryGet(window, state, out var pane, screen, active) && pane.Whole)
        {
            pane.Show(pane.Top, pane.Left);
        }
    }

    public bool Active { get; }

    /// <summary>Gets whether the window is neither split nor frozen: one pane, the whole window.</summary>
    public bool Whole => !Frozen && _window.HorizontalSplit == 0 && _window.VerticalSplit == 0;

    public bool Frozen { get; }

    public int RowHeight { get; }

    /// <summary>Gets the pixel at which the pane's cells start, past the row headings.</summary>
    public int CellsLeft { get; }

    /// <summary>Gets the last pixel a whole column may reach.</summary>
    public int RightEdge { get; }

    /// <summary>Gets the rows the pane shows whole, and those it shows at all.</summary>
    public int WholeRows { get; }

    public int ShownRows { get; }

    /// <summary>Gets the row and column the pane starts at.</summary>
    public int Top { get; }

    public int Left { get; }

    /// <summary>Gets the first row and column the pane can show: past the frozen ones.</summary>
    public int FirstRow { get; }

    public int FirstColumn { get; }

    /// <summary>Gets the last column the pane shows whole.</summary>
    public int LastWholeColumn => Frozen ? _window.LastWholeColumnRightPanes : _window.LastWholeColumn;

    /// <summary>Gets the widths of columns first to last together; 0 for none.</summary>
    public int Widths(int first, int last)
    {
        int total = 0;
        for (int column = first; column <= last; column++)
        {
            total += ColumnWidth(column);
        }

        return total;
    }

    /// <summary>
    /// Scrolls the pane to start at a row and column, working out the rows and columns it then shows. Scrolling right or
    /// up moves a phase on by its pixels, down or left back, modulo 8, but a scroll longer than 32,767 pixels adds 7
    /// whichever way: the active pane's by both, the one sharing its rows by the rows and the one sharing its columns by
    /// the columns. In a window of one pane the row headings widen or narrow to the digits of the last row shown.
    /// </summary>
    public void Show(int top, int left)
    {
        var window = _window;
        int across = Distance(left >= Left ? Widths(Left, left - 1) : -Widths(left, Left - 1));
        int up = Distance((Top - top) * RowHeight);
        int pane = window.ActivePane;
        MovePhase(pane, across + up);
        MovePhase(pane ^ RowPartner, up);
        MovePhase(pane ^ ColumnPartner, across);

        int bottom = Math.Min(top + ShownRows - 1, ExcelCellGrid.MaxRows - 1);
        int cellsLeft = CellsLeftFor(bottom);
        if (Whole && window.DisplayHeadings)
        {
            window.RowHeadingWidth = (byte)cellsLeft;
        }

        int x = cellsLeft, column = left, right = left;
        while (column < ExcelCellGrid.MaxColumns && x <= RightEdge)
        {
            right = column;
            x += ColumnWidth(column);
            column++;
        }

        int whole = LastWholeFrom(left, cellsLeft);
        if (Frozen)
        {
            (window.TopRowLowerPanes, window.BottomRowLowerPanes) = ((ushort)top, (ushort)bottom);
            (window.LeftColumnRightPanes, window.RightColumnRightPanes, window.LastWholeColumnRightPanes) = ((byte)left, (byte)right, (ushort)whole);
        }
        else
        {
            (window.TopRow, window.BottomRow) = ((ushort)top, (ushort)bottom);
            (window.LeftColumn, window.RightColumn, window.LastWholeColumn) = ((byte)left, (byte)right, (ushort)whole);
        }
    }

    /// <summary>
    /// Gets where SELECT and SHOW.ACTIVE.CELL scroll a window of one pane to bring a cell into view (docs/Calculation.md,
    /// "Window commands"): a row out of view comes a quarter of the rows shown whole below the top, and a column out of
    /// view comes after the columns before it that fill no more than a quarter of the pane, and fewer if it would not
    /// then show whole. A row or column in view stays where it is.
    /// </summary>
    public (int Top, int Left) Reveal(int row, int column)
    {
        int top = Top, left = Left;
        if (row < top || row >= top + WholeRows)
        {
            top = Math.Max(row - WholeRows / 4, 0);
        }

        // Excel works out the headings for the row after the last whole one.
        int cellsLeft = CellsLeftFor(top + WholeRows);
        if (column >= left && column <= LastWholeFrom(left, cellsLeft))
        {
            return (top, left);
        }

        int room = RightEdge - cellsLeft, quarter = (room + 2) / 4, width = ColumnWidth(column), before = 0;
        left = column;
        while (left > 0)
        {
            before += ColumnWidth(left - 1);
            if (before + width >= room || before > quarter)
            {
                break;
            }

            left--;
        }

        return (top, left);
    }

    // The pixel the cells start at with a row the last showing: past row headings as wide as its number needs.
    private int CellsLeftFor(int lastRow)
        => Whole && _window.DisplayHeadings ? HeadingWidth(_window.RowHeadingWidth, _window.BottomRow, lastRow) : CellsLeft;

    // The last column that shows whole from a left column, with the cells starting at a pixel.
    private int LastWholeFrom(int left, int cellsLeft)
    {
        int x = cellsLeft, whole = left;
        for (int column = left; column < ExcelCellGrid.MaxColumns && x <= RightEdge; column++)
        {
            int columnWidth = ColumnWidth(column);
            if (x + columnWidth - 1 <= RightEdge)
            {
                whole = column;
            }

            x += columnWidth;
        }

        return whole;
    }

    // A column's width as the window shows it: twice the sheet's with formulas shown (spec §13).
    private int ColumnWidth(int column) => _window.DisplayFormulas ? 2 * _state.GetColumnWidth(column) : _state.GetColumnWidth(column);

    // A scroll's pixels as a phase moves by them.
    private static int Distance(int pixels) => Math.Abs(pixels) > MaxScrollPixels ? LongScrollPhase : pixels;

    private void MovePhase(int pane, int pixels)
        => _window.SetPatternPhase(pane, ((_window.GetPatternPhase(pane) + pixels) % PatternPhases + PatternPhases) % PatternPhases);

    /// <summary>
    /// The row headings' width for a new last row: as wide as before for as many digits, else the digits' width, worked
    /// out from the old width, times the new count.
    /// </summary>
    public static byte HeadingWidth(byte width, int oldBottom, int newBottom)
    {
        int oldDigits = HeadingDigits(oldBottom), newDigits = HeadingDigits(newBottom);
        if (oldDigits == newDigits || width <= HeadingMargin)
        {
            return width;
        }

        int digitWidth = (width - HeadingMargin) / oldDigits;
        return (byte)Math.Min(newDigits * digitWidth + HeadingMargin, byte.MaxValue);
    }

    /// <summary>The row headings' width for a last row in a font whose bold digits are this wide.</summary>
    public static byte HeadingWidthFor(int digitWidth, int lastRow)
        => (byte)Math.Min(HeadingDigits(lastRow) * digitWidth + HeadingMargin, byte.MaxValue);

    // The digits of the last row's number, at least three.
    private static int HeadingDigits(int lastRow) => lastRow < 999 ? MinHeadingDigits : lastRow < 9999 ? MinHeadingDigits + 1 : MinHeadingDigits + 2;
}
