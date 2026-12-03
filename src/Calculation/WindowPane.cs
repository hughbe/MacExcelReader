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

    // A row heading holds at least this many digits, and has this much room besides them **(inferred)** from Geneva
    // 10's 29, 37 and 45 pixels, Geneva 11's and 12's 32 and New York 10's and Monaco 9's 26.
    private const int MinHeadingDigits = 3, HeadingMargin = 5;

    private readonly ExcelWindow _window;
    private readonly ExcelSheetState _state;

    private WindowPane(ExcelWindow window, ExcelSheetState state, bool frozen)
    {
        _window = window;
        _state = state;
        Frozen = frozen;
        RowHeight = state.CachedRowHeight;
        int height = window.Bottom - window.Top, width = window.Right - window.Left;
        int pixels;
        if (frozen)
        {
            pixels = height - WindowGeometry.ScrollBar - window.HorizontalSplit;
            CellsLeft = window.VerticalSplit + WindowGeometry.Frame;
            RightEdge = width - WindowGeometry.ScrollBar;
            (Top, Left) = (window.TopRowLowerPanes, window.LeftColumnRightPanes);
            (FirstRow, FirstColumn) = (window.BottomRow + 1, window.RightColumn + 1);
        }
        else
        {
            int bottomEdge = window.HorizontalSplit != 0 ? window.HorizontalSplit : height - WindowGeometry.ScrollBar;
            pixels = bottomEdge - (window.DisplayHeadings ? RowHeight : 0) + WindowGeometry.Frame;
            CellsLeft = window.DisplayHeadings ? window.RowHeadingWidth : 0;
            RightEdge = window.VerticalSplit != 0 ? window.VerticalSplit : width - WindowGeometry.ScrollBar;
            (Top, Left) = (window.TopRow, window.LeftColumn);
        }

        WholeRows = pixels / RowHeight;
        ShownRows = (pixels + RowHeight - 1) / RowHeight;
    }

    /// <summary>Gets the window's scrolling pane; false for a pane Excel's experiments have not scrolled.</summary>
    public static bool TryGet(ExcelWindow window, ExcelSheetState state, out WindowPane pane)
    {
        bool frozen = window.PanesFrozen;
        if (state.CachedRowHeight == 0 || (frozen ? window.ActivePane != LowerRightPane || window.HorizontalSplit == 0 || window.VerticalSplit == 0 : window.ActivePane != UpperLeftPane))
        {
            pane = default;
            return false;
        }

        pane = new WindowPane(window, state, frozen);
        return pane.WholeRows > 0;
    }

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
            total += _state.GetColumnWidth(column);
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
        int cellsLeft = CellsLeft;
        if (Whole && window.DisplayHeadings)
        {
            cellsLeft = window.RowHeadingWidth = HeadingWidth(window.RowHeadingWidth, window.BottomRow, bottom);
        }

        int x = cellsLeft, column = left, right = left, whole = left;
        while (column < ExcelCellGrid.MaxColumns && x <= RightEdge)
        {
            int columnWidth = _state.GetColumnWidth(column);
            if (x + columnWidth - 1 <= RightEdge)
            {
                whole = column;
            }

            right = column;
            x += columnWidth;
            column++;
        }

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

    // A scroll's pixels as a phase moves by them.
    private static int Distance(int pixels) => Math.Abs(pixels) > MaxScrollPixels ? LongScrollPhase : pixels;

    private void MovePhase(int pane, int pixels)
        => _window.SetPatternPhase(pane, ((_window.GetPatternPhase(pane) + pixels) % PatternPhases + PatternPhases) % PatternPhases);

    // The row headings' width for a new last row: as wide as before for as many digits, else the digits' width, worked
    // out from the old width, times the new count.
    private static byte HeadingWidth(byte width, int oldBottom, int newBottom)
    {
        int oldDigits = HeadingDigits(oldBottom), newDigits = HeadingDigits(newBottom);
        if (oldDigits == newDigits || width <= HeadingMargin)
        {
            return width;
        }

        int digitWidth = (width - HeadingMargin) / oldDigits;
        return (byte)Math.Min(newDigits * digitWidth + HeadingMargin, byte.MaxValue);
    }

    // The digits of the last row's number, at least three.
    private static int HeadingDigits(int lastRow) => lastRow < 999 ? MinHeadingDigits : lastRow < 9999 ? MinHeadingDigits + 1 : MinHeadingDigits + 2;
}
