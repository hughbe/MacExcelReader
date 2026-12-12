namespace MacExcelReader;

/// <summary>
/// The active pane of a sheet's window, which scrolling moves, and what scrolling does to the window's record (spec §13;
/// docs/Calculation.md, "Window commands"). A window's panes, split or not, are rectangles of its contents less the scroll
/// bars (09.00 in 1.00): an upper pane runs from the top to the horizontal split, a lower one from 4 pixels past it to the
/// bottom, a left pane from the left to the vertical split and a right one from 4 pixels past it to the right, as
/// GET.WINDOW reads them. The heading row shows in the upper panes and the row headings in the left ones. With frozen
/// panes (Excel 1.5) the lower-right one scrolls, from a pixel past each freeze line, and never shows the frozen rows or
/// columns.
/// </summary>
internal readonly struct WindowPane
{
    // The panes, as spec §13 numbers them: bit 0 right, bit 1 lower, so the pane beside one differs in bit 0 and the
    // pane above or below it in bit 1.
    private const int UpperLeftPane = 0, LowerLeftPane = 2, LowerRightPane = 3, RowPartner = 1, ColumnPartner = 2;

    // The 8-byte pattern's phases (spec §13), and the longest scroll that moves a phase by its distance.
    private const int PatternPhases = 8, MaxScrollPixels = short.MaxValue;

    // What a scroll longer than MaxScrollPixels adds to a phase, whichever way it goes (`Window Commands`).
    private const int LongScrollPhase = 7;

    // A row heading holds at least this many digits of the font's bold width, and has this much room besides them: a
    // pixel and two margins of two (17.16 in 1.00).
    private const int MinHeadingDigits = 3, HeadingMargin = 5;

    // A last column whole but for this many pixels still counts as whole (18.00 in 1.00).
    private const int WholeOverrun = 2;

    // A frozen pane's line: the lower and right panes start a pixel past it (09.02 in 1.5).
    private const int FrozenLine = 1;

    private readonly ExcelWindow _window;
    private readonly ExcelSheetState _state;
    private readonly WindowRect _screen;

    private WindowPane(ExcelWindow window, ExcelSheetState state, bool frozen, WindowRect screen, bool active)
    {
        _window = window;
        _state = state;
        _screen = screen;
        Frozen = frozen;
        Active = active;
        RowHeight = state.CachedRowHeight;
        int pane = window.ActivePane;
        if (frozen)
        {
            // A window behind the front one shows no scroll bars, so it shows more of its cells (`Window Commands`: W's
            // first window showed 21 rows behind its second, 19 in front; `Three Windows`).
            int scrollBar = active ? WindowGeometry.ScrollBar : 0;
            int pixels = screen.Height - scrollBar - window.HorizontalSplit;
            CellsLeft = window.VerticalSplit + WindowGeometry.Frame;
            RightEdge = screen.Width - scrollBar;
            (Top, Left) = (window.TopRowLowerPanes, window.LeftColumnRightPanes);
            (FirstRow, FirstColumn) = (window.BottomRow + 1, window.RightColumn + 1);
            ShownRows = (pixels + RowHeight - 1) / RowHeight;
            WholeRows = PageRows = pixels / RowHeight;
            return;
        }

        var (top, bottom, left, right) = Edges(window, pane, screen, active);
        Lower = IsLower(pane);
        Right = IsRight(pane);
        RowHeadings = window.DisplayHeadings && !Right;
        PaneLeft = left;
        CellsLeft = left + (RowHeadings ? window.RowHeadingWidth : 0);
        RightEdge = right;
        (Top, Left) = (Lower ? window.TopRowLowerPanes : window.TopRow, Right ? window.LeftColumnRightPanes : window.LeftColumn);

        // The rows a scroll brings into view whole (1e.10 in 1.00), and those a page moves by (18.04): the same but for
        // a last row whose bottom line alone does not show, which only the first counts.
        bool headingRow = window.DisplayHeadings && !Lower;
        int height = bottom - top;
        WholeRows = (height - (headingRow ? RowHeight : 0) + WindowGeometry.Frame) / RowHeight;
        PageRows = (height - (headingRow ? RowHeight - WindowGeometry.Frame : 0)) / RowHeight;
        ShownRows = RowsShown(height, headingRow, RowHeight);
    }

    /// <summary>
    /// Gets the window's active pane, as the window shows on the screen (its own rectangle, or the one FULL zoomed it to)
    /// and in front or behind; false for a pane its splits do not make. A pane too small to show a whole row is still
    /// scrolled by lines (`Macro Fuzz`: VLINE(3) in a window SIZE(5,5) made).
    /// </summary>
    public static bool TryGet(ExcelWindow window, ExcelSheetState state, out WindowPane pane, WindowRect? screen = null, bool active = true)
    {
        // Panes frozen at one split scroll as the split's unfrozen pane does, its rows or columns shared with the frozen
        // one (`Freeze Across` and `Freeze Down`, `Macro Probes`).
        bool frozen = window.PanesFrozen && window.HorizontalSplit != 0 && window.VerticalSplit != 0;
        int index = window.ActivePane;
        bool exists = frozen
            ? index == LowerRightPane
            : index <= LowerRightPane && (!IsLower(index) || window.HorizontalSplit != 0) && (!IsRight(index) || window.VerticalSplit != 0);
        if (state.CachedRowHeight == 0 || !exists)
        {
            pane = default;
            return false;
        }

        pane = new WindowPane(window, state, frozen, screen ?? WindowRect.Of(window), active);
        return true;
    }

    /// <summary>
    /// Works out again the rows and columns a window's panes show, after its size or place on the screen changed or it
    /// came to the front or went behind (18.00 in 1.00 and 1.5): each upper and lower pane's last row, the row headings
    /// as wide as the largest of them needs, then each left and right pane's last column and last column shown whole.
    /// A pane a hidden split would make keeps what it had.
    /// </summary>
    public static void Refresh(ExcelWindow window, ExcelSheetState state, WindowRect? screen = null, bool active = true)
    {
        if (state.CachedRowHeight != 0)
        {
            Recount(window, state, screen ?? WindowRect.Of(window), active);
        }
    }

    public bool Active { get; }

    public bool Frozen { get; }

    /// <summary>Gets whether the pane is a lower or a right one of a split window.</summary>
    public bool Lower { get; }

    public bool Right { get; }

    /// <summary>Gets whether the pane shows the row headings: a left pane, with headings displayed.</summary>
    public bool RowHeadings { get; }

    public int RowHeight { get; }

    /// <summary>Gets the pixel at which the pane starts, and that at which its cells start, past the row headings.</summary>
    public int PaneLeft { get; }

    public int CellsLeft { get; }

    /// <summary>Gets the last pixel a whole column may reach.</summary>
    public int RightEdge { get; }

    /// <summary>Gets the rows the pane shows whole, those a page scrolls by, and those it shows at all.</summary>
    public int WholeRows { get; }

    public int PageRows { get; }

    public int ShownRows { get; }

    /// <summary>Gets the row and column the pane starts at.</summary>
    public int Top { get; }

    public int Left { get; }

    /// <summary>Gets the first row and column the pane can show: past the frozen ones.</summary>
    public int FirstRow { get; }

    public int FirstColumn { get; }

    /// <summary>Gets the last column the pane shows whole: one before its left column when that is cut off.</summary>
    public int LastWholeColumn => (short)(Frozen || Right ? _window.LastWholeColumnRightPanes : _window.LastWholeColumn);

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
    /// Scrolls the pane to start at a row and column, working out again the rows and columns every pane then shows.
    /// Scrolling right or up moves a phase on by its pixels, down or left back, modulo 8, but a scroll longer than 32,767
    /// pixels adds 7 whichever way: the active pane's by both, the one sharing its rows by the rows and the one sharing its
    /// columns by the columns (18.01 in 1.00).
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
        if (!Frozen)
        {
            if (Lower)
            {
                window.TopRowLowerPanes = (ushort)top;
            }
            else
            {
                window.TopRow = (ushort)top;
            }

            if (Right)
            {
                window.LeftColumnRightPanes = (byte)left;
            }
            else
            {
                window.LeftColumn = (byte)left;
            }

            Recount(window, _state, _screen, Active);
            return;
        }

        int bottom = Math.Min(top + ShownRows - 1, ExcelCellGrid.MaxRows - 1);
        int x = CellsLeft, column = left, right = left;
        while (column < ExcelCellGrid.MaxColumns && x <= RightEdge)
        {
            right = column;
            x += ColumnWidth(column);
            column++;
        }

        (window.TopRowLowerPanes, window.BottomRowLowerPanes) = ((ushort)top, (ushort)bottom);
        (window.LeftColumnRightPanes, window.RightColumnRightPanes, window.LastWholeColumnRightPanes) = ((byte)left, (byte)right, (ushort)LastWholeFrom(left, CellsLeft));
    }

    /// <summary>
    /// Gets where SELECT and SHOW.ACTIVE.CELL scroll the pane to bring a cell into view (1e.10 in 1.00, docs/Calculation.md,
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

    /// <summary>
    /// Gets the top row that brings a row into view at the nearer edge: the top when above it, the last whole row when
    /// below; a row in view leaves the top as it is.
    /// </summary>
    public int RowToEdge(int top, int row) => row < top ? row : row >= top + WholeRows ? row - WholeRows + 1 : top;

    /// <summary>
    /// Gets the left column that brings a column into view at the nearer edge: the left when left of it, else as few
    /// columns before it as still show it whole; a column shown whole leaves the left as it is.
    /// </summary>
    public int ColumnToEdge(int left, int column)
    {
        if (column < left)
        {
            return column;
        }

        if (CellsLeft + Widths(left, column) - 1 <= RightEdge)
        {
            return left;
        }

        left = column;
        while (left > FirstColumn && CellsLeft + Widths(left - 1, column) - 1 <= RightEdge)
        {
            left--;
        }

        return left;
    }

    // The pixel the cells start at with a row the last showing: past row headings as wide as its number needs.
    private int CellsLeftFor(int lastRow) => Frozen ? CellsLeft : PaneLeft + (RowHeadings ? HeadingWidthFor(_state.BoldDigitWidth, lastRow) : 0);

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
    private int ColumnWidth(int column) => ColumnWidth(_window, _state, column);

    private static int ColumnWidth(ExcelWindow window, ExcelSheetState state, int column)
        => window.DisplayFormulas ? 2 * state.GetColumnWidth(column) : state.GetColumnWidth(column);

    // A scroll's pixels as a phase moves by them.
    private static int Distance(int pixels) => Math.Abs(pixels) > MaxScrollPixels ? LongScrollPhase : pixels;

    private void MovePhase(int pane, int pixels)
        => _window.SetPatternPhase(pane, ((_window.GetPatternPhase(pane) + pixels) % PatternPhases + PatternPhases) % PatternPhases);

    private static bool IsLower(int pane) => (pane & ColumnPartner) != 0;

    private static bool IsRight(int pane) => (pane & RowPartner) != 0;

    // A pane's top, bottom, left and right, in pixels of the window's contents less the scroll bars a window in front
    // shows: an upper pane down to the horizontal split, or the bottom without one, a lower pane from the split bar past
    // it, or a pixel past a frozen line; the same across for left and right (09.00 in 1.00, 09.02 in 1.5).
    private static (int Top, int Bottom, int Left, int Right) Edges(ExcelWindow window, int pane, WindowRect screen, bool active)
    {
        int scrollBar = active ? WindowGeometry.ScrollBar : 0;
        int height = screen.Height - scrollBar, width = screen.Width - scrollBar;
        int bar = window.PanesFrozen ? FrozenLine : WindowGeometry.SplitBar;
        int across = SplitAcross(window) is > 0 and var y ? y : height;
        int down = SplitDown(window) is > 0 and var x ? x : width;
        bool lower = IsLower(pane), right = IsRight(pane);
        return (lower ? across + bar : 0, lower ? height : across, right ? down + bar : 0, right ? width : down);
    }

    // The splits, negative when the window is too small to show them (spec §13).
    private static int SplitAcross(ExcelWindow window) => (short)window.HorizontalSplit;

    private static int SplitDown(ExcelWindow window) => (short)window.VerticalSplit;

    // The rows a pane this many pixels high shows at all, below the heading row if it shows it: a row whose top line
    // alone shows does not count.
    private static int RowsShown(int height, bool headingRow, int rowHeight)
    {
        int pixels = height - (headingRow ? rowHeight : 0);
        int rows = (pixels + 1) / rowHeight;
        return rows * rowHeight < pixels ? rows + 1 : rows;
    }

    // Works out each pane's last row and column again from its first, as 18.00 does in 1.00 (see Refresh).
    private static void Recount(ExcelWindow window, ExcelSheetState state, WindowRect screen, bool active)
    {
        int rowHeight = state.CachedRowHeight, lastRow = 0;
        for (int pane = UpperLeftPane; pane <= (SplitAcross(window) > 0 ? LowerLeftPane : UpperLeftPane); pane += ColumnPartner)
        {
            var (top, bottom, _, _) = Edges(window, pane, screen, active);
            bool lower = IsLower(pane);
            int first = lower ? window.TopRowLowerPanes : window.TopRow;
            int rows = RowsShown(bottom - top, window.DisplayHeadings && !lower, rowHeight);
            int last = Math.Max(first, Math.Min(first + rows, ExcelCellGrid.MaxRows) - 1);
            if (lower)
            {
                window.BottomRowLowerPanes = (ushort)last;
            }
            else
            {
                window.BottomRow = (ushort)last;
            }

            lastRow = Math.Max(lastRow, last);
        }

        window.RowHeadingWidth = HeadingWidthFor(state.BoldDigitWidth, lastRow);
        for (int pane = UpperLeftPane; pane <= (SplitDown(window) > 0 ? RowPartner : UpperLeftPane); pane += RowPartner)
        {
            var (_, _, left, right) = Edges(window, pane, screen, active);
            bool rightPane = IsRight(pane);
            int room = right - left - (window.DisplayHeadings && !rightPane ? window.RowHeadingWidth + WindowGeometry.Frame : 0);
            int column = rightPane ? window.LeftColumnRightPanes : window.LeftColumn, widths = 0;
            while (widths <= room && column < ExcelCellGrid.MaxColumns)
            {
                widths += ColumnWidth(window, state, column++);
            }

            var (shown, whole) = (Math.Max(column - 1, 0), Math.Max(column - (widths > room + WholeOverrun ? 2 : 1), -1));
            if (rightPane)
            {
                (window.RightColumnRightPanes, window.LastWholeColumnRightPanes) = ((byte)shown, (ushort)whole);
            }
            else
            {
                (window.RightColumn, window.LastWholeColumn) = ((byte)shown, (ushort)whole);
            }
        }
    }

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
