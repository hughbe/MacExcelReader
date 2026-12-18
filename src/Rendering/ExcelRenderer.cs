using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>
/// Draws a worksheet or macro sheet's window as Excel 1.00 shows it on a Macintosh screen: the column and row
/// headings, gridlines, the cells' values laid out as docs/Display.md gives them, borders, the selection, the scroll
/// bars with Excel's split boxes, and optionally the window's frame. Only the visible part of the sheet is laid out,
/// so drawing costs the same for a sheet of any size.
/// </summary>
public static class ExcelRenderer
{
    // The largest window taken from a file's rectangle, and the largest that can be asked for: QuickDraw's
    // coordinates are 16-bit.
    private const int MaxSavedSize = 2048;
    private const int MaxSize = 16384;

    // QuickDraw's gray and ltGray patterns, a byte per row from the top, the top bit leftmost.
    private const ulong Gray = 0xAA55AA55AA55AA55;
    private const ulong LightGray = 0x8822882288228822;

    // Manual page breaks are drawn over their gridlines in this pattern, black but for one pixel in eight: row r is
    // clear only in column r − 1 (`Render Page Breaks` samples).
    private const ulong PageBreak = 0xFE7FBFDFEFF7FBFD;

    // The scroll bars' parts, 16 pixels square with their borders, as the System's control definition draws them.
    private static readonly ushort[] s_upArrow = Art(
        "################",
        "#..............#",
        "#......#.......#",
        "#.....#.#......#",
        "#....#...#.....#",
        "#...#.....#....#",
        "#..#.......#...#",
        "#.#.........#..#",
        "#####.....####.#",
        "#...#.....#....#",
        "#...#.....#....#",
        "#...#.....#....#",
        "#...#######....#",
        "#..............#",
        "#..............#",
        "################");

    private static readonly ushort[] s_leftArrow = Art(
        "################",
        "#......#.......#",
        "#.....##.......#",
        "#....#.#.......#",
        "#...#..#####...#",
        "#..#.......#...#",
        "#.#........#...#",
        "##.........#...#",
        "#.#........#...#",
        "#..#.......#...#",
        "#...#..#####...#",
        "#....#.#.......#",
        "#.....##.......#",
        "#......#.......#",
        "#..............#",
        "################");

    private static readonly ushort[] s_growBox = Art(
        "################",
        "#..............#",
        "#..............#",
        "#..#######.....#",
        "#..#.....#.....#",
        "#..#.....#####.#",
        "#..#.....#...#.#",
        "#..#.....#...#.#",
        "#..#.....#...#.#",
        "#..#######...#.#",
        "#....#.......#.#",
        "#....#.......#.#",
        "#....#.......#.#",
        "#....#########.#",
        "#..............#",
        "################");

    private static readonly ushort[] s_downArrow = [.. s_upArrow.Reverse()];
    private static readonly ushort[] s_rightArrow = [.. s_leftArrow.Select(Mirror)];

    /// <summary>
    /// Draws one of a document's windows.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="fonts">The System's fonts. A standard font family they lack is drawn in Geneva, as the Font Manager
    /// substitutes it.</param>
    /// <param name="options">What to draw; by default the front window, framed.</param>
    /// <exception cref="InvalidOperationException">The document has no such window, or the fonts have neither the
    /// sheet's standard font family nor Geneva nor Chicago.</exception>
    public static MonoBitmap Render(ExcelDocument document, MacFontSet fonts, ExcelRenderOptions? options = null)
        => Draw(document, fonts, options, colour: false);

    /// <summary>
    /// Draws a window of a worksheet or macro sheet as Excel 1.5 shows it on a Macintosh II's screen, of 256 colours by
    /// default (docs/Display.md): each value in its number format's colour, and the gridlines and headings in the
    /// window's gridline colour. On a screen of fewer than 4 bits a pixel Excel draws the window in black and white, as
    /// <see cref="Render"/> does for Excel 1.5. The options' version is taken as Excel 1.5 whatever it says.
    /// </summary>
    /// <param name="document">The worksheet or macro sheet.</param>
    /// <param name="fonts">The System's fonts.</param>
    /// <param name="options">What to draw; by default the front window, framed.</param>
    /// <param name="depth">The screen's depth in bits a pixel: 1, 2, 4 or 8 (<see cref="ColourBitmap.DefaultDepth"/>).</param>
    /// <exception cref="ArgumentOutOfRangeException">The depth is not 1, 2, 4 or 8.</exception>
    public static ColourBitmap RenderColour(ExcelDocument document, MacFontSet fonts, ExcelRenderOptions? options = null, int depth = ColourBitmap.DefaultDepth)
    {
        ColourBitmap.CheckDepth(depth);
        var bitmap = Draw(document, fonts, options, colour: depth >= ColourBitmap.ColourDepth, excel15: true);
        if (bitmap.Colours is null)
        {
            bitmap.KeepColours();
        }

        return new ColourBitmap(bitmap.Width, bitmap.Height, bitmap.Colours!, depth);
    }

    private static MonoBitmap Draw(ExcelDocument document, MacFontSet fonts, ExcelRenderOptions? options, bool colour, bool excel15 = false)
    {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(fonts);
        options ??= new ExcelRenderOptions();
        if (excel15 && options.Version != ExcelVersion.Excel150)
        {
            options = new ExcelRenderOptions
            {
                Window = options.Window, Frame = options.Frame, Title = options.Title, Width = options.Width, Height = options.Height,
                Selection = options.Selection, Version = ExcelVersion.Excel150,
            };
        }

        if ((uint)options.Window >= (uint)document.Windows.Count)
        {
            throw new InvalidOperationException($"The document has no window {options.Window}.");
        }

        var window = document.Windows[options.Window];

        // Excel fits a window's saved rectangle to the screen when it opens the file (spec §13), so a damaged one
        // is drawn at most screen-sized.
        int width = options.Width ?? Math.Clamp(window.Right - window.Left, 64, MaxSavedSize);
        int height = options.Height ?? Math.Clamp(window.Bottom - window.Top, 64, MaxSavedSize);
        ArgumentOutOfRangeException.ThrowIfLessThan(width, 64, nameof(options));
        ArgumentOutOfRangeException.ThrowIfLessThan(height, 64, nameof(options));
        ArgumentOutOfRangeException.ThrowIfGreaterThan(width, MaxSize, nameof(options));
        ArgumentOutOfRangeException.ThrowIfGreaterThan(height, MaxSize, nameof(options));

        var state = document.State;
        if (state.StandardFontSize <= 0)
        {
            throw new ExcelFormatException($"The sheet's standard font has size {state.StandardFontSize}, which Excel cannot draw.");
        }

        var font = fonts.GetFont(state.StandardFont, state.StandardFontSize)
            ?? throw new InvalidOperationException($"The fonts have no font of family {state.StandardFont}, the sheet's standard font.");

        // The frame: a line round the contents, 18 pixels of title bar above, and a one-pixel shadow right and below.
        int x0 = options.Frame ? 1 : 0, y0 = options.Frame ? 19 : 0;
        var bitmap = new MonoBitmap(width + (options.Frame ? 3 : 0), height + (options.Frame ? 21 : 0));
        if (colour)
        {
            bitmap.KeepColours();
        }

        var view = new View(bitmap, x0, y0, width, height);
        DrawWindow(document, window, font, view, options);
        if (options.Frame)
        {
            // Excel 1.03 and 1.5's windows, under System 3.2, have a zoom box.
            DrawFrame(bitmap, width, height, options.Title ?? "Worksheet", fonts.GetFont(0, 12) ?? font, zoomBox: options.Version >= ExcelVersion.Excel103);
        }

        return bitmap;
    }

    // The window's contents in the bitmap: an origin and a size, local coordinates measured from the origin as
    // QuickDraw's window coordinates are. Patterns line up with the origin. Drawing is clipped to the bitmap, and
    // for a pane to the pane's rectangle.
    private readonly record struct View(MonoBitmap Bitmap, int X, int Y, int Width, int Height)
    {
        private int ClipLeft { get; init; } = -X;
        private int ClipTop { get; init; } = -Y;
        private int ClipRight { get; init; } = Bitmap.Width - X;
        private int ClipBottom { get; init; } = Bitmap.Height - Y;

        // The same view, drawing only inside a rectangle.
        public View Clip(int left, int top, int right, int bottom) => this with
        {
            ClipLeft = Math.Max(left, ClipLeft),
            ClipTop = Math.Max(top, ClipTop),
            ClipRight = Math.Min(right, ClipRight),
            ClipBottom = Math.Min(bottom, ClipBottom),
        };

        public void Fill(int left, int top, int right, int bottom, bool black)
            => Bitmap.FillRect(X + Math.Max(left, ClipLeft), Y + Math.Max(top, ClipTop), X + Math.Min(right, ClipRight), Y + Math.Min(bottom, ClipBottom), black);

        public void Pattern(int left, int top, int right, int bottom, ulong pattern, int phase = 0)
            => Bitmap.FillPattern(X + Math.Max(left, ClipLeft), Y + Math.Max(top, ClipTop), X + Math.Min(right, ClipRight), Y + Math.Min(bottom, ClipBottom), pattern, -X, phase - Y);

        public void Invert(int left, int top, int right, int bottom)
            => Bitmap.InvertRect(X + Math.Max(left, ClipLeft), Y + Math.Max(top, ClipTop), X + Math.Min(right, ClipRight), Y + Math.Min(bottom, ClipBottom));

        public void Art(ushort[] art, int left, int top)
        {
            for (int row = 0; row < art.Length; row++)
            {
                Bitmap.FillRect(X + left, Y + top + row, X + left + 16, Y + top + row + 1, false);
                Bitmap.OrBits(X + left, Y + top + row, (ulong)art[row] << 48, 16, 0, Bitmap.Width);
            }
        }

        // The colour the next drawing sets its pixels in, on a colour screen.
        public ExcelColor Colour { get => Bitmap.ForeColour; set => Bitmap.ForeColour = value; }

        // Whether the window is drawn on a colour screen.
        public bool InColour => Bitmap.Colours is not null;

        public int Text(MacBitmapFont font, int x, int baseline, ReadOnlySpan<char> text, bool bold, bool italic, int clipLeft, int clipTop, int clipRight, int clipBottom)
            => font.DrawText(Bitmap, X + x, Y + baseline, text, bold, italic, X + Math.Max(clipLeft, ClipLeft), Y + Math.Max(clipTop, ClipTop), X + Math.Min(clipRight, ClipRight), Y + Math.Min(clipBottom, ClipBottom));
    }

    // A window's panes (spec §13): split across at the saved horizontal split S, the upper panes keep the window's
    // top and end at S and the lower ones start at S + 4, below a bar of black lines at S and S + 3; split down at
    // the vertical split the same way. Only the upper panes have column headings and only the left ones row
    // headings. Each part of a split scroll bar scrolls its own panes.
    private static void DrawWindow(ExcelDocument document, ExcelWindow window, MacBitmapFont font, View view, ExcelRenderOptions options)
    {
        int w = view.Width, h = view.Height;
        int across = window.HorizontalSplit, down = window.VerticalSplit;
        bool splitAcross = across > 0 && across + 4 < h - 15, splitDown = down > 0 && down + 4 < w - 15;

        // Excel 1.5's frozen panes are parted by a single line at the split, the lower or right panes starting just
        // after it, instead of a bar (docs/Display.md).
        bool frozen = window.PanesFrozen && options.Version >= ExcelVersion.Excel150;
        int gap = frozen ? 1 : 4;
        view.Fill(0, 0, w, h, false);
        var lefts = SheetLefts(document.State);
        var digits = new DigitState();
        for (int pane = 0; pane < 4; pane++)
        {
            bool lower = pane >= 2, right = (pane & 1) != 0;
            if ((lower && !splitAcross) || (right && !splitDown))
            {
                continue;
            }

            int top = lower ? across + gap : 0, bottom = splitAcross && !lower ? across : h - 15;
            int left = right ? down + gap : 0, end = splitDown && !right ? down : w - 15;
            new PaneLayout(document, window, font, view.Clip(left, top, end, bottom), options, lefts,
                left, top, end, bottom,
                lower ? window.TopRowLowerPanes : window.TopRow, right ? window.LeftColumnRightPanes : window.LeftColumn,
                columnHeadings: !lower, rowHeadings: !right, phase: window.GetPatternPhase(pane), digits).Draw();
        }

        if (frozen)
        {
            if (splitAcross)
            {
                view.Fill(0, across, w, across + 1, true);
            }

            if (splitDown)
            {
                view.Fill(down, 0, down + 1, h, true);
            }
        }

        // The bars between the panes: two lines each, cleared between them over the cells.
        else if (splitAcross)
        {
            view.Fill(0, across, w, across + 1, true);
            view.Fill(0, across + 3, w, across + 4, true);
        }

        if (splitDown && !frozen)
        {
            view.Fill(down, 0, down + 1, h, true);
            view.Fill(down + 3, 0, down + 4, h, true);
        }

        if (splitAcross && !frozen)
        {
            view.Fill(0, across + 1, w - 15, across + 3, false);
        }

        if (splitDown && !frozen)
        {
            view.Fill(down + 1, 0, down + 3, h - 15, false);
        }

        // Excel 1.5's scroll bars take the pane's top row or left column as their value (18.01 in 1.5) and run to the
        // sheet's last row or column in use, state words 0x014 and 0x274 less 1, but at least to row 19 and column 7
        // (18.0c in 1.5). 1.00's and 1.03's run to the sheet's end.
        Func<int, int, int> rowThumb = (row, travel) => VerticalThumbOffset(row, travel);
        Func<int, int, int> columnThumb = (column, travel) => HorizontalThumbOffset(column, travel);
        if (options.Version >= ExcelVersion.Excel150)
        {
            var state = document.State;
            // Frozen panes have one scroll bar each way, for the lower or right panes, running from the frozen row or
            // column to at least the one after it (0f.11 in 1.5).
            int firstRow = frozen && splitAcross ? window.FrozenRow ?? 0 : 0;
            int firstColumn = frozen && splitDown ? window.FrozenColumn ?? 0 : 0;
            rowThumb = (row, travel) => UsedThumbOffset(row - firstRow, Math.Max(Math.Max(state.GridRows - 1, 19), firstRow + 1) - firstRow, travel);
            columnThumb = (column, travel) => UsedThumbOffset(column - firstColumn, Math.Max(Math.Max(state.GridColumns - 1, 7), firstColumn + 1) - firstColumn, travel);
        }

        if (frozen)
        {
            DrawFrozenScrollBars(window, view, splitAcross, splitDown, rowThumb, columnThumb);
        }
        else
        {
            DrawScrollBars(window, view, splitAcross ? across : 0, splitDown ? down : 0, rowThumb, columnThumb);
        }
    }

    // Whether a redraw has gone over to the bold digit width (19.0e): Excel 1.00 starts each redraw with the plain one.
    private sealed class DigitState
    {
        public bool Bold;
    }

    // Each column's left edge in pixels from column A, from the state block's widths (docs/Display.md).
    private static int[] SheetLefts(ExcelSheetState state)
    {
        var lefts = new int[ExcelCellGrid.MaxColumns + 2];
        for (int c = 0; c <= ExcelCellGrid.MaxColumns; c++)
        {
            lefts[c + 1] = lefts[c] + (c < ExcelCellGrid.MaxColumns ? state.GetColumnWidth(c) : 0);
        }

        return lefts;
    }

    // The System's scroll bars on the window's right and bottom edges. An unsplit bar starts with Excel's black split
    // box, 4 pixels long; a split one is in two parts, each with an arrow at both ends, the first ending at the
    // split and the second starting 4 pixels after it.
    private static void DrawScrollBars(ExcelWindow window, View view, int across, int down, Func<int, int, int> rowThumb, Func<int, int, int> columnThumb)
    {
        int w = view.Width, h = view.Height;
        view.Fill(w - 15, -1, w + 1, h - 14, true);
        if (across > 0)
        {
            VerticalBar(view, -1, across, window.TopRow, rowThumb);
            VerticalBar(view, across + 4, h - 14, window.TopRowLowerPanes, rowThumb);
        }
        else
        {
            VerticalBar(view, 4, h - 14, window.TopRow, rowThumb);
        }

        view.Fill(-1, h - 15, w - 14, h + 1, true);
        if (down > 0)
        {
            HorizontalBar(view, -1, down, window.LeftColumn, columnThumb);
            HorizontalBar(view, down + 4, w - 14, window.LeftColumnRightPanes, columnThumb);
        }
        else
        {
            HorizontalBar(view, 4, w - 14, window.LeftColumn, columnThumb);
        }

        view.Art(s_growBox, w - 15, h - 15);
    }

    // Frozen panes' scroll bars: one each way, from the window's edge with no split box, scrolling the lower or
    // right panes where the panes are frozen that way.
    private static void DrawFrozenScrollBars(ExcelWindow window, View view, bool across, bool down, Func<int, int, int> rowThumb, Func<int, int, int> columnThumb)
    {
        int w = view.Width, h = view.Height;
        view.Fill(w - 15, -1, w + 1, h - 14, true);
        VerticalBar(view, 0, h - 14, across ? window.TopRowLowerPanes : window.TopRow, rowThumb);
        view.Fill(-1, h - 15, w - 14, h + 1, true);
        HorizontalBar(view, 0, w - 14, down ? window.LeftColumnRightPanes : window.LeftColumn, columnThumb);
        view.Art(s_growBox, w - 15, h - 15);
    }

    // A vertical scroll bar from top to bottom, its border included: the up arrow, a light grey track with the
    // thumb, and the down arrow.
    private static void VerticalBar(View view, int top, int bottom, int topRow, Func<int, int, int> thumb)
    {
        int x = view.Width - 15;
        view.Fill(x + 1, top + 1, x + 15, bottom - 1, false);
        view.Pattern(x + 1, top + 16, x + 15, bottom - 16, LightGray);
        view.Art(s_upArrow, x, top);
        int offset = thumb(topRow, bottom - top - 48);
        Thumb(view, x + 1, top + 16 + offset, x + 15, top + 32 + offset);
        view.Art(s_downArrow, x, bottom - 16);
    }

    // A horizontal scroll bar from left to right, the same on its side.
    private static void HorizontalBar(View view, int left, int right, int leftColumn, Func<int, int, int> thumb)
    {
        int y = view.Height - 15;
        view.Fill(left + 1, y + 1, right - 1, y + 15, false);
        view.Pattern(left + 16, y + 1, right - 16, y + 15, LightGray);
        view.Art(s_leftArrow, left, y);
        int offset = thumb(leftColumn, right - left - 48);
        Thumb(view, left + 16 + offset, y + 1, left + 32 + offset, y + 15);
        view.Art(s_rightArrow, right - 16, y);
    }

    // The thumb: a white square inside the track, at its start for a pane scrolled to the top or left.
    private static void Thumb(View view, int left, int top, int right, int bottom)
    {
        view.Fill(left, top, right, bottom, true);
        view.Fill(left + 1, top + 1, right - 1, bottom - 1, false);
    }

    // One pane's part of the sheet: which rows and columns show, and where.
    private sealed class PaneLayout
    {
        private readonly ExcelDocument _document;
        private readonly ExcelWindow _window;
        private readonly MacBitmapFont _font;
        private readonly View _view;
        private readonly ExcelRenderOptions _options;
        private readonly ExcelLanguage _language;
        private readonly ExcelSheetState _state;
        private readonly bool _formulas;
        private readonly int _rowHeight;
        private readonly int _ascent;
        private readonly bool _columnHeadings, _rowHeadings;
        private readonly int _leftColumn, _topRow;
        private readonly DigitState _digits;

        // The pane's pattern phase (window state offsets 19–22, spec §13): Excel rotates its pattern down by this many
        // rows before drawing in the pane.
        private readonly int _phase;

        // Excel 1.5 draws the gridlines, page breaks, borders, the sheet's end lines and the headings, their text
        // and the lines between them, in the window's gridline colour (09.04 in 1.5). The grey past the sheet stays
        // black.
        private readonly ExcelColor _gridColour;

        // The pane, its headings included, and its cell area: right of the row headings, below the column headings,
        // and left of and above the scroll bars or the split.
        private readonly int _paneLeft, _paneTop;
        private readonly int _left, _top, _right, _bottom;

        // The visible columns and rows, with the left edge of each column and the top of each row.
        private readonly List<(int Column, int Left, int Width)> _columns = [];
        private readonly List<(int Row, int Top)> _rows = [];

        // Each column's left edge in pixels from column A.
        private readonly int[] _sheetLefts;

        public PaneLayout(ExcelDocument document, ExcelWindow window, MacBitmapFont font, View view, ExcelRenderOptions options, int[] sheetLefts,
            int left, int top, int right, int bottom, int topRow, int leftColumn, bool columnHeadings, bool rowHeadings, int phase, DigitState digits)
        {
            _document = document;
            _window = window;
            _font = font;
            _view = view;
            _options = options;
            _language = options.Language ?? ExcelLanguage.For(options.Version);
            _state = document.State;
            _sheetLefts = sheetLefts;
            _formulas = window.DisplayFormulas;
            _phase = phase;
            _digits = digits;
            _gridColour = window.GridlineColor ?? ExcelColor.Black;
            var metrics = document.StandardFontMetrics;
            _rowHeight = metrics?.RowHeight ?? Math.Max(1, (int)_state.CachedRowHeight);
            _ascent = metrics?.Ascent ?? font.Ascent;
            _leftColumn = leftColumn;
            _topRow = topRow;

            bool headings = window.DisplayHeadings;
            _columnHeadings = headings && columnHeadings;
            _rowHeadings = headings && rowHeadings;
            _paneLeft = left;
            _paneTop = top;
            _left = left + (_rowHeadings ? window.RowHeadingWidth : 0);
            _top = top + (_columnHeadings ? _rowHeight : 0);
            _right = right;
            _bottom = bottom;

            // Excel shows formulas in columns twice as wide (spec §13).
            int x = _left;
            for (int c = leftColumn; c < ExcelCellGrid.MaxColumns && x < _right; c++)
            {
                int w = _state.GetColumnWidth(c) * (_formulas ? 2 : 1);
                if (w > 0)
                {
                    _columns.Add((c, x, w));
                    x += w;
                }
            }

            for (int r = topRow, y = _top; r < ExcelCellGrid.MaxRows && y < _bottom; r++, y += _rowHeight)
            {
                _rows.Add((r, y));
            }
        }

        public void Draw()
        {
            _view.Colour = _gridColour;
            if (_window.DisplayGridlines)
            {
                DrawGridlines();
            }

            // Page breaks show whether or not the gridlines do.
            DrawPageBreaks();
            _view.Colour = ExcelColor.Black;

            DrawCells();
            _view.Colour = _gridColour;
            DrawBorders();
            DrawSheetEdges();
            DrawHeadings();
            _view.Colour = ExcelColor.Black;

            if (_options.Selection)
            {
                DrawSelection();
            }

            DrawPastSheet();
        }

        private void DrawGridlines()
        {
            // Dotted in QuickDraw's gray, along each column's right edge and each row's bottom edge.
            foreach (var (_, left, width) in _columns)
            {
                _view.Pattern(left + width - 1, _top, left + width, _bottom, Gray, _phase);
            }

            foreach (var (_, top) in _rows)
            {
                _view.Pattern(_left, top + _rowHeight - 1, _right, top + _rowHeight, Gray, _phase);
            }
        }

        // A manual page break falls after the row or column the file stores: on its bottom or right gridline, drawn
        // with or without the gridlines.
        private void DrawPageBreaks()
        {
            foreach (int row in _document.RowPageBreaks)
            {
                foreach (var (r, top) in _rows)
                {
                    if (r == row)
                    {
                        _view.Pattern(_left, top + _rowHeight - 1, _right, top + _rowHeight, PageBreak, _phase);
                    }
                }
            }

            foreach (int column in _document.ColumnPageBreaks)
            {
                foreach (var (c, left, width) in _columns)
                {
                    if (c == column)
                    {
                        _view.Pattern(left + width - 1, _top, left + width, _bottom, PageBreak, _phase);
                    }
                }
            }
        }

        // The sheet's last row and column end in a solid line instead of a dotted gridline.
        private void DrawSheetEdges()
        {
            if (_columns.Count > 0 && _columns[^1].Column == ExcelCellGrid.MaxColumns - 1)
            {
                int edge = _columns[^1].Left + _columns[^1].Width - 1;
                _view.Fill(edge, _top, edge + 1, _bottom, true);
            }

            if (_rows.Count > 0 && _rows[^1].Row == ExcelCellGrid.MaxRows - 1)
            {
                int edge = _rows[^1].Top + _rowHeight - 1;
                _view.Fill(_left, edge, _right, edge + 1, true);
            }
        }

        // Below row 16384 and right of column IV there is no sheet: Excel fills the rest of the window with grey.
        private void DrawPastSheet()
        {
            if (_columns.Count > 0 && _columns[^1].Column == ExcelCellGrid.MaxColumns - 1)
            {
                int end = _columns[^1].Left + _columns[^1].Width;
                _view.Pattern(end, _paneTop, _right, _bottom, Gray, _phase);
            }

            if (_rows.Count > 0 && _rows[^1].Row == ExcelCellGrid.MaxRows - 1)
            {
                _view.Pattern(_paneLeft, _rows[^1].Top + _rowHeight, _right, _bottom, Gray, _phase);
            }
        }

        private void DrawHeadings()
        {
            // The column headings: a bold letter centred over each column, solid lines between them and below.
            if (_columnHeadings)
            {
                Span<char> name = stackalloc char[2];
                foreach (var (column, left, width) in _columns)
                {
                    int length = ColumnName(column, name);
                    CenterText(name[..length], left, width - 1, _paneTop);
                    _view.Fill(left + width - 1, _paneTop, left + width, _top, true);
                }

                _view.Fill(_paneLeft, _top - 1, _right, _top, true);
            }

            // The row headings: a bold number centred in the strip, solid lines between them and to the right.
            if (_rowHeadings)
            {
                Span<char> number = stackalloc char[5];
                foreach (var (row, top) in _rows)
                {
                    (row + 1).TryFormat(number, out int length);
                    CenterText(number[..length], _paneLeft, _left - 1 - _paneLeft, top);
                    _view.Fill(_paneLeft, top + _rowHeight - 1, _left, top + _rowHeight, true);
                }

                _view.Fill(_left - 1, _paneTop, _left, _bottom, true);
            }
        }

        private void CenterText(ReadOnlySpan<char> text, int left, int width, int top)
        {
            int textWidth = _font.MeasureText(text, bold: true);
            int x = left + Math.Max(0, (width - textWidth) / 2);
            _view.Text(_font, x, top + _ascent, text, true, false, left, top, left + width, top + _rowHeight - 1);
        }

        private static int ColumnName(int column, Span<char> name)
        {
            if (column < 26)
            {
                name[0] = (char)('A' + column);
                return 1;
            }

            name[0] = (char)('A' + column / 26 - 1);
            name[1] = (char)('A' + column % 26);
            return 2;
        }

        private void DrawCells()
        {
            var grid = _document.Cells;
            int scroll = _sheetLefts[_leftColumn];
            foreach (var (row, top) in _rows)
            {
                if (row >= grid.RowCount || _columns.Count == 0)
                {
                    continue;
                }

                if (_formulas)
                {
                    foreach (var (column, left, width) in _columns)
                    {
                        DrawFormulaCell(row, column, left, width, top);
                    }

                    continue;
                }

                // Text can run in from a cell either side of the visible columns, so lay out the nearest cell with a
                // value beyond each edge too (docs/Display.md: text running into the next cells).
                int first = _columns[0].Column, last = _columns[^1].Column;
                int before = first - 1;
                while (before >= 0 && (grid.GetCellType(row, before) == ExcelCellType.Empty || _state.GetColumnWidth(before) == 0))
                {
                    before--;
                }

                int after = last + 1;
                while (after < grid.ColumnCount && (grid.GetCellType(row, after) == ExcelCellType.Empty || _state.GetColumnWidth(after) == 0))
                {
                    after++;
                }

                if (before >= 0)
                {
                    DrawCell(row, before, top, scroll, visible: false);
                }

                foreach (var (column, _, _) in _columns)
                {
                    DrawCell(row, column, top, scroll, visible: true);
                }

                if (after < grid.ColumnCount)
                {
                    DrawCell(row, after, top, scroll, visible: false);
                }
            }
        }

        // A cell beside the visible columns (visible false) is drawn only where its text runs into view.
        private void DrawCell(int row, int column, int top, int scroll, bool visible)
        {
            if (row >= _document.Cells.RowCount || column >= _document.Cells.ColumnCount)
            {
                return;
            }

            _document.Cells.GetWords(row, column, out _, out ushort word1, out ushort attributes);
            bool bold = CellWords.Has(attributes, CellWords.BoldBit);
            var display = ExcelValueFormatter.Layout(_document, row, column, _sheetLefts[column], _options.Version, _language, _digits.Bold);
            int offset = _left - scroll;
            int clipLeft = display is { } d ? Math.Max(_left, d.ClipLeft + offset) : 0;
            int clipRight = display is { } e ? Math.Min(_right, e.ClipRight + offset) : 0;

            // Excel 1.00 lays a bold value out with the bold digit width and puts the plain one back for numbers but
            // not for TRUE, FALSE and errors, so after a bold one of those the rest of the redraw divides by the bold
            // width (19.0e; docs/Display.md). Text is laid out without it.
            if (bold && (visible || clipLeft < clipRight) && CellWords.Type(word1) == ExcelCellType.BooleanOrError
                && _options.Version < ExcelVersion.Excel101)
            {
                _digits.Bold = true;
            }

            if (display is not { } shown)
            {
                return;
            }

            bool italic = CellWords.Has(attributes, CellWords.ItalicBit);

            // Excel clears the stretch the text covers within its clip first, so text running on into its neighbours
            // covers the gridlines between them, but not text another cell ran into the same blank cells.
            // A value with a fill fills its cell.
            if (shown.TailStart < 0)
            {
                _view.Fill(Math.Max(clipLeft, shown.X + offset), top, Math.Min(clipRight, shown.X + shown.Width + offset), top + _rowHeight - 1, false);
            }
            else
            {
                _view.Fill(clipLeft, top, clipRight, top + _rowHeight - 1, false);
            }

            // A white value is drawn white, on the white just filled: in black and white it leaves the window as it is.
            if (shown.Color == ExcelColor.White && !_view.InColour)
            {
                return;
            }

            _view.Colour = shown.Color ?? ExcelColor.Black;

            // The text's clip takes in the row's gridline (19.08 in 1.00 takes 1 off the cell's right only), which only
            // a size the 64K ROM scales reaches: its stretched descenders run one row below the descent.
            if (shown.TailStart >= 0)
            {
                _view.Text(_font, shown.X + offset, top + _ascent, shown.Text.AsSpan(0, shown.TailStart), bold, italic, clipLeft, top, clipRight, top + _rowHeight);
                // The part after the fill is not clipped to the cell: an italic one slants over its right gridline.
                _view.Text(_font, shown.TailX + offset, top + _ascent, shown.Text.AsSpan(shown.TailStart), bold, italic, clipLeft, top, _right, top + _rowHeight);
            }
            else
            {
                _view.Text(_font, shown.X + offset, top + _ascent, shown.Text, bold, italic, clipLeft, top, clipRight, top + _rowHeight);
            }

            _view.Colour = ExcelColor.Black;
        }

        // With formulas shown, every cell shows what was typed into it, from the left of its own cell.
        private void DrawFormulaCell(int row, int column, int left, int width, int top)
        {
            var grid = _document.Cells;
            if (grid.GetCellType(row, column) == ExcelCellType.Empty)
            {
                return;
            }

            grid.GetWords(row, column, out ushort word0, out ushort word1, out ushort word2);
            var cell = new ExcelCellRef(grid, row, column, word0, word1, word2);
            string text = ExcelValueFormatter.FormatFormulaView(cell, _document, _options.Version, _language);
            _view.Text(_font, left + 2, top + _ascent, text, cell.Bold, cell.Italic, left, top, left + width - 1, top + _rowHeight);
        }

        private void DrawBorders()
        {
            var grid = _document.Cells;
            foreach (var (row, top) in _rows)
            {
                if (row >= grid.RowCount)
                {
                    break;
                }

                foreach (var (column, left, width) in _columns)
                {
                    if (column >= grid.ColumnCount)
                    {
                        break;
                    }

                    grid.GetWords(row, column, out _, out _, out ushort attributes);
                    if ((attributes & 0x3C) == 0)
                    {
                        continue;
                    }

                    int right = left + width - 1, bottom = top + _rowHeight - 1;
                    if (CellWords.Has(attributes, CellWords.LeftBorderBit))
                    {
                        _view.Fill(left - 1, top - 1, left, bottom + 1, true);
                    }

                    if (CellWords.Has(attributes, CellWords.RightBorderBit))
                    {
                        _view.Fill(right, top - 1, right + 1, bottom + 1, true);
                    }

                    if (CellWords.Has(attributes, CellWords.TopBorderBit))
                    {
                        _view.Fill(left - 1, top - 1, right + 1, top, true);
                    }

                    if (CellWords.Has(attributes, CellWords.BottomBorderBit))
                    {
                        _view.Fill(left - 1, bottom, right + 1, bottom + 1, true);
                    }
                }
            }
        }

        private void DrawSelection()
        {
            // Each selected area is inverted from the pixel outside the gridline before it to the pixel outside the
            // gridline after it. The active cell is then inverted back inside a one-pixel frame, so it shows as it is
            // with an inverted outline.
            foreach (var range in _window.Selection)
            {
                var r = Bounds(range);
                _view.Invert(Math.Max(r.Left - 2, _left), Math.Max(r.Top - 2, _top), Math.Min(r.Right + 1, _right), Math.Min(r.Bottom + 1, _bottom));
            }

            var active = Bounds(new ExcelRange(_window.ActiveRow, _window.ActiveColumn, _window.ActiveRow, _window.ActiveColumn));
            _view.Invert(Math.Max(active.Left + 1, _left), Math.Max(active.Top + 1, _top), Math.Min(active.Right - 2, _right), Math.Min(active.Bottom - 2, _bottom));
        }

        // The pixels a range covers in the pane, from its first cell's left and top edges to just past the gridlines
        // after its last cell, worked out from the pane's first row and column whether or not the range shows, so
        // that a selection ending just before the pane still inverts its first pixel.
        private (int Left, int Top, int Right, int Bottom) Bounds(ExcelRange range)
        {
            int scale = _formulas ? 2 : 1, origin = _sheetLefts[_leftColumn];
            int left = _left + (_sheetLefts[Math.Clamp(range.FirstColumn, 0, ExcelCellGrid.MaxColumns)] - origin) * scale;
            int right = _left + (_sheetLefts[Math.Clamp(range.LastColumn + 1, 0, ExcelCellGrid.MaxColumns)] - origin) * scale;
            int top = _top + (range.FirstRow - _topRow) * _rowHeight;
            int bottom = _top + (range.LastRow + 1 - _topRow) * _rowHeight;
            return (left, top, right, bottom);
        }
    }

    // The vertical scroll bar's value for a top row (18.12 in Excel 1.00): 0 to 17982, with the first and last 20
    // rows taking 819 each and the rows between sharing the rest, so that the thumb moves for every one of the first
    // rows.
    internal const int VerticalScrollMax = 17982;

    /// <summary>
    /// Gets the vertical scroll bar's value, 0 to 17982, for a window scrolled to <paramref name="topRow"/>: the first
    /// and last 20 rows take 819 each and the rows between share the rest (docs/Display.md).
    /// </summary>
    public static int VerticalScrollValue(int topRow)
    {
        if (topRow < 20)
        {
            return (topRow * 819 + 10) / 20;
        }

        if (topRow < 16363)
        {
            return (int)(((long)(topRow - 20) * 16344 + 8171) / 16343) + 819;
        }

        return ((topRow - 16363) * 819 + 10) / 20 + 17163;
    }

    /// <summary>
    /// Gets how far the vertical scroll bar's thumb sits from the top of its travel, in pixels, for a window scrolled
    /// to <paramref name="topRow"/>: the Control Manager's position for the row's scroll value out of 17982.
    /// </summary>
    public static int VerticalThumbOffset(int topRow, int travel) =>
        ThumbOffset(VerticalScrollValue(Math.Clamp(topRow, 0, ExcelCellGrid.MaxRows - 1)), VerticalScrollMax, travel);

    /// <summary>
    /// Gets how far the horizontal scroll bar's thumb sits from the left of its travel, in pixels, for a window
    /// scrolled to <paramref name="leftColumn"/>: the Control Manager's position for the column out of 255.
    /// </summary>
    public static int HorizontalThumbOffset(int leftColumn, int travel) => ThumbOffset(Math.Clamp(leftColumn, 0, 255), 255, travel);

    // Excel 1.5's thumb: the row or column out of the maximum, which the Control Manager clamps the value to.
    private static int UsedThumbOffset(int value, int max, int travel) => ThumbOffset(Math.Clamp(value, 0, max), max, travel);

    // The System's scroll bar (CDEF 1) places the thumb value × travel ÷ max pixels along its travel, rounding up only
    // when the remainder is more than half of max.
    private static int ThumbOffset(int value, int max, int travel)
    {
        if (travel <= 0)
        {
            return 0;
        }

        int product = value * travel;
        int offset = product / max;
        return product % max > max / 2 ? offset + 1 : offset;
    }

    // The grow box's 16 pixels square, its border included, with its top left at (x, y) in the bitmap.
    internal static void DrawGrowBox(MonoBitmap bitmap, int x, int y)
    {
        for (int row = 0; row < s_growBox.Length; row++)
        {
            bitmap.FillRect(x, y + row, x + 16, y + row + 1, false);
            bitmap.OrBits(x, y + row, (ulong)s_growBox[row] << 48, 16, 0, bitmap.Width);
        }
    }

    // A document window's frame round contents `width` by `height` at (1, 19): a line, the title bar and a shadow.
    internal static void DrawWindowFrame(MonoBitmap bitmap, int width, int height, string title, MacBitmapFont titleFont, bool zoomBox = false)
        => DrawFrame(bitmap, width, height, title, titleFont, zoomBox);

    // zoomBox: the zoom box Excel 1.03's windows have under System 3.2, at the title bar's right.
    private static void DrawFrame(MonoBitmap bitmap, int width, int height, string title, MacBitmapFont titleFont, bool zoomBox = false)
    {
        int right = width + 1, bottom = height + 19;

        // The border, the title bar's bottom line and the shadow.
        bitmap.FillRect(0, 0, right + 1, 1, true);
        bitmap.FillRect(0, 0, 1, bottom + 1, true);
        bitmap.FillRect(right, 0, right + 1, bottom + 1, true);
        bitmap.FillRect(0, bottom, right + 1, bottom + 1, true);
        bitmap.FillRect(0, 18, right + 1, 19, true);
        bitmap.FillRect(right + 1, 1, right + 2, bottom + 2, true);
        bitmap.FillRect(1, bottom + 1, right + 2, bottom + 2, true);

        // The active window's stripes, broken round the close box and the title.
        bitmap.FillRect(1, 1, right, 18, false);
        for (int y = 4; y <= 14; y += 2)
        {
            bitmap.FillRect(2, y, right - 1, y + 1, true);
        }

        bitmap.FillRect(8, 3, 21, 16, false);
        bitmap.FillRect(9, 4, 20, 15, true);
        bitmap.FillRect(10, 5, 19, 14, false);

        // The zoom box: an 11-pixel square with a 7-pixel one in its top left corner, both outlines.
        if (zoomBox)
        {
            bitmap.FillRect(right - 20, 3, right - 7, 16, false);
            bitmap.FillRect(right - 19, 4, right - 8, 15, true);
            bitmap.FillRect(right - 18, 5, right - 9, 14, false);
            bitmap.FillRect(right - 19, 4, right - 12, 11, true);
            bitmap.FillRect(right - 18, 5, right - 13, 10, false);
        }

        int titleWidth = titleFont.MeasureText(title);
        int titleLeft = (right + 1 - titleWidth) / 2;
        bitmap.FillRect(titleLeft - 6, 3, titleLeft + titleWidth + 6, 16, false);
        titleFont.DrawText(bitmap, titleLeft, 14, title, false, false, titleLeft - 6, 1, titleLeft + titleWidth + 6, 18);
    }

    private static ushort[] Art(params string[] rows)
        => [.. rows.Select(r => (ushort)r.Select((c, i) => c == '#' ? 1 << (15 - i) : 0).Sum())];

    private static ushort Mirror(ushort row)
    {
        int mirrored = 0;
        for (int i = 0; i < 16; i++)
        {
            if ((row & (1 << i)) != 0)
            {
                mirrored |= 1 << (15 - i);
            }
        }

        return (ushort)mirrored;
    }
}
