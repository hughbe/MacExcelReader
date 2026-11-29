using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

/// <summary>
/// How Excel 1.00 splits a worksheet or macro sheet into printed pages and what it draws on each (docs/Display.md,
/// "Printing and Print Preview"): the print settings with their defaults, the printable rectangle the margins leave, the pages in the
/// order Excel prints them, and each page recorded as the QuickDraw picture Excel records for Print Preview.
/// </summary>
internal sealed class ExcelPrintLayout
{
    // Page Setup's defaults for a document with no print record.
    private const string DefaultHeader = "&f", DefaultFooter = "Page &p";

    private readonly ExcelDocument _document;
    private readonly ExcelWindow _window;
    private readonly byte[] _printRecord;
    private readonly string? _header, _footer;
    private readonly bool _headings, _gridlines, _formulas;
    private readonly int _rowHeight, _ascent, _descent, _headingWidth;
    private readonly MacFont? _font;

    // The Print_Area name's ranges, printed one after another, or none for the cells in use; and the Print_Titles
    // name's rows and columns, printed on every page.
    private readonly List<ExcelRange> _areas = [];
    private readonly (int First, int Last)? _titleRows, _titleColumns;

    private readonly ExcelVersion _version;

    public ExcelPrintLayout(ExcelDocument document, int window, ExcelVersion version = ExcelVersion.Excel100)
    {
        _document = document;
        _version = version;
        if ((uint)window >= (uint)document.Windows.Count)
        {
            throw new InvalidOperationException($"The document has no window {window}.");
        }

        _window = document.Windows[window];
        var setup = document.PrintSetup;
        _printRecord = setup is null ? ExcelPrintPreview.DefaultPrintRecord.ToArray() : setup.PrintRecord.ToArray();
        double left = setup?.LeftMargin ?? 0.75, right = setup?.RightMargin ?? 0.75, top = setup?.TopMargin ?? 1, bottom = setup?.BottomMargin ?? 1;
        _header = setup is null ? DefaultHeader : setup.Header;
        _footer = setup is null ? DefaultFooter : setup.Footer;
        _headings = setup?.PrintHeadings ?? true;
        _gridlines = setup?.PrintGridlines ?? true;
        _formulas = _window.DisplayFormulas;

        var state = document.State;
        _font = MacFont.Find(state.StandardFont, state.StandardFontSize);
        (_rowHeight, _ascent) = ExcelValueFormatter.GetRowMetrics(document);
        _descent = _font?.Descent ?? Math.Max(0, _rowHeight - 1 - _ascent);
        _headingWidth = _headings ? _window.RowHeadingWidth : 0;

        Page = new QdRect(Word(8), Word(10), Word(12), Word(14));
        Paper = new QdRect(Word(16), Word(18), Word(20), Word(22));

        // The paper's resolution, from its size in 1/120 inch (prStl's iPageV and iPageH, swapped unless wDev's bit 1
        // is set): the margins are converted at it (51.3d).
        int pageV = Word(26), pageH = Word(28);
        if ((Word(24) & 2) == 0)
        {
            (pageV, pageH) = (pageH, pageV);
        }

        int hRes = pageH == 0 ? Word(6) : Paper.Width * 120 / pageH;
        int vRes = pageV == 0 ? Word(4) : Paper.Height * 120 / pageV;

        // The printable rectangle: the paper less the margins, within the page (51.3d, 51.14).
        Printable = new QdRect(Paper.Top + Margin(top, vRes), Paper.Left + Margin(left, hRes),
            Paper.Bottom - Margin(bottom, vRes), Paper.Right - Margin(right, hRes)).Intersect(Page);

        // The header and footer go in the paper less ¾ inch each side and ½ inch above and below, within the page.
        HeaderArea = Paper.Inset(hRes * 3 / 4, vRes / 2).Intersect(Page);

        foreach (var name in document.Names)
        {
            if (name.Definition.IsEmpty)
            {
                continue;
            }

            if (string.Equals(name.Name, "Print_Area", StringComparison.OrdinalIgnoreCase))
            {
                _areas.AddRange(Ranges(name.GetDefinitionText(document)));
            }
            else if (string.Equals(name.Name, "Print_Titles", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var range in Ranges(name.GetDefinitionText(document)))
                {
                    if (range.FirstColumn == 0 && range.LastColumn == ExcelCellGrid.MaxColumns - 1)
                    {
                        _titleRows = (range.FirstRow, range.LastRow);
                    }
                    else if (range.FirstRow == 0 && range.LastRow == ExcelCellGrid.MaxRows - 1)
                    {
                        _titleColumns = (range.FirstColumn, range.LastColumn);
                    }
                }
            }
        }
    }

    // The ranges a reference's text names, such as "=$C$10:$F$20" or "=$1:$2,$A:$A": whole rows run across every
    // column and whole columns down every row.
    private static IEnumerable<ExcelRange> Ranges(string definition)
    {
        foreach (var part in definition.TrimStart('=').Split(','))
        {
            var ends = part.Split(':');
            if (Point(ends[0]) is not { } first || Point(ends[^1]) is not { } last)
            {
                continue;
            }

            int firstRow = first.Row ?? 0, lastRow = last.Row ?? ExcelCellGrid.MaxRows - 1;
            int firstColumn = first.Column ?? 0, lastColumn = last.Column ?? ExcelCellGrid.MaxColumns - 1;
            yield return new ExcelRange(Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn));
        }

        // "$C$10", "$1" or "$A": a cell, a row or a column, from 0.
        static (int? Row, int? Column)? Point(string text)
        {
            text = text.Replace("$", "", StringComparison.Ordinal).Trim();
            int i = 0, column = 0;
            while (i < text.Length && char.IsAsciiLetter(text[i]))
            {
                column = column * 26 + char.ToUpperInvariant(text[i]) - 'A' + 1;
                i++;
            }

            bool hasRow = int.TryParse(text.AsSpan(i), NumberStyles.None, CultureInfo.InvariantCulture, out int row);
            if ((i == 0 && !hasRow) || (i < text.Length && !hasRow))
            {
                return null;
            }

            return (hasRow ? row - 1 : null, i > 0 ? column - 1 : null);
        }
    }

    /// <summary>The page the printer can print on, in its dots: the picture's frame.</summary>
    public QdRect Page { get; }

    /// <summary>The sheet of paper, in the printer's dots, the page's top left corner at (0, 0).</summary>
    public QdRect Paper { get; }

    /// <summary>Where the cells go: the paper less the margins.</summary>
    public QdRect Printable { get; }

    /// <summary>Where the header and footer go.</summary>
    public QdRect HeaderArea { get; }

    private short Word(int offset) => BinaryPrimitives.ReadInt16BigEndian(_printRecord.AsSpan(offset));

    // A margin in inches as dots at the paper's resolution (51.14): Excel's floating-point product converted to a
    // whole number, and at least 0.
    private static int Margin(double inches, int resolution) => Math.Max(0, (int)Math.Round(inches * resolution, MidpointRounding.ToEven));

    // A column's width as it prints: twice its width when the window shows formulas.
    private int ColumnWidth(int column) => column < ExcelCellGrid.MaxColumns ? _document.State.GetColumnWidth(column) << (_formulas ? 1 : 0) : 0;

    /// <summary>
    /// The pages in the order Excel prints them (51.18–51.1b): the print area's ranges one after another, or the
    /// cells in use; each one's columns split into bands as wide as the printable rectangle allows beside the row
    /// headings and the title columns, and down each band the rows split into pages of as many rows as fit below the
    /// headings' row and the title rows, a manual page break ending a band or a page early.
    /// </summary>
    public List<ExcelPrintPage> Paginate()
    {
        var pages = new List<ExcelPrintPage>();
        var ranges = _areas;
        if (ranges.Count == 0)
        {
            var (rows, columns) = Extent();
            if (rows == 0 && columns == 0)
            {
                return pages;
            }

            ranges = [new ExcelRange(0, 0, rows - 1, columns - 1)];
        }

        int rowsPerPage = Math.Max(1, Printable.Height / Math.Max(1, _rowHeight));
        int widthLimit = Printable.Width;
        int titleWidth = TitleWidth();
        int titleRows = _titleRows is { } t ? t.Last - t.First + 1 : 0;
        var columnBreaks = new HashSet<int>(_document.ColumnPageBreaks.Select(b => (int)b));
        var rowBreaks = new HashSet<int>(_document.RowPageBreaks.Select(b => (int)b));
        foreach (var range in ranges)
        {
            // Across the columns: a band ends at a manual break, at the last column, or where the next column would
            // not fit.
            int bandFirst = range.FirstColumn, used = 0;
            for (int c = range.FirstColumn; c <= range.LastColumn; c++)
            {
                used += ColumnWidth(c);
                int next = ColumnWidth(c + 1);
                if (columnBreaks.Contains(c) || c == ExcelCellGrid.MaxColumns - 1 || _headingWidth + titleWidth + used + next > widthLimit || c == range.LastColumn)
                {
                    // Down the rows: a page ends at a manual break, at the last row, or when the rows, the title rows
                    // and the headings' row fill the page.
                    int pageFirst = range.FirstRow;
                    for (int r = range.FirstRow; r <= range.LastRow; r++)
                    {
                        int count = r - pageFirst + 1;
                        if (rowBreaks.Contains(r) || (_headings ? 1 : 0) + titleRows + count >= rowsPerPage || r == range.LastRow)
                        {
                            pages.Add(new ExcelPrintPage(pages.Count + 1, pageFirst, r, bandFirst, c));
                            pageFirst = r + 1;
                        }
                    }

                    bandFirst = c + 1;
                    used = 0;
                }
            }
        }

        return pages;
    }

    // The title columns' width.
    private int TitleWidth()
    {
        int width = 0;
        if (_titleColumns is { } t)
        {
            for (int c = t.First; c <= t.Last; c++)
            {
                width += ColumnWidth(c);
            }
        }

        return width;
    }

    // How many rows and columns are printed (51.19): up to the last row and the last column with a cell that has a
    // value, a border or Fill alignment.
    private (int Rows, int Columns) Extent()
    {
        var grid = _document.Cells;
        int rows = 0, columns = 0;
        for (int r = 0; r < grid.RowCount; r++)
        {
            for (int c = 0; c < Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns); c++)
            {
                grid.GetWords(r, c, out _, out ushort word1, out ushort attributes);
                if (CellWords.Type(word1) != ExcelCellType.Empty || (attributes & 0x3C) != 0 || CellWords.Alignment(word1) == ExcelAlignment.Fill)
                {
                    rows = Math.Max(rows, r + 1);
                    columns = Math.Max(columns, c + 1);
                }
            }
        }

        // Text carries the columns on as far as it runs (51.19): unless it is right aligned, its width and 2 pixels,
        // or for centred text half of that and its column's width, covered by the columns from its own on.
        if (columns > 0 && !_formulas)
        {
            int left = 0;
            for (int c = 0; c < Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns); left += ColumnWidth(c), c++)
            {
                for (int r = 0; r < rows && r < grid.RowCount; r++)
                {
                    grid.GetWords(r, c, out ushort word0, out ushort word1, out ushort word2);
                    var cell = new ExcelCellRef(grid, r, c, word0, word1, word2);
                    if (cell.Type == ExcelCellType.Empty || cell.Value.Kind != ExcelValueKind.Text
                        || ExcelValueFormatter.Layout(_document, r, c, left, _version) is not { } shown
                        || shown.Alignment == ExcelAlignment.Right)
                    {
                        continue;
                    }

                    int width = shown.Alignment == ExcelAlignment.Fill
                        ? TextWidth(cell.Value.Text, cell.Bold ? 1 : 0) + (cell.Italic ? _font?.ItalicExtra ?? 0 : 0)
                        : shown.Width;
                    int run = width + 2;
                    if (shown.Alignment == ExcelAlignment.Center)
                    {
                        run = (run + ColumnWidth(c)) >> 1;
                    }

                    int end = c;
                    while ((run -= ColumnWidth(end)) > 0 && end < ExcelCellGrid.MaxColumns - 1)
                    {
                        end++;
                    }

                    columns = Math.Max(columns, end + 1);
                }
            }
        }

        return (rows, columns);
    }

    /// <summary>Records a page as Excel 1.00 draws it for printing (51.21).</summary>
    public byte[] Record(ExcelPrintPage page, string title, DateTime time)
    {
        var port = new PictureRecorder();
        var state = _document.State;

        // The cells' rectangle: below and right of the printable rectangle's corner, as wide as the row headings, the
        // title columns and the page's columns and as tall as the headings' row, the title rows and the page's rows.
        int titleWidth = TitleWidth();
        int width = _headingWidth + titleWidth;
        for (int c = page.FirstColumn; c <= page.LastColumn; c++)
        {
            width += ColumnWidth(c);
        }

        int titleRows = _titleRows is { } t ? t.Last - t.First + 1 : 0;
        int height = ((_headings ? 1 : 0) + titleRows + page.LastRow - page.FirstRow + 1) * _rowHeight;
        var pane = new QdRect(Printable.Top + 1, Printable.Left + 1, Printable.Top + 1 + height, Printable.Left + 1 + width);

        port.TextFont(state.StandardFont);
        port.TextSize(state.StandardFontSize);
        HeaderOrFooter(port, _header, true, page.Number, title, time);

        // The frame round the cells, before and after them, when gridlines or headings print.
        var frame = pane with { Top = pane.Top - 1, Left = pane.Left - 1 };
        port.ClipRect(frame);
        bool framed = _gridlines || _headings;
        if (framed)
        {
            port.FrameRect(frame);
        }

        // The titles make panes, as a split window's: the title rows above the page's rows and the title columns left
        // of its columns, drawn top left, top right, bottom left, bottom right, the upper ones with the column
        // headings and the left ones with the row headings.
        int splitV = pane.Top + ((_headings ? 1 : 0) + titleRows) * _rowHeight;
        int splitH = pane.Left + _headingWidth + titleWidth;
        bool across = _titleRows is not null, down = _titleColumns is not null;
        for (int i = 0; i < 4; i++)
        {
            bool lower = i >= 2, right = (i & 1) != 0;
            if ((lower && !across) || (right && !down))
            {
                continue;
            }

            var rect = new QdRect(lower ? splitV : pane.Top, right ? splitH : pane.Left,
                across && !lower ? splitV : pane.Bottom, down && !right ? splitH : pane.Right);
            var (firstRow, lastRow) = across && !lower ? _titleRows!.Value : (page.FirstRow, page.LastRow);
            var (firstColumn, lastColumn) = down && !right ? _titleColumns!.Value : (page.FirstColumn, page.LastColumn);
            DrawPane(port, rect, new ExcelPrintPage(page.Number, firstRow, lastRow, firstColumn, lastColumn), rowHeadings: _headings && !right, columnHeadings: _headings && !lower);
        }

        if (framed)
        {
            port.ClipRect(frame);
            port.FrameRect(frame);
        }

        HeaderOrFooter(port, _footer, false, page.Number, title, time);
        return port.ToPicture(Page);
    }

    // The header or footer (51.2b–51.2e): a band as tall as the standard font's ascent + descent + 1 at the top or
    // foot of the header area, its text in up to three sections.
    private void HeaderOrFooter(PictureRecorder port, string? text, bool header, int pageNumber, string title, DateTime time)
    {
        if (text is null)
        {
            return;
        }

        int bandHeight = _ascent + _descent + 1;
        var band = header
            ? HeaderArea with { Bottom = HeaderArea.Top + bandHeight }
            : HeaderArea with { Top = HeaderArea.Bottom - bandHeight };

        // The codes: &L, &C and &R end the section so far and start one aligned left, centred or right, plain again;
        // &B and &I make the whole section bold or italic; &P is the page number, &F the window's title, &D and &T
        // the date and time; && is an &. Other letters after & are dropped. Sections start centred.
        port.TextFace(0);
        var section = new StringBuilder();
        char alignment = 'C';
        int face = 0;
        for (int i = 0; i < text.Length; i++)
        {
            if (section.Length >= 255)
            {
                break;
            }

            char c = text[i];
            if (c != '&' || i == text.Length - 1)
            {
                section.Append(c);
                continue;
            }

            char code = char.ToUpperInvariant(text[++i]);
            switch (code)
            {
                case '&':
                    section.Append('&');
                    break;
                case 'B':
                    face |= 1;
                    break;
                case 'I':
                    face |= 2;
                    break;
                case 'L' or 'C' or 'R':
                    Section(port, band, section.ToString(), alignment, face);
                    section.Clear();
                    alignment = code;
                    face = 0;
                    break;
                case 'P':
                    if (section.Length < 250)
                    {
                        section.Append(pageNumber.ToString(CultureInfo.InvariantCulture));
                    }

                    break;
                case 'F':
                    Append(section, title);
                    break;
                case 'D':
                    Append(section, time.ToString("M/d/yy", CultureInfo.InvariantCulture));
                    break;
                case 'T':
                    Append(section, time.ToString("h:mm tt", CultureInfo.InvariantCulture));
                    break;
            }
        }

        Section(port, band, section.ToString(), alignment, face);
    }

    private static void Append(StringBuilder section, string text) => section.Append(text.AsSpan(0, Math.Min(text.Length, 255 - section.Length)));

    // One section: clipped to the band, 2 pixels in from its left or right edge or centred, on a baseline one ascent
    // below its top (51.2d, 51.2e).
    private void Section(PictureRecorder port, QdRect band, string text, char alignment, int face)
    {
        port.ClipRect(band);
        port.TextFace(face);
        int width = TextWidth(text, face);
        int x = alignment switch
        {
            'L' => 2,
            'R' => band.Width - width - 2,
            _ => (band.Width - width) / 2,
        };

        port.MoveTo(band.Left + x, band.Top + _ascent);
        DrawString(port, text, face);
    }

    // DrawText through the patch the System on Excel 1.00's Data disk puts in front of StdText: text of more than 16
    // characters goes in pieces of 48 (16 from size 14 up), each from where the last ended, and a piece wholly left or
    // right of the clip is left out.
    private void DrawString(PictureRecorder port, string text, int face)
    {
        if (text.Length <= 16)
        {
            port.DrawText(text, TextWidth(text, face));
            return;
        }

        int piece = _document.State.StandardFontSize >= 14 ? 16 : 48;
        int h = port.PenH, v = port.PenV;
        var clip = port.Clip;
        for (int start = 0; start < text.Length; start += piece)
        {
            var part = text.AsSpan(start, Math.Min(piece, text.Length - start));
            int end = h + TextWidth(part, face);
            if (Math.Min(end, clip.Right) >= Math.Max(h, clip.Left))
            {
                port.MoveTo(h, v);
                port.DrawText(part, end - h);
            }

            h = end;
        }

        port.MoveTo(h, v);
    }

    // TextWidth in the standard font: bold adds a pixel a character; italic adds nothing.
    private int TextWidth(ReadOnlySpan<char> text, int face)
        => _font?.Width(text, (face & 1) != 0) ?? text.Length * Math.Max(1, (int)_document.State.DigitWidth);

    // The pane's drawing as 09.02 does it when printing: the row headings, the column headings, the gridlines and
    // borders (09.03), then the cells a row at a time.
    private void DrawPane(PictureRecorder port, QdRect pane, ExcelPrintPage page, bool rowHeadings, bool columnHeadings)
    {
        port.ClipRect(pane);
        port.PenPat(PictureRecorder.Black);
        port.PenMode(PictureRecorder.PatOr);
        int left = pane.Left, top = pane.Top;
        int headingRow = columnHeadings ? _rowHeight : 0;

        if (rowHeadings)
        {
            // The row headings: a line down their right edge, a line under the column headings' row and under each
            // row, and each row's number in bold, centred.
            port.TextFace(1);
            port.MoveTo(_headingWidth + left - 1, top - 1);
            port.Line(0, pane.Bottom - top);
            int stripRight = left + _headingWidth - 1;
            port.ClipRect(pane with { Right = stripRight });
            int rowTop = top + headingRow;
            port.MoveTo(left, rowTop - 1);
            port.Line(_headingWidth - 2, 0);
            Span<char> number = stackalloc char[6];
            for (int r = page.FirstRow; r <= page.LastRow; r++)
            {
                (r + 1).TryFormat(number, out int length);
                var digits = number[..length];
                int w = TextWidth(digits, 1);
                port.MoveTo((left + stripRight - w) >> 1, rowTop + _ascent);
                port.DrawText(digits, w);
                rowTop += _rowHeight;
                port.MoveTo(left, rowTop - 1);
                port.Line(_headingWidth - 2, 0);
            }

            left += _headingWidth;
            port.ClipRect(pane);
        }

        if (columnHeadings)
        {
            // The column headings: a line under them, and each column's letter in bold, centred, clipped to the column
            // less its right gridline, then a line down that gridline (09.0c).
            port.MoveTo(left - 1, top + _rowHeight - 1);
            port.Line(pane.Right - left, 0);
            port.TextFace(1);
            Span<char> name = stackalloc char[2];
            int x = left;
            for (int c = page.FirstColumn; c <= page.LastColumn; c++)
            {
                int w = ColumnWidth(c);
                if (w == 0)
                {
                    continue;
                }

                var cell = new QdRect(top, x, top + _rowHeight - 1, x + w - 1).Intersect(pane);
                if (!cell.IsEmpty)
                {
                    port.ClipRect(cell);
                    int length = ColumnName(c, name);
                    int textWidth = TextWidth(name[..length], 1);
                    port.MoveTo(x + Math.Max(0, (w - 1 - textWidth) / 2), top + _ascent);
                    port.DrawText(name[..length], textWidth);
                    port.ClipRect(pane);
                    port.MoveTo(x + w - 1, top);
                    port.Line(0, _rowHeight - 2);
                }

                x += w;
            }

            top += _rowHeight;
        }

        // The cells' area, from the gridline before it. Excel means to intersect it with the pane, but the region it
        // intersects with is the same one, so the clip is the area itself.
        var cells = new QdRect(top, left, pane.Bottom, pane.Right);
        port.ClipRect(new QdRect(cells.Top - 1, cells.Left - 1, cells.Bottom, cells.Right));
        DrawGridlinesAndBorders(port, cells, page);
        port.ClipRect(pane);

        port.PenMode(PictureRecorder.PatCopy);
        port.TextFace(0);
        port.TextMode(1);
        DrawCells(port, pane, cells, page);
        port.PenNormal();
    }

    // 09.03 when printing: a grey line along each row's bottom and each column's right edge when gridlines print,
    // then each cell's borders, left, right, top and bottom, in black.
    private void DrawGridlinesAndBorders(PictureRecorder port, QdRect cells, ExcelPrintPage page)
    {
        // A hidden first column moves the start back to the visible column before it, and a hidden last column moves
        // the end on to the visible column after it.
        int first = page.FirstColumn, last = page.LastColumn, start = cells.Left, end = cells.Right;
        while (ColumnWidth(first) == 0 && first > 0)
        {
            start -= ColumnWidth(--first);
        }

        while (ColumnWidth(last) == 0 && last < ExcelCellGrid.MaxColumns - 1)
        {
            end += ColumnWidth(++last);
        }

        if (_gridlines)
        {
            port.PenPat(PictureRecorder.Gray);
            int y = cells.Top + _rowHeight - 1;
            for (int r = page.FirstRow; r <= page.LastRow; r++, y += _rowHeight)
            {
                port.MoveTo(start, y);
                port.LineTo(end, y);
            }

            int x = start;
            for (int c = first; c <= last; c++)
            {
                int w = ColumnWidth(c);
                if (w == 0)
                {
                    continue;
                }

                x += w;
                port.MoveTo(x - 1, cells.Top);
                port.LineTo(x - 1, cells.Bottom);
            }
        }

        // The borders go a column at a time, down each column, each cell's left, right, top and bottom. Excel 1.00 and
        // 1.03 draw each as they come; Excel 1.5 gathers them into lines first (09.05 in 1.5): a list of vertical
        // lines by x and one of horizontal lines by y, each line one stretch that a touching or overlapping border
        // extends and any other replaces, drawing the old one. A list holds 25 vertical or 60 horizontal lines and
        // draws its first to make room. At the end the vertical lines are drawn left to right, then the horizontal
        // ones top to bottom.
        var vertical = _version >= ExcelVersion.Excel150 ? new BorderLines(port, true, 25) : null;
        var horizontal = _version >= ExcelVersion.Excel150 ? new BorderLines(port, false, 60) : null;
        var grid = _document.Cells;
        int left = cells.Left;
        for (int c = page.FirstColumn; c <= page.LastColumn && c < grid.ColumnCount; c++)
        {
            int w = ColumnWidth(c);
            if (w == 0)
            {
                continue;
            }

            int rowTop = cells.Top;
            for (int r = page.FirstRow; r <= page.LastRow && r < grid.RowCount; r++, rowTop += _rowHeight)
            {
                grid.GetWords(r, c, out _, out _, out ushort attributes);
                if ((attributes & 0x3C) == 0)
                {
                    continue;
                }

                port.PenPat(PictureRecorder.Black);
                int right = left + w - 1, bottom = rowTop + _rowHeight - 1;
                if (CellWords.Has(attributes, CellWords.LeftBorderBit))
                {
                    Edge(true, left - 1, rowTop - 1, bottom);
                }

                if (CellWords.Has(attributes, CellWords.RightBorderBit))
                {
                    Edge(true, right, rowTop - 1, bottom);
                }

                if (CellWords.Has(attributes, CellWords.TopBorderBit))
                {
                    Edge(false, rowTop - 1, left - 1, right);
                }

                if (CellWords.Has(attributes, CellWords.BottomBorderBit))
                {
                    Edge(false, bottom, left - 1, right);
                }
            }

            left += w;
        }

        vertical?.Flush();
        horizontal?.Flush();

        // A border line along `key` from `start` to `end`: drawn at once, or gathered.
        void Edge(bool down, int key, int start, int end)
        {
            if ((down ? vertical : horizontal) is { } lines)
            {
                lines.Add(key, start, end);
            }
            else if (down)
            {
                port.MoveTo(key, start);
                port.Line(0, end - start);
            }
            else
            {
                port.MoveTo(start, key);
                port.Line(end - start, 0);
            }
        }
    }

    // Excel 1.5's lists of border lines, kept in order of their x (vertical) or y (horizontal).
    private sealed class BorderLines(PictureRecorder port, bool vertical, int capacity)
    {
        private readonly List<(int Key, int Start, int End)> _lines = [];

        public void Add(int key, int start, int end)
        {
            int i = 0;
            while (i < _lines.Count && _lines[i].Key < key)
            {
                i++;
            }

            if (i < _lines.Count && _lines[i].Key == key)
            {
                var (_, oldStart, oldEnd) = _lines[i];
                if (end > oldEnd)
                {
                    if (start > oldEnd)
                    {
                        Draw(_lines[i]);
                        oldStart = start;
                    }

                    _lines[i] = (key, oldStart, end);
                }
                else if (start < oldStart)
                {
                    if (end < oldStart)
                    {
                        Draw(_lines[i]);
                        oldEnd = end;
                    }

                    _lines[i] = (key, start, oldEnd);
                }

                return;
            }

            if (_lines.Count == capacity)
            {
                Draw(_lines[0]);
                _lines.RemoveAt(0);
                i = Math.Max(0, i - 1);
            }

            _lines.Insert(i, (key, start, end));
        }

        public void Flush()
        {
            foreach (var line in _lines)
            {
                Draw(line);
            }

            _lines.Clear();
        }

        private void Draw((int Key, int Start, int End) line)
        {
            if (vertical)
            {
                port.MoveTo(line.Key, line.Start);
                port.LineTo(line.Key, line.End);
            }
            else
            {
                port.MoveTo(line.Start, line.Key);
                port.LineTo(line.End, line.Key);
            }
        }
    }

    // The cells, a row at a time, left to right, with the nearest cell beyond each edge whose text runs onto the page
    // (19.07). A cell whose text does not fit its column, or a Fill, is clipped to its row across the pane (19.08).
    // Under each text the vertical gridlines it covers are rubbed out with white lines (19.06).
    private void DrawCells(PictureRecorder port, QdRect pane, QdRect cells, ExcelPrintPage page)
    {
        var grid = _document.Cells;
        var lefts = new int[ExcelCellGrid.MaxColumns + 2];
        for (int c = 0; c <= ExcelCellGrid.MaxColumns; c++)
        {
            lefts[c + 1] = lefts[c] + ColumnWidth(c);
        }

        int offset = cells.Left - lefts[page.FirstColumn];
        int rowTop = cells.Top;
        bool boldDigits = false;
        for (int r = page.FirstRow; r <= page.LastRow; r++, rowTop += _rowHeight)
        {
            if (r >= grid.RowCount)
            {
                continue;
            }

            // The rubbing out goes along the row's gridlines from the first visible column's.
            int gridColumn = page.FirstColumn;
            while (gridColumn < page.LastColumn && ColumnWidth(gridColumn) == 0)
            {
                gridColumn++;
            }

            int gridX = cells.Left + ColumnWidth(gridColumn) - 1;
            var row = new RowCursor(gridColumn, gridX);

            int before = page.FirstColumn - 1;
            while (before >= 0 && (grid.GetCellType(r, before) == ExcelCellType.Empty || ColumnWidth(before) == 0))
            {
                before--;
            }

            int after = page.LastColumn + 1;
            while (after < Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns) && (grid.GetCellType(r, after) == ExcelCellType.Empty || ColumnWidth(after) == 0))
            {
                after++;
            }

            if (before >= 0)
            {
                DrawCell(port, pane, cells, page, r, before, rowTop, offset, lefts, ref row, ref boldDigits, visible: false);
            }

            for (int c = page.FirstColumn; c <= page.LastColumn; c++)
            {
                DrawCell(port, pane, cells, page, r, c, rowTop, offset, lefts, ref row, ref boldDigits, visible: true);
            }

            if (after < Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns))
            {
                DrawCell(port, pane, cells, page, r, after, rowTop, offset, lefts, ref row, ref boldDigits, visible: false);
            }
        }
    }

    // Where the rubbing out has got to along a row: a column and its right gridline.
    private record struct RowCursor(int Column, int X);

    private void DrawCell(PictureRecorder port, QdRect pane, QdRect cells, ExcelPrintPage page, int row, int column, int rowTop, int offset, int[] lefts,
        ref RowCursor cursor, ref bool boldDigits, bool visible)
    {
        var grid = _document.Cells;
        if (row >= grid.RowCount || column >= grid.ColumnCount || ColumnWidth(column) == 0)
        {
            return;
        }

        grid.GetWords(row, column, out ushort word0, out ushort word1, out ushort attributes);
        bool bold = CellWords.Has(attributes, CellWords.BoldBit), italic = CellWords.Has(attributes, CellWords.ItalicBit);
        var display = _formulas
            ? FormulaDisplay(new ExcelCellRef(grid, row, column, word0, word1, word2: attributes), lefts[column], bold)
            : ExcelValueFormatter.Layout(_document, row, column, lefts[column], _version, boldDigits);

        // Excel 1.00's digit width after a bold TRUE, FALSE or error (docs/Display.md).
        if (bold && _version < ExcelVersion.Excel103 && CellWords.Type(word1) == ExcelCellType.BooleanOrError && (visible || display is { } d && d.ClipLeft + offset < cells.Right && d.ClipRight + offset > cells.Left))
        {
            boldDigits = true;
        }

        if (display is not { } shown)
        {
            return;
        }

        int x = shown.X + offset;
        int cellLeft = lefts[column] + offset, cellWidth = ColumnWidth(column);
        bool clipped = shown.Alignment == ExcelAlignment.Fill || cellWidth - 2 <= shown.Width;
        if (!visible && (!clipped || shown.ClipRight + offset <= cells.Left || shown.ClipLeft + offset >= cells.Right))
        {
            return;
        }

        port.TextFace((bold ? 1 : 0) | (italic ? 2 : 0));
        if (clipped)
        {
            // The row, from the nearest cell with a value on the left to the nearest on the right, or the cells'
            // edges (19.04, 19.05): both sides whatever the alignment, and on the right past the page. Hidden columns let
            // text through, and on the right a Fill runs on only over blank Fill cells.
            bool fill = shown.Alignment == ExcelAlignment.Fill;
            int runLeft = cells.Left, runRight = cells.Right;
            if (_formulas)
            {
                // A formula never runs on: it is cut off at its own cell.
                runLeft = cellLeft;
                runRight = cellLeft + cellWidth - 1;
            }
            else
            {
                for (int c = column - 1; c >= page.FirstColumn; c--)
                {
                    if (!Passes(row, c))
                    {
                        runLeft = lefts[c + 1] + offset;
                        break;
                    }
                }

                for (int c = column + 1; c < Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns); c++)
                {
                    if (!Passes(row, c, fill))
                    {
                        runRight = Math.Min(runRight, lefts[c] + offset - 1);
                        break;
                    }
                }
            }

            port.ClipRect(new QdRect(rowTop, Math.Max(runLeft, cells.Left), rowTop + _rowHeight, runRight).Intersect(pane));
        }

        // The gridlines under the text, from its start to its end or the stretch's last gridline.
        int end = Math.Min(x + shown.Width, shown.ClipRight + offset);
        var clip = port.Clip;
        while (cursor.X < x && cursor.Column < ExcelCellGrid.MaxColumns - 1)
        {
            cursor.Column++;
            cursor.X += ColumnWidth(cursor.Column);
        }

        while (cursor.X < end && cursor.Column <= ExcelCellGrid.MaxColumns - 1)
        {
            if (cursor.X >= clip.Left && cursor.X < clip.Right)
            {
                port.PenPat(PictureRecorder.White);
                port.MoveTo(cursor.X, rowTop);
                port.Line(0, _rowHeight - 2);
            }

            do
            {
                cursor.Column++;
            }
            while (ColumnWidth(cursor.Column) == 0 && cursor.Column <= ExcelCellGrid.MaxColumns - 1);

            cursor.X += ColumnWidth(cursor.Column);
        }

        port.MoveTo(x, rowTop + _ascent);
        DrawString(port, shown.Text, bold ? 1 : 0);
        if (clipped)
        {
            port.ClipRect(pane);
        }
    }

    // Whether text running on passes over a cell: a blank one, or any in a hidden column; for a Fill, a blank one
    // that is Fill aligned too.
    private bool Passes(int row, int column, bool fill = false) => ColumnWidth(column) == 0
        || (_document.Cells.GetCellType(row, column) == ExcelCellType.Empty && (!fill || _document.Cells.GetAlignment(row, column) == ExcelAlignment.Fill));

    // With formulas shown, every cell shows what was typed into it, from 2 pixels into its own (doubled) column.
    private ExcelCellDisplay? FormulaDisplay(ExcelCellRef cell, int left, bool bold)
    {
        if (cell.Type == ExcelCellType.Empty)
        {
            return null;
        }

        string text = cell.Type is ExcelCellType.Formula or ExcelCellType.NumericFormula
            ? cell.GetCell().Formula!.ToText(_document)
            : cell.Value.Kind == ExcelValueKind.Number ? ExcelValueFormatter.FormatGeneral(cell.Value.Number) : cell.Value.ToString();
        int width = ColumnWidth(cell.Column);
        return new ExcelCellDisplay(text, ExcelAlignment.Left, left + 2, TextWidth(text, bold ? 1 : 0), left, left + width - 1);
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
}
