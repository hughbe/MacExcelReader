using System.Buffers;
using System.Globalization;
using MacExcelReader.Internal;

namespace MacExcelReader.Rendering;

// How Excel 1.00 prints to a TTY printer (docs/Display.md, "TTY printing"): each page as lines of plain text in
// characters, sent straight to the serial port.
internal sealed partial class ExcelPrintLayout
{
    // The TTY settings Excel uses for a document with no print record (6d.07); Page Setup's own defaults, which a
    // record holds, have a left margin of 9.
    private const short TtyDefaultLeftMargin = 10, TtyDefaultWidth = 80, TtyDefaultTopMargin = 4, TtyDefaultLength = 57;

    // A header needs two lines of the top margin: its own and the blank one below it (6d.07).
    private const int HeaderLines = 2;

    // The longest a header or footer section grows by &p (51.2c), and how far a text value from a column beyond those
    // printed is looked for (6d.02).
    private const int SectionLimit = 250, RunLimit = 255;

    private const byte Space = (byte)' ', Ampersand = (byte)'&', Backslash = (byte)'\\', Caret = (byte)'^';

    // The highest character a TTY printer is sent from a cell; the others print as spaces (6d.02).
    private const byte LastAscii = 127;

    private readonly bool _tty;
    private readonly short _ttyLeft, _ttyWidth, _ttyTop, _ttyLength;
    private readonly string? _ttyMessage;

    // A column's width as it prints: its characters on a TTY printer (51.27), and twice its width when the window shows
    // formulas.
    private int PrintedWidth(int column) => _tty ? TtyColumnWidth(column) : ColumnWidth(column);

    private int TtyColumnWidth(int column) => PrintNames.TtyCharacters(ColumnWidth(column), _document.State.DigitWidth);

    // The row headings' width in characters (6d.08): one more than the digits of the last row number the pages could
    // reach, the sheet's rows rounded up to whole pages, and at least 3.
    private int TtyHeadingWidth()
    {
        if (!_headings)
        {
            return 0;
        }

        int titleRows = _titleRows is { } t ? t.Last - t.First + 1 : 0;
        int rowsPerPage = Math.Max(1, _ttyLength - 1 - titleRows);
        int last = ((_document.Cells.RowCount - 1) / rowsPerPage + 1) * rowsPerPage;
        int width = 3;
        for (int power = 100; last >= power && power < int.MaxValue / 10; power *= 10)
        {
            width++;
        }

        return width;
    }

    /// <summary>
    /// What Excel sends a TTY printer for a print job (51.07): the printer message, then every page in turn for each copy.
    /// </summary>
    public byte[] PrintTty(IReadOnlyList<ExcelPrintPage> pages, int copies, string title, DateTime time)
    {
        var output = new ArrayBufferWriter<byte>();
        byte[] lineEnd = "\n\r"u8.ToArray(), pageEnd = "\f\r"u8.ToArray();
        if (_ttyMessage is { } message)
        {
            byte[] text = MacRoman.GetBytes(message);
            int index = 0;
            output.Write(ExpandMessage(text, ref index, nested: false, ref lineEnd, ref pageEnd));
        }

        for (int copy = 0; copy < copies; copy++)
        {
            foreach (var page in pages)
            {
                WriteTtyPage(output, page, title, time, lineEnd, pageEnd);
            }
        }

        return output.WrittenSpan.ToArray();
    }

    // The printer message as sent (6d.05): \ and up to four decimal digits, \h and hex or \o and octal ones for the
    // character with that code, ^ and a character for its control character, and &l or &p followed by the text that
    // ends each line or each page from then on, up to the next &l or &p, which is passed over.
    private static byte[] ExpandMessage(ReadOnlySpan<byte> text, ref int index, bool nested, ref byte[] lineEnd, ref byte[] pageEnd)
    {
        const int MostDigits = 4;
        var result = new List<byte>();
        while (index < text.Length)
        {
            byte c = text[index++];
            switch (c)
            {
                case Backslash when index < text.Length:
                {
                    int radix = 10;
                    byte next = text[index++];
                    if (next is (byte)'H' or (byte)'h' or (byte)'O' or (byte)'o')
                    {
                        radix = next is (byte)'H' or (byte)'h' ? 16 : 8;
                        if (index >= text.Length)
                        {
                            break;
                        }

                        next = text[index++];
                    }

                    // The first digit is taken as its character less '0', so a hex letter there counts as more than 9.
                    if (IsDigit(next, radix, out _))
                    {
                        int value = next - '0';
                        for (int digits = 1; digits < MostDigits && index < text.Length; digits++)
                        {
                            if (!IsDigit(text[index], radix, out int digit))
                            {
                                break;
                            }

                            value = value * radix + digit;
                            index++;
                        }

                        next = (byte)value;
                    }

                    result.Add(next);
                    break;
                }

                case Caret when index < text.Length:
                    result.Add((byte)(text[index++] - '@'));
                    break;
                case Ampersand when index < text.Length:
                {
                    byte code = text[index++];
                    if (code is not ((byte)'L' or (byte)'l' or (byte)'P' or (byte)'p'))
                    {
                        result.Add(Ampersand);
                        result.Add(code);
                        break;
                    }

                    if (nested)
                    {
                        return [.. result];
                    }

                    byte[] ending = ExpandMessage(text, ref index, nested: true, ref lineEnd, ref pageEnd);
                    if (code is (byte)'L' or (byte)'l')
                    {
                        lineEnd = ending;
                    }
                    else
                    {
                        pageEnd = ending;
                    }

                    break;
                }

                default:
                    result.Add(c);
                    break;
            }
        }

        return [.. result];

        // A digit in the radix (6d.06): 0 to 9 whatever the radix, and in hex A to F in either case.
        static bool IsDigit(byte c, int radix, out int digit)
        {
            digit = c - '0';
            if (char.IsAsciiDigit((char)c))
            {
                return true;
            }

            int letter = (c & 0xDF) - 7 - '0';
            if (radix == 16 && letter is >= 10 and <= 15)
            {
                digit = letter;
                return true;
            }

            return false;
        }
    }

    // A page (6d.07): the top margin, with the header on its last line but one when it has room; the headings' line, the
    // title rows and the page's rows; blank lines down to the print length and one more, and the footer; then the page
    // end.
    private void WriteTtyPage(ArrayBufferWriter<byte> output, ExcelPrintPage page, string title, DateTime time, byte[] lineEnd, byte[] pageEnd)
    {
        int top = _ttyTop;
        bool header = !string.IsNullOrEmpty(_header);
        for (; top > (header ? HeaderLines : 0); top--)
        {
            output.Write(lineEnd);
        }

        if (top == HeaderLines)
        {
            output.Write(TtyHeaderLine(_header!, page.Number, title, time));
        }

        for (; top > 0; top--)
        {
            output.Write(lineEnd);
        }

        int lines = 0;
        if (_headings)
        {
            WriteTtyLines(output, -1, -1, page, lineEnd);
            lines++;
        }

        if (_titleRows is { } titles)
        {
            WriteTtyLines(output, titles.First, titles.Last, page, lineEnd);
            lines += titles.Last - titles.First + 1;
        }

        WriteTtyLines(output, page.FirstRow, page.LastRow, page, lineEnd);
        lines += page.LastRow - page.FirstRow + 1;
        if (!string.IsNullOrEmpty(_footer))
        {
            for (; lines <= _ttyLength; lines++)
            {
                output.Write(lineEnd);
            }

            output.Write(TtyHeaderLine(_footer, page.Number, title, time));
        }

        output.Write(pageEnd);
    }

    // A header or footer line (51.2c): the left margin and the print width, each section placed at the left, in the
    // middle or at the right of the width, a later one over an earlier.
    private byte[] TtyHeaderLine(string text, int pageNumber, string title, DateTime time)
    {
        const int LineLimit = 256;
        Span<byte> line = stackalloc byte[LineLimit];
        line.Fill(Space);
        var section = new List<byte>();
        char alignment = 'C';
        byte[] bytes = MacRoman.GetBytes(text);
        for (int i = 0; i < bytes.Length; i++)
        {
            // The section stops growing once it fills the width.
            if (section.Count == _ttyWidth)
            {
                break;
            }

            if (bytes[i] != Ampersand || i + 1 >= bytes.Length)
            {
                section.Add(bytes[i]);
                continue;
            }

            char code = char.ToUpperInvariant((char)bytes[++i]);
            switch (code)
            {
                case '&':
                    section.Add(Ampersand);
                    break;
                case 'P' when section.Count < SectionLimit:
                    Append(section, pageNumber.ToString(CultureInfo.InvariantCulture));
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
                case 'L' or 'C' or 'R':
                    Place(line, section, alignment);
                    section.Clear();
                    alignment = code;
                    break;
            }
        }

        Place(line, section, alignment);
        return line[..Math.Clamp(_ttyLeft + _ttyWidth, 0, LineLimit)].ToArray();

        static void Append(List<byte> section, string text)
        {
            byte[] bytes = MacRoman.GetBytes(text);
            section.AddRange(bytes.AsSpan(0, Math.Min(bytes.Length, 255 - section.Count)));
        }

        void Place(Span<byte> line, List<byte> section, char alignment)
        {
            int offset = _ttyLeft + alignment switch
            {
                'L' => 0,
                'R' => _ttyWidth - section.Count,
                _ => (_ttyWidth - section.Count) / 2,
            };

            for (int i = 0; i < section.Count; i++)
            {
                if ((uint)(offset + i) < (uint)line.Length)
                {
                    line[offset + i] = section[i];
                }
            }
        }
    }

    // The lines of rows first to last (6d.09), or with first −1 the headings' line: the left margin, the row number in
    // the headings' width, the title columns and the page's columns.
    private void WriteTtyLines(ArrayBufferWriter<byte> output, int first, int last, ExcelPrintPage page, byte[] lineEnd)
    {
        int headingWidth = TtyHeadingWidth();
        int titleStart = _ttyLeft + headingWidth, bandStart = titleStart;
        if (_titleColumns is { } titles)
        {
            for (int c = titles.First; c <= titles.Last; c++)
            {
                bandStart += TtyColumnWidth(c);
            }
        }

        int length = bandStart;
        for (int c = page.FirstColumn; c <= page.LastColumn; c++)
        {
            length += TtyColumnWidth(c);
        }

        var line = new byte[Math.Max(0, length)];
        for (int row = first; row <= last; row++)
        {
            line.AsSpan().Fill(Space);
            if (row < 0)
            {
                if (_titleColumns is { } t)
                {
                    TtyColumnNames(line.AsSpan(titleStart), t.First, t.Last);
                }

                TtyColumnNames(line.AsSpan(bandStart), page.FirstColumn, page.LastColumn);
            }
            else
            {
                if (_headings)
                {
                    string number = (row + 1).ToString(CultureInfo.InvariantCulture);
                    for (int i = 0; i < number.Length && _ttyLeft + i < line.Length; i++)
                    {
                        line[_ttyLeft + i] = (byte)number[i];
                    }
                }

                if (_titleColumns is { } t)
                {
                    TtyRow(line.AsSpan(titleStart), row, t.First, t.Last);
                }

                TtyRow(line.AsSpan(bandStart), row, page.FirstColumn, page.LastColumn);
            }

            output.Write(line);
            output.Write(lineEnd);
        }
    }

    // The column letters, or numbers in R1C1 style, each in the middle of its column and cut to one less than its width
    // (6d.04).
    private void TtyColumnNames(Span<byte> line, int first, int last)
    {
        Span<char> name = stackalloc char[3];
        int start = 0;
        for (int c = first; c <= last; c++)
        {
            int width = TtyColumnWidth(c);
            if (width == 0)
            {
                continue;
            }

            int length = _document.State.ReferenceStyle == ExcelReferenceStyle.R1C1
                ? ((c + 1).TryFormat(name, out int written, default, CultureInfo.InvariantCulture) ? written : 0)
                : ColumnName(c, name);
            length = Math.Min(length, width - 1);
            int x = (start + start + width - length - 1) >> 1;
            for (int i = 0; i < length && x + i < line.Length; i++)
            {
                if (x + i >= 0)
                {
                    line[x + i] = (byte)name[i];
                }
            }

            start += width;
        }
    }

    // A cell's text as it waits to be placed (6d.02): its alignment and its column's start and end, in characters from the
    // first column's start.
    private record struct TtyText(byte[] Text, ExcelAlignment Alignment, int Start, int End);

    // A row's cells in columns first to last (6d.02), into the line from the first column's start. Text runs on over
    // blank cells to the right, and when not aligned left back over blank cells to the end of the last cell with a
    // value, from a column before the first (6d.03) or after the last; a Fill repeats over blank Fill cells; values are
    // fitted into their column less a character; a later text goes over an earlier one's run. In the formulas view each
    // cell shows its formula, cut off at its column. Characters past 127 print as spaces.
    private void TtyRow(Span<byte> line, int row, int first, int last)
    {
        var grid = _document.Cells;
        int columns = Math.Min(grid.ColumnCount, ExcelCellGrid.MaxColumns);
        int end = 0, limit = 0, lastEnd = 0;
        TtyText? pending = _formulas ? null : RunIn(row, first);
        int c = first;
        for (; c <= Math.Min(last, columns - 1); c++)
        {
            int width = TtyColumnWidth(c);
            if (width == 0)
            {
                continue;
            }

            if (row >= grid.RowCount || grid.GetCellType(row, c) == ExcelCellType.Empty)
            {
                if (pending is { Alignment: ExcelAlignment.Fill } fill && Alignment(row, c) != ExcelAlignment.Fill)
                {
                    Place(line, fill, end, limit);
                    pending = null;
                    limit = lastEnd;
                }

                end += width;
                continue;
            }

            if (pending is { } waiting)
            {
                Place(line, waiting, end, limit);
                pending = null;
            }

            limit = lastEnd;
            end += width;
            int start = end - width;
            lastEnd = end;
            grid.GetWords(row, c, out ushort word0, out ushort word1, out ushort word2);
            var cell = new ExcelCellRef(grid, row, c, word0, word1, word2);
            if (_formulas)
            {
                byte[] formula = MacRoman.GetBytes(ExcelValueFormatter.FormatFormulaView(cell, _document, _version, _language));
                Write(line, formula, start, Math.Min(formula.Length, end - start));
                limit = end;
                continue;
            }

            var value = cell.Value;
            if (value.Kind == ExcelValueKind.Text)
            {
                // Excel 1.5 holds text to its column on the left, as it does values (74.02 in 1.5).
                pending = new TtyText(MacRoman.GetBytes(value.Text), cell.Alignment, start, end);
                if (_version >= ExcelVersion.Excel150)
                {
                    limit = start;
                }

                continue;
            }

            pending = Fitted(cell, value, start, end, width - 1);
            limit = start;
        }

        for (; c <= last; c++)
        {
            end += TtyColumnWidth(c);
        }

        if (pending is { Alignment: ExcelAlignment.Fill } running)
        {
            // A Fill at the end runs on over blank Fill cells past the last column.
            for (int stop = end + RunLimit; c < ExcelCellGrid.MaxColumns && end < stop; c++)
            {
                int width = TtyColumnWidth(c);
                if (width != 0)
                {
                    if (row < grid.RowCount && c < columns && grid.GetCellType(row, c) != ExcelCellType.Empty || Alignment(row, c) != ExcelAlignment.Fill)
                    {
                        break;
                    }

                    end += width;
                }
            }

            pending = running;
        }

        if (pending is { } left)
        {
            Place(line, left, end, limit);
            limit = lastEnd;
        }

        if (limit < end && !_formulas)
        {
            // Text from a column after the last runs back in when it reaches.
            int columnEnd = end;
            for (int stop = end + RunLimit; c < columns && columnEnd < stop; c++)
            {
                int width = TtyColumnWidth(c);
                if (width == 0)
                {
                    continue;
                }

                columnEnd += width;
                if (row >= grid.RowCount || grid.GetCellType(row, c) == ExcelCellType.Empty)
                {
                    continue;
                }

                grid.GetWords(row, c, out ushort word0, out ushort word1, out ushort word2);
                var value = new ExcelCellRef(grid, row, c, word0, word1, word2).Value;
                if (value.Kind == ExcelValueKind.Text)
                {
                    Place(line, new TtyText(MacRoman.GetBytes(value.Text), Alignment(row, c), columnEnd - width, columnEnd), end, limit);
                }

                break;
            }
        }

        for (int i = 0; i < line.Length; i++)
        {
            if (line[i] > LastAscii)
            {
                line[i] = Space;
            }
        }
    }

    // The nearest cell with a value before the first column, passing over hidden columns (6d.03), if its text or Fill
    // could run in; in Excel 1.5 only a Fill (74.03 in 1.5).
    private TtyText? RunIn(int row, int first)
    {
        var grid = _document.Cells;
        if (first == 0 || row >= grid.RowCount)
        {
            return null;
        }

        int start = 0;
        for (int c = first - 1; c >= 0; c--)
        {
            int width = TtyColumnWidth(c);
            start -= width;
            if (width == 0 || c >= grid.ColumnCount || grid.GetCellType(row, c) == ExcelCellType.Empty)
            {
                continue;
            }

            grid.GetWords(row, c, out ushort word0, out ushort word1, out ushort word2);
            var cell = new ExcelCellRef(grid, row, c, word0, word1, word2);
            var value = cell.Value;
            if (value.Kind == ExcelValueKind.Text && _version < ExcelVersion.Excel150)
            {
                return new TtyText(MacRoman.GetBytes(value.Text), cell.Alignment, start, start + width);
            }

            return cell.Alignment == ExcelAlignment.Fill ? Fitted(cell, value, start, start + width, width) : null;
        }

        return null;
    }

    // A value other than text fitted into so many characters (19.0e), aligned as General puts it, or a row of #s in the
    // middle.
    private TtyText Fitted(ExcelCellRef cell, ExcelValue value, int start, int end, int room)
    {
        var (text, hashes, _) = ExcelValueFormatter.FitRoom(value, cell.NumberFormat, _document, room, TextMeasure.Characters, _language);
        var alignment = hashes ? ExcelAlignment.Center : cell.Alignment;
        if (alignment == ExcelAlignment.General)
        {
            alignment = value.Kind == ExcelValueKind.Number ? ExcelAlignment.Right : ExcelAlignment.Center;
        }

        return new TtyText(MacRoman.GetBytes(text), alignment, start, end);
    }

    private ExcelAlignment Alignment(int row, int column)
        => row < _document.Cells.RowCount && column < Math.Min(_document.Cells.ColumnCount, ExcelCellGrid.MaxColumns)
            ? _document.Cells.GetAlignment(row, column)
            : ExcelAlignment.General;

    // Places a cell's text (6d.02): at its column's start, its end less a character, or the middle; not before the end
    // of the last cell with a value, and up to `end`, the start of the next. A Fill repeats as many whole times as fit,
    // at least once.
    private static void Place(Span<byte> line, TtyText text, int end, int limit)
    {
        int length = text.Text.Length;
        if (length == 0)
        {
            return;
        }

        if (text.Alignment == ExcelAlignment.Fill)
        {
            int skip = 0, x = text.Start, first = length, count;
            if (limit > text.Start)
            {
                skip = (limit - text.Start) % length;
                first = length - skip;
                x = limit;
                count = (end - x - first - 1) / length + 1;
            }
            else
            {
                count = (end - x - 1) / length;
            }

            int n = Clip(x, first);
            Write(line, text.Text.AsSpan(skip), x, n);
            for (; count > 1; count--)
            {
                x += n;
                n = Clip(x, length);
                Write(line, text.Text, x, n);
            }

            return;
        }

        int at = text.Alignment switch
        {
            ExcelAlignment.Center => (text.End + text.Start - length - 1) >> 1,
            ExcelAlignment.Right => text.End - length - 1,
            _ => text.Start,
        };

        int from = 0;
        if (limit > at)
        {
            int cut = limit - at;
            (from, length) = length > cut ? (cut, length - cut) : (0, 0);
            at = limit;
        }

        Write(line, text.Text.AsSpan(from), at, Clip(at, length));

        int Clip(int x, int n) => x + n >= end ? end - x : n;
    }

    // Copies so many characters into the line at x, as far as the line goes.
    private static void Write(Span<byte> line, ReadOnlySpan<byte> text, int x, int count)
    {
        count = Math.Min(Math.Min(count, text.Length), line.Length - x);
        if (count > 0 && x >= 0)
        {
            text[..count].CopyTo(line[x..]);
        }
    }
}
