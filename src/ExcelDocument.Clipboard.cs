using System.Buffers;
using MacExcelReader.Import;
using MacExcelReader.Internal;

namespace MacExcelReader;

public sealed partial class ExcelDocument
{
    // Typed entry cuts a field that is not a formula to this many characters (docs/Clipboard.md, as text import does).
    private const int MaxPastedText = 255;

    // VALU writes a number in General with room for this many characters.
    private const int ClipboardNumberWidth = 21;

    /// <summary>
    /// Makes what Excel writes to the Mac's clipboard for these cells when it converts its own clipboard
    /// (docs/Clipboard.md): <c>TEXT</c>, each cell as it is displayed in its column, as Save As Text writes it but
    /// without quotes; <c>VALU</c>, each number in General with room for 21 characters; and, from Excel 1.5 and when a
    /// name is given, <c>LINK</c>. With the document's front window showing formulas there is only <c>TEXT</c>, each cell
    /// what it shows then; the window in front of Excel's others does not matter.
    /// </summary>
    /// <param name="area">The cells copied, all of them, empty ones included.</param>
    /// <param name="version">The release whose clipboard to match.</param>
    /// <param name="documentName">
    /// The document's name as its window shows it, with its folder or disk (<c>Test:Budget</c>), for Excel 1.5's
    /// <c>LINK</c>; none is written without it.
    /// </param>
    /// <param name="language">
    /// The language cells are shown in (the French 1.01's <c>VRAI</c>); null, the default, for the release's own
    /// (<see cref="ExcelLanguage.For"/>).
    /// </param>
    /// <remarks>
    /// Excel 1.00 drops the minus sign of a negative number in <c>VALU</c>, so −7 pastes back as 7
    /// (docs/ExcelBugs.md); this writes the sign in every release, as Excel 1.5 does.
    /// </remarks>
    public ExcelClipboardData CopyToClipboard(ExcelRange area, ExcelVersion version = ExcelVersion.Excel100, string? documentName = null,
        ExcelLanguage? language = null)
    {
        language ??= ExcelLanguage.For(version);
        bool formulas = Windows.Count > 0 ? Windows[0].DisplayFormulas : Kind == ExcelDocumentKind.MacroSheet;
        var text = new ArrayBufferWriter<byte>();
        var values = formulas ? null : new ArrayBufferWriter<byte>();
        Span<char> number = stackalloc char[64];
        for (int row = area.FirstRow; row <= area.LastRow; row++)
        {
            for (int column = area.FirstColumn; column <= area.LastColumn; column++)
            {
                if (column > area.FirstColumn)
                {
                    WriteByte(text, (byte)'\t');
                    if (values is not null)
                    {
                        WriteByte(values, (byte)'\t');
                    }
                }

                if (Cells.Find(row, column) is not { HasValue: true } cell)
                {
                    continue;
                }

                string shown = formulas ? FormulaViewText(row, column, version, language) : ExcelValueFormatter.FormatCell(cell, this, column, version, language);
                WriteMacRoman(text, shown);
                if (values is not null)
                {
                    if (cell.Value.TryGetNumber(out double value))
                    {
                        // The magnitude in General, then the sign (Excel 1.5; Excel 1.00 leaves the sign out).
                        int length = 0;
                        if (value < 0)
                        {
                            number[length++] = '-';
                        }

                        length += ExcelValueFormatter.FormatGeneral(Math.Abs(value), ClipboardNumberWidth, number[length..], language.International.DecimalSeparator);
                        WriteMacRoman(values, number[..length]);
                    }
                    else
                    {
                        WriteMacRoman(values, shown);
                    }
                }
            }

            WriteByte(text, (byte)'\r');
            if (values is not null)
            {
                WriteByte(values, (byte)'\r');
            }
        }

        byte[]? link = null;
        if (version >= ExcelVersion.Excel150 && documentName is not null)
        {
            string reference = area.First == area.Last
                ? $"R{area.FirstRow + 1}C{area.FirstColumn + 1}"
                : $"R{area.FirstRow + 1}C{area.FirstColumn + 1}:R{area.LastRow + 1}C{area.LastColumn + 1}";
            link = MacRoman.GetBytes($"Excel!{documentName}!{reference}");
        }

        return new ExcelClipboardData(text.WrittenSpan.ToArray(), values?.WrittenSpan.ToArray(), link);

        static void WriteByte(ArrayBufferWriter<byte> output, byte value)
        {
            output.GetSpan(1)[0] = value;
            output.Advance(1);
        }

        static void WriteMacRoman(ArrayBufferWriter<byte> output, ReadOnlySpan<char> chars)
            => output.Advance(MacRoman.GetBytes(chars, output.GetSpan(chars.Length)));
    }

    /// <summary>
    /// Pastes the Mac's clipboard into the selection as Excel's Paste does when the clipboard is not its own
    /// (docs/Clipboard.md): from <c>VALU</c> when there is one, else from <c>TEXT</c>, as
    /// <see cref="PasteText"/> does.
    /// </summary>
    public ExcelPasteResult Paste(ExcelClipboardData data, ExcelRange selection, ExcelImportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(data);
        return (data.Values ?? data.Text) is { } text ? PasteText(text, selection, options) : ExcelPasteResult.NotPasted;
    }

    /// <summary>
    /// Pastes text into the selection as Excel's Paste does with text from the Mac's clipboard (docs/Clipboard.md). A
    /// tab ends a field and a carriage return ends a row; nothing else is special (a line feed is part of the field).
    /// A selection one row high takes the text's rows and one column wide its columns; one that then differs from the
    /// text's shape is filled as it is (<see cref="ExcelPasteResult.SizeMismatch"/>), fields past it dropped, and one
    /// that would run off the sheet is refused. Each field
    /// is read as typing reads it, after losing a quote at each end; the selection's cells the text leaves empty are
    /// cleared, keeping their formats. The document is then recalculated.
    /// </summary>
    /// <param name="text">The text, in Mac OS Roman.</param>
    /// <param name="selection">The selected cells; the text starts at their top left.</param>
    /// <param name="options">The release, reference style and clock to read the fields with.</param>
    public ExcelPasteResult PasteText(ReadOnlySpan<byte> text, ExcelRange selection, ExcelImportOptions? options = null)
    {
        options ??= new ExcelImportOptions();
        if (State.IsProtected)
        {
            return ExcelPasteResult.NotPasted;
        }

        // The text's shape: its rows, a final carriage return adding none, and the most fields in a row.
        int rows = 1, columns = 1, fields = 1;
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] == '\t')
            {
                columns = Math.Max(columns, ++fields);
            }
            else if (text[i] == '\r')
            {
                fields = 1;
                if (i + 1 < text.Length)
                {
                    rows++;
                }
            }
        }

        // A selection one row high or one column wide takes the text's rows or columns. One that would then run off
        // the sheet is refused (`Clip Shape`: PASTE() at A16380 is an error and pastes nothing).
        int height = selection.LastRow - selection.FirstRow + 1, width = selection.LastColumn - selection.FirstColumn + 1;
        height = height == 1 ? rows : height;
        width = width == 1 ? columns : width;
        if (selection.FirstRow + height > ExcelCellGrid.MaxRows || selection.FirstColumn + width > ExcelCellGrid.MaxColumns)
        {
            return ExcelPasteResult.NotPasted;
        }

        bool matches = height == rows && width == columns;
        int lastRow = selection.FirstRow + height - 1, lastColumn = selection.FirstColumn + width - 1;

        // Every cell of the area is cleared, its format kept, and the fields then go into theirs.
        for (int row = selection.FirstRow; row <= lastRow; row++)
        {
            for (int column = selection.FirstColumn; column <= lastColumn; column++)
            {
                Cells.Find(row, column)?.Clear();
            }
        }

        int year = options.TimeProvider.GetLocalNow().Year;
        int at = 0, fieldRow = selection.FirstRow, fieldColumn = selection.FirstColumn;
        char[]? rented = null;
        Span<char> buffer = stackalloc char[1024];
        while (at < text.Length && fieldRow <= lastRow)
        {
            int end = at;
            while (end < text.Length && text[end] is not (byte)'\t' and not (byte)'\r')
            {
                end++;
            }

            if (end > at && fieldColumn <= lastColumn)
            {
                var field = text[at..end];
                if (field.Length > buffer.Length)
                {
                    rented = ArrayPool<char>.Shared.Rent(field.Length);
                    buffer = rented;
                }

                int count = MacRoman.GetChars(field, buffer);
                StorePasted(new ExcelCellAddress(fieldRow, fieldColumn), buffer[..count], options, year);
            }

            if (end < text.Length && text[end] == '\r')
            {
                fieldRow++;
                fieldColumn = selection.FirstColumn;
            }
            else
            {
                fieldColumn++;
            }

            at = end + 1;
        }

        if (rented is not null)
        {
            ArrayPool<char>.Shared.Return(rented);
        }

        if (Kind == ExcelDocumentKind.Worksheet)
        {
            new ExcelCalculator(this, options.Version) { TimeProvider = options.TimeProvider }.Recalculate();
        }

        return matches ? ExcelPasteResult.Pasted : ExcelPasteResult.SizeMismatch;
    }

    // One pasted field (6b.09, 6b.0a): a quote at each end comes off, then it is read as typing reads it.
    private void StorePasted(ExcelCellAddress address, ReadOnlySpan<char> field, ExcelImportOptions options, int year)
    {
        if (field.Length >= 2 && field[0] == '"' && field[^1] == '"')
        {
            field = field[1..^1];
        }

        if (field.IsEmpty)
        {
            return;
        }

        var cell = Cells[address];
        if (field.Length > 1 && field[0] == '=' && TextImporter.TryCompile(this, address, field.ToString(), options) is { } formula)
        {
            cell.SetFormula(formula);
            return;
        }

        // A formula that does not compile is its text.
        var constant = field[..Math.Min(field.Length, MaxPastedText)];
        if (constant[0] == '=')
        {
            cell.SetText(constant.ToString());
            return;
        }

        // A date or time takes the format of the form it was typed in only in a General cell (1d.02, `Clip Shape`:
        // 1/2/84 pasted over 0.00 is 29221.00).
        cell.SetValue(TypedEntry.Value(constant, options.Version, options.ReadLanguage, year, out int format));
        if (format != 0 && cell.NumberFormat == 0)
        {
            cell.NumberFormat = format;
        }
    }
}
