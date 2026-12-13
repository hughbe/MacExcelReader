using MacExcelReader.Internal;


namespace MacExcelReader.Import;

// Excel's Open reading a text file (6e.02 in 1.00, 75.02 in 1.5; docs/Import.md, "Text"): tab-separated fields, a row
// per line, each field read as typed entry reads it.
internal static class TextImporter
{
    // A field keeps its first 1,024 bytes (6e.04); a constant, or a formula Excel cannot compile, its first 255.
    private const int MaxField = 1024, MaxText = 255;

    // The function-call tokens, a fixed and a variable number of arguments (spec §15.2).
    private const byte FixedCall = 0x21, VariableCall = 0x22;

    private const byte Tab = 0x09, LineFeed = 0x0A, Return = 0x0D, Quote = 0x22, Space = 0x20;

    public static ExcelDocument Read(ReadOnlySpan<byte> data, ExcelImportOptions options)
    {
        // An empty file is an empty sheet (`Empty`). The import starts as a macro sheet and becomes a worksheet unless a formula used a macro-only function.
        var document = ExcelDocument.CreateMacroSheet(options.ReadLanguage);
        var version = options.Version;
        int year = options.TimeProvider.GetLocalNow().Year;
        bool macroOnly = false, callsTable = false;
        Span<byte> field = stackalloc byte[MaxField];
        Span<char> text = stackalloc char[MaxField];
        int at = 0, row = 0, column = 0;
        while (!data.IsEmpty)
        {
            // The extent takes in each position before its field is read, so empty fields and lines widen it.
            // There is no check for the sheet's edge: cells past row 16384 or column IV are kept (`Tall`, `Wide`), up to
            // what the file's table can hold.
            bool inTable = row < ExcelCellGrid.MaxTableSize && column < ExcelCellGrid.MaxTableSize;
            if (inTable)
            {
                document.Cells.Grow(row, column);
            }

            int length = ReadField(data, ref at, field, out bool endOfRow, out bool endOfFile);
            if (length > 0 && inTable)
            {
                int count = MacRoman.GetChars(field[..length], text);
                Store(document, new ExcelCellAddress(row, column), text[..count], options, year, ref macroOnly, ref callsTable);
            }

            if (endOfFile)
            {
                break;
            }

            if (endOfRow)
            {
                row++;
                column = 0;
            }
            else
            {
                column++;
            }
        }

        if (!macroOnly)
        {
            document.Kind = ExcelDocumentKind.Worksheet;
            document.Windows[0].DisplayFormulas = false;
        }

        // The table stays in the count form, the size of its cells, grown to every cell a worksheet's formulas refer
        // to, with no margin (`TT Top`: =E31 makes it 31 rows), unless a formula refers to whole rows or columns: then
        // it has the margin (`T To Last Row`).
        int rows = document.Cells.RowCount, columns = document.Cells.ColumnCount;
        bool margin = false;
        if (!macroOnly)
        {
            var (referencedRows, referencedColumns) = document.GetReferencedExtent(out margin);
            rows = Math.Max(rows, referencedRows);
            columns = Math.Max(columns, referencedColumns);
            margin &= rows > 0;
            document.Cells.Grow(margin ? rows + 1 : rows, margin ? columns + 1 : columns);
        }

        if (!margin)
        {
            document.State.SetCountForm(rows, columns);
        }

        // Every formula is worked out once the file is read (72.03), unless one calls TABLE: then none is, and every
        // formula keeps 0, those before it too (`Table Abort`, `TT`, `TV`: 13 files). A macro sheet is not calculated:
        // its formulas keep 0, as in SYLK (`Macro Calc`).
        if (!callsTable && !macroOnly)
        {
            // A reference into a document that is not open is #REF! (`Sheet Calc`: =Other!A1), as in SYLK.
            new ExcelCalculator(document, version) { TimeProvider = options.TimeProvider, MissingDocumentsAreErrors = true }.Recalculate();
        }
        return document;
    }

    // One field (6e.04): up to a tab, which ends it, or a line end, which also ends the row. A quote as the first byte
    // opens a quoted field, in which tabs and line ends are spaces and "" is a quote, closed only by a quote straight
    // before a tab or line end. Returns the field's length, bytes past MaxField dropped.
    private static int ReadField(ReadOnlySpan<byte> data, ref int at, Span<byte> field, out bool endOfRow, out bool endOfFile)
    {
        endOfRow = endOfFile = false;
        int count = 0;
        bool quoted = false, quotePending = false;
        while (true)
        {
            if (at >= data.Length)
            {
                endOfRow = endOfFile = true;
                return count;
            }

            byte c = data[at++];
            if (c == Quote)
            {
                if (quotePending)
                {
                    Store(field, ref count, Quote);
                    quotePending = false;
                }
                else if (quoted)
                {
                    quotePending = true;
                }
                else if (count == 0)
                {
                    quoted = true;
                }
                else
                {
                    Store(field, ref count, Quote);
                }

                continue;
            }

            if (c is Tab or LineFeed or Return)
            {
                if (quotePending)
                {
                    quoted = false;
                }

                if (quoted)
                {
                    Store(field, ref count, Space);
                    continue;
                }

                if (c == Return)
                {
                    // CR LF is one line end; the end of the file straight after a CR ends it.
                    if (at >= data.Length)
                    {
                        endOfRow = endOfFile = true;
                        return count;
                    }

                    if (data[at] == LineFeed)
                    {
                        at++;
                    }
                }

                endOfRow = c != Tab;
                return count;
            }

            Store(field, ref count, c);
            quotePending = false;
        }
    }

    private static void Store(Span<byte> field, ref int count, byte c)
    {
        if (count < field.Length)
        {
            field[count++] = c;
        }
    }

    // A field as typed entry reads it (6b.0a): '=' and more a formula, kept as text when Excel cannot compile it;
    // anything else a constant, with the number format its form implies.
    private static void Store(ExcelDocument document, ExcelCellAddress address, ReadOnlySpan<char> text, ExcelImportOptions options, int year, ref bool macroOnly, ref bool callsTable)
    {
        if (text.IsEmpty)
        {
            return;
        }

        var cell = document.Cells.GetCellPastSheet(address.Row, address.Column);
        if (text.Length > 1 && text[0] == '=')
        {
            if (Compile(document, address, text.ToString(), options, ref macroOnly) is { } formula)
            {
                cell.SetFormula(formula);
                callsTable |= CallsTable(formula.Expression);
                return;
            }

            cell.SetText(text[..Math.Min(text.Length, MaxText)].ToString());
            return;
        }

        // The value parser stops at a NUL, but text keeps it (`Nul Byte`: 12, NUL, A is the number 12; x, NUL is two characters).
        var constant = text[..Math.Min(text.Length, MaxText)];
        int nul = constant.IndexOf('\0');
        var value = TypedEntry.Value(nul < 0 ? constant : constant[..nul], options.Version, options.ReadLanguage, year, out int format);
        if (nul >= 0 && value.Kind == ExcelValueKind.Text)
        {
            value = constant.ToString();
        }

        cell.SetValue(value);
        if (format != 0)
        {
            cell.NumberFormat = format;
        }
    }

    // Whether a formula calls TABLE, which a typed formula may (FORMULA cannot enter it, but Open's typed entry can).
    private static bool CallsTable(ReadOnlySpan<byte> expression)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int number = token.Code switch
            {
                FixedCall => expression[token.Offset + 1],
                VariableCall => expression[token.Offset + 2],
                _ => -1,
            };
            if (number == (int)FunctionNumber.Table)
            {
                return true;
            }
        }

        return false;
    }

    // Compiles a formula on the macro sheet the import starts as, noting whether only a macro sheet takes it.
    private static ExcelFormula? Compile(ExcelDocument document, ExcelCellAddress address, string text, ExcelImportOptions options, ref bool macroOnly)
    {
        if (!macroOnly)
        {
            document.Kind = ExcelDocumentKind.Worksheet;
            var formula = TryCompile(document, address, text, options);
            document.Kind = ExcelDocumentKind.MacroSheet;
            if (formula is not null)
            {
                return formula;
            }
        }

        var macroFormula = TryCompile(document, address, text, options);
        macroOnly |= macroFormula is not null;
        return macroFormula;
    }

    internal static ExcelFormula? TryCompile(ExcelDocument document, ExcelCellAddress address, string text, ExcelImportOptions options)
    {
        if (options.R1C1References)
        {
            return R1C1Formula.TryParse(text, address, document, addExternalDocuments: true, options.Version, options.ReadLanguage);
        }

        try
        {
            return ExcelFormula.Parse(text, document, options.Version, addExternalDocuments: true, options.ReadLanguage);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return null;
        }
    }
}
