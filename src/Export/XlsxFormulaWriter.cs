using System.Globalization;
using System.Text;

using MacExcelReader.Internal;

namespace MacExcelReader.Export;

// Writes a formula tree as the text of an Office Open XML formula: English function names, A1 references on the
// larger grid of 1,048,576 rows and 16,384 columns, links as [n]Sheet!A1, and names as the workbook defines them.
internal sealed class XlsxFormulaWriter(SheetModel model, IReadOnlyDictionary<int, string> names, IReadOnlyDictionary<int, int> linkNumbers)
{
    public const int Rows = 1_048_576;
    public const int Columns = 16_384;

    private const byte Union = 0x10, Intersection = 0x0F, Range = 0x11;

    // The prefix OOXML gives a call to a function it does not know ([MS-XLSX] 2.2.2).
    private const string UnknownFunctionPrefix = "_xludf.";

    private readonly StringBuilder _text = new();
    private bool _definition;

    /// <summary>Writes a cell's formula, without the '='; false if the format cannot express it.</summary>
    public bool TryWrite(FormulaNode node, out string text)
    {
        _definition = false;
        return TryWriteRoot(node, out text);
    }

    /// <summary>Writes a name's definition, its references qualified with the sheet's name.</summary>
    public bool TryWriteDefinition(FormulaNode node, out string text)
    {
        _definition = true;
        return TryWriteRoot(node, out text);
    }

    private bool TryWriteRoot(FormulaNode node, out string text)
    {
        _text.Clear();
        bool written = Write(node, argument: false);
        text = written ? _text.ToString() : "";
        return written;
    }

    private bool Write(FormulaNode node, bool argument)
    {
        switch (node)
        {
            case NumberNode number:
                AppendNumber(number.Value);
                return true;
            case TextNode text:
                AppendString(text.Value);
                return true;
            case BooleanNode boolean:
                _text.Append(boolean.Value ? "TRUE" : "FALSE");
                return true;
            case ErrorNode error:
                _text.Append(ErrorText(error.Value));
                return true;
            case MissingNode:
                return true;
            case ArrayNode array:
                AppendArray(array);
                return true;
            case CellNode cell:
                AppendSheet();
                AppendCell(cell.Cell, cell.Offsets);
                return true;
            case AreaNode area:
                AppendSheet();
                AppendArea(area);
                return true;
            case DeletedNode:
                AppendSheet();
                _text.Append("#REF!");
                return true;
            case NameNode name:
                if (!names.TryGetValue(name.Index, out var nameText))
                {
                    return false;
                }

                _text.Append(nameText);
                return true;
            case ExternalNode external:
                return WriteExternal(external);
            case UnaryNode unary:
                return WriteUnary(unary);
            case BinaryNode binary:
            {
                // A union as a function's argument needs parentheses, or its comma would separate arguments.
                bool parenthesise = argument && binary.Operator == Union;
                if (parenthesise)
                {
                    _text.Append('(');
                }

                if (!Write(binary.Left, argument: false))
                {
                    return false;
                }

                _text.Append(binary.Operator switch
                {
                    Union => ",",
                    Intersection => " ",
                    Range => ":",
                    _ => FormulaTokens.BinaryOperatorText(binary.Operator),
                });
                if (!Write(binary.Right, argument: false))
                {
                    return false;
                }

                if (parenthesise)
                {
                    _text.Append(')');
                }

                return true;
            }

            case CallNode call:
                return WriteCall(call);
            default:
                return false;
        }
    }

    private bool WriteUnary(UnaryNode unary)
    {
        switch (unary.Operator)
        {
            case UnaryOperator.Plus:
            case UnaryOperator.Minus:
                _text.Append(unary.Operator == UnaryOperator.Plus ? '+' : '-');
                return Write(unary.Operand, argument: false);
            case UnaryOperator.Percent:
                if (!Write(unary.Operand, argument: false))
                {
                    return false;
                }

                _text.Append('%');
                return true;
            default:
                _text.Append('(');
                if (!Write(unary.Operand, argument: false))
                {
                    return false;
                }

                _text.Append(')');
                return true;
        }
    }

    private bool WriteCall(CallNode call)
    {
        int first = 0;
        if (call.Function == (int)FunctionNumber.UserDefined)
        {
            // A call to a function macro: its first argument is the macro. A name with no definition, which Excel 1.x
            // makes for a call to a function it does not have (CHAR in Excel 1.00), is written as OOXML writes a call
            // to an unknown function, so that later Excel does not read it as its own function of that name.
            if (call.Arguments.Length > 0 && call.Arguments[0] is NameNode macro && model.NameAt(macro.Index) is { Source.Definition.IsEmpty: true })
            {
                _text.Append(UnknownFunctionPrefix);
            }

            if (call.Arguments.Length == 0 || !Write(call.Arguments[0], argument: false))
            {
                return false;
            }

            first = 1;
        }
        else
        {
            // A function later Excel has, by its name; the three chart functions without names have none.
            if (Biff8Functions.Get(call.Function) is null || ExcelFunctions.Get(call.Function) is not { } function)
            {
                return false;
            }

            _text.Append(function.Name);
            if (call.Dialog)
            {
                _text.Append('?');
            }
        }

        _text.Append('(');
        for (int i = first; i < call.Arguments.Length; i++)
        {
            if (i > first)
            {
                _text.Append(',');
            }

            if (!Write(call.Arguments[i], argument: true))
            {
                return false;
            }
        }

        _text.Append(')');
        return true;
    }

    private bool WriteExternal(ExternalNode external)
    {
        if (model.LinkAt(external.Document) is not { } link)
        {
            return false;
        }

        // Whichever sheet is active: macro sheets keep Excel 1.x's !A1, and worksheets have no way to say it.
        if (link.IsActiveSheet)
        {
            if (!model.IsMacroSheet)
            {
                return false;
            }

            _text.Append('!');
            switch (external.Target)
            {
                case ExternalNameNode activeName:
                {
                    var activeNames = model.Document.ExternalDocuments[link.Index - 1].Names;
                    if (activeName.Index < 1 || activeName.Index > activeNames.Count)
                    {
                        return false;
                    }

                    _text.Append(activeNames[activeName.Index - 1]);
                    return true;
                }

                case CellNode cell:
                    AppendCell(cell.Cell, cell.Offsets);
                    return true;
                case AreaNode area:
                    AppendArea(area);
                    return true;
                default:
                    return false;
            }
        }

        if (link.IsSelf)
        {
            return Write(external.Target, argument: false);
        }

        int number = linkNumbers[link.Index];
        switch (external.Target)
        {
            case ExternalNameNode name:
            {
                var documentNames = model.Document.ExternalDocuments[link.Index - 1].Names;
                if (name.Index < 1 || name.Index > documentNames.Count)
                {
                    return false;
                }

                _text.Append('[').Append(number).Append("]!").Append(documentNames[name.Index - 1]);
                return true;
            }

            case CellNode cell:
                AppendSheetPrefix(link.Target.Sheet, number);
                AppendCell(cell.Cell, cell.Offsets);
                return true;
            case AreaNode area:
                AppendSheetPrefix(link.Target.Sheet, number);
                AppendArea(area);
                return true;
            default:
                return false;
        }
    }

    // A name's references are qualified with the sheet; a cell's are its own sheet's.
    private void AppendSheet()
    {
        if (_definition)
        {
            AppendSheetPrefix(model.SheetName, book: 0);
        }
    }

    private void AppendSheetPrefix(string sheet, int book)
    {
        bool quote = NeedsQuotes(sheet);
        if (quote)
        {
            _text.Append('\'');
        }

        if (book > 0)
        {
            _text.Append('[').Append(book).Append(']');
        }

        foreach (char c in sheet)
        {
            _text.Append(c);
            if (c == '\'')
            {
                _text.Append('\'');
            }
        }

        if (quote)
        {
            _text.Append('\'');
        }

        _text.Append('!');
    }

    // A sheet as a reference names it, without the '!': quoted when it needs to be, after its workbook's number.
    internal static string SheetPrefix(string sheet, int book)
    {
        var text = new StringBuilder(sheet.Length + 8);
        bool quote = NeedsQuotes(sheet);
        if (quote)
        {
            text.Append('\'');
        }

        if (book > 0)
        {
            text.Append('[').Append(book).Append(']');
        }

        text.Append(sheet.Replace("'", "''", StringComparison.Ordinal));
        if (quote)
        {
            text.Append('\'');
        }

        return text.ToString();
    }

    internal static bool NeedsQuotes(string sheet)
    {
        if (sheet.Length == 0 || char.IsAsciiDigit(sheet[0]))
        {
            return true;
        }

        foreach (char c in sheet)
        {
            if (!char.IsLetterOrDigit(c) && c is not ('_' or '.'))
            {
                return true;
            }
        }

        return IsCellLike(sheet, Rows, Columns);
    }

    private void AppendCell(CellPart cell, bool offsets)
    {
        AppendColumnPart(cell, offsets);
        AppendRowPart(cell, offsets);
    }

    private void AppendArea(AreaNode area)
    {
        if (area.WholeRows)
        {
            AppendRowPart(area.First, area.Offsets);
            _text.Append(':');
            if (area.WholeSheet)
            {
                _text.Append(area.Last.RowRelative ? "" : "$").Append(Rows);
            }
            else
            {
                AppendRowPart(area.Last, area.Offsets);
            }
        }
        else if (area.WholeColumns)
        {
            AppendColumnPart(area.First, area.Offsets);
            _text.Append(':');
            AppendColumnPart(area.Last, area.Offsets);
        }
        else
        {
            AppendCell(area.First, area.Offsets);
            _text.Append(':');
            AppendCell(area.Last, area.Offsets);
        }
    }

    // A definition's relative row is an offset from the cell using the name; the text places it relative to A1,
    // wrapping round the grid as Excel's does, so -1 is the last row.
    private void AppendRowPart(CellPart cell, bool offsets)
    {
        if (!cell.RowRelative)
        {
            _text.Append('$');
        }

        int row = offsets && cell.RowRelative ? Wrap(cell.Row, Rows) : cell.Row;
        _text.Append(row + 1);
    }

    private void AppendColumnPart(CellPart cell, bool offsets)
    {
        if (!cell.ColumnRelative)
        {
            _text.Append('$');
        }

        int column = offsets && cell.ColumnRelative ? Wrap(cell.Column, Columns) : cell.Column;
        AppendColumnName(_text, column);
    }

    private static int Wrap(int value, int size) => ((value % size) + size) % size;

    internal static void AppendColumnName(StringBuilder text, int column)
    {
        // Three letters reach XFD; a damaged file's cell past it takes more.
        Span<char> letters = stackalloc char[7];
        int n = 0;
        column++;
        while (column > 0)
        {
            column--;
            letters[n++] = (char)('A' + column % 26);
            column /= 26;
        }

        for (int i = n - 1; i >= 0; i--)
        {
            text.Append(letters[i]);
        }
    }

    private void AppendNumber(double value) => _text.Append(value.ToString("R", CultureInfo.InvariantCulture));

    private void AppendString(string value)
    {
        _text.Append('"');
        foreach (char c in value)
        {
            _text.Append(c);
            if (c == '"')
            {
                _text.Append('"');
            }
        }

        _text.Append('"');
    }

    private void AppendArray(ArrayNode array)
    {
        _text.Append('{');
        for (int r = 0; r < array.Rows; r++)
        {
            if (r > 0)
            {
                _text.Append(';');
            }

            for (int c = 0; c < array.Columns; c++)
            {
                if (c > 0)
                {
                    _text.Append(',');
                }

                var value = array.Values[r * array.Columns + c];
                switch (value.Kind)
                {
                    case ExcelValueKind.Number:
                        AppendNumber(value.Number);
                        break;
                    case ExcelValueKind.Text:
                        AppendString(value.Text);
                        break;
                    case ExcelValueKind.Boolean:
                        _text.Append(value.Boolean ? "TRUE" : "FALSE");
                        break;
                    case ExcelValueKind.Error:
                        _text.Append(ErrorText(value.Error));
                        break;
                }
            }
        }

        _text.Append('}');
    }

    internal static string ErrorText(ExcelError error) => ExcelLanguage.English.ErrorText(error);

    // Whether a name would be read as a cell on a grid of this many rows and columns, as TAX1 is (column TAX, row 1) in
    // xlsx, or in R1C1 style.
    internal static bool IsCellLike(string name, int rows, int columns)
    {
        int letters = 0;
        while (letters < name.Length && char.IsAsciiLetter(name[letters]))
        {
            letters++;
        }

        if (letters is >= 1 and <= 3 && letters < name.Length)
        {
            int column = 0;
            for (int i = 0; i < letters; i++)
            {
                column = column * 26 + (char.ToUpperInvariant(name[i]) - 'A' + 1);
            }

            var digits = name.AsSpan(letters);
            if (column <= columns && IsAllDigits(digits)
                && long.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out long row) && row >= 1 && row <= rows)
            {
                return true;
            }
        }

        // R, C, R1, C1, R1C1 and so on.
        var rest = name.AsSpan();
        if (rest.Length > 0 && char.ToUpperInvariant(rest[0]) == 'R')
        {
            rest = SkipDigits(rest[1..]);
            if (rest.IsEmpty)
            {
                return true;
            }
        }

        if (rest.Length > 0 && char.ToUpperInvariant(rest[0]) == 'C')
        {
            return SkipDigits(rest[1..]).IsEmpty;
        }

        return false;

        static bool IsAllDigits(ReadOnlySpan<char> s) => !s.IsEmpty && !s.ContainsAnyExceptInRange('0', '9');

        static ReadOnlySpan<char> SkipDigits(ReadOnlySpan<char> s)
        {
            int i = 0;
            while (i < s.Length && char.IsAsciiDigit(s[i]))
            {
                i++;
            }

            return s[i..];
        }
    }
}
