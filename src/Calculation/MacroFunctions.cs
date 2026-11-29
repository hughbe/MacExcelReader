using System.Globalization;
using MacExcelReader.Internal;

namespace MacExcelReader;

// The macro-sheet functions that read cells and names: OFFSET, ABSREF, RELREF, DEREF, GET.FORMULA and GET.NAME
// (docs/Calculation.md). They compile only on macro sheets, so they run inside function macros.
internal static partial class WorksheetFunctions
{
    private const int MaxRow = 16383, MaxColumn = 255;

    /// <summary>
    /// OFFSET(reference, rows, columns): the reference moved by whole rows and columns (truncated); a cell past the
    /// sheet's edge is #REF!.
    /// </summary>
    private static Operand Offset(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (a[0].Kind != OperandKind.Reference || a[0].AreaCount != 1)
        {
            return a[0].IsError ? a[0] : Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, a[1], out double rows, out var error) || !TryNumber(e, a[2], out double columns, out error))
        {
            return error;
        }

        var area = a[0].GetArea(0);
        double firstRow = area.FirstRow + Math.Truncate(rows), lastRow = area.LastRow + Math.Truncate(rows);
        double firstColumn = area.FirstColumn + Math.Truncate(columns), lastColumn = area.LastColumn + Math.Truncate(columns);
        if (firstRow < 0 || lastRow > MaxRow || firstColumn < 0 || lastColumn > MaxColumn)
        {
            return Operand.Of(ExcelError.Reference);
        }

        return Operand.Of(new CellArea((int)firstRow, (int)lastRow, (int)firstColumn, (int)lastColumn) { Source = area.Source });
    }

    /// <summary>ABSREF(text, reference): R1C1 text (<c>R[1]C:R[2]C</c>) read relative to the reference's first cell.</summary>
    private static Operand AbsRef(FormulaEvaluator e, ReadOnlySpan<Operand> a)
    {
        if (!TryText(e, a[0], out string text, out var error))
        {
            return error;
        }

        if (a[1].Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        var origin = a[1].GetArea(0);
        var parts = text.Split(':');
        if (parts.Length > 2 || !TryR1C1Cell(parts[0], origin, out int firstRow, out int firstColumn))
        {
            return Operand.Of(ExcelError.Value);
        }

        int lastRow = firstRow, lastColumn = firstColumn;
        if (parts.Length == 2 && !TryR1C1Cell(parts[1], origin, out lastRow, out lastColumn))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (Math.Min(firstRow, lastRow) < 0 || Math.Max(firstRow, lastRow) > MaxRow || Math.Min(firstColumn, lastColumn) < 0 || Math.Max(firstColumn, lastColumn) > MaxColumn)
        {
            return Operand.Of(ExcelError.Reference);
        }

        return Operand.Of(new CellArea(Math.Min(firstRow, lastRow), Math.Max(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstColumn, lastColumn)) { Source = origin.Source });
    }

    // One R1C1 cell: R and C each followed by a number (absolute, from 1), [n] (relative) or nothing (the origin's).
    private static bool TryR1C1Cell(string text, CellArea origin, out int row, out int column)
    {
        row = column = 0;
        var span = text.AsSpan().Trim(' ');
        int i = 0;
        return Part(span, 'R', origin.FirstRow, ref i, out row) && Part(span, 'C', origin.FirstColumn, ref i, out column) && i == span.Length;

        static bool Part(ReadOnlySpan<char> span, char letter, int from, ref int i, out int value)
        {
            value = from;
            if (i >= span.Length || char.ToUpperInvariant(span[i]) != letter)
            {
                return false;
            }

            i++;
            if (i < span.Length && span[i] == '[')
            {
                int close = span[i..].IndexOf(']');
                if (close < 0 || !int.TryParse(span.Slice(i + 1, close - 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int offset))
                {
                    return false;
                }

                value = from + offset;
                i += close + 1;
                return true;
            }

            int start = i;
            while (i < span.Length && char.IsAsciiDigit(span[i]))
            {
                i++;
            }

            if (i > start)
            {
                value = int.Parse(span[start..i], CultureInfo.InvariantCulture) - 1;
            }

            return true;
        }
    }

    /// <summary>RELREF(reference, relative to): the reference as R1C1 text relative to the other's first cell.</summary>
    private static Operand RelRef(ReadOnlySpan<Operand> a)
    {
        if (a[0].Kind != OperandKind.Reference || a[1].Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        var area = a[0].GetArea(0);
        var origin = a[1].GetArea(0);
        string Cell(int row, int column)
            => (row == origin.FirstRow ? "R" : $"R[{row - origin.FirstRow}]") + (column == origin.FirstColumn ? "C" : $"C[{column - origin.FirstColumn}]");
        return Operand.Of(area.IsCell ? Cell(area.FirstRow, area.FirstColumn) : Cell(area.FirstRow, area.FirstColumn) + ":" + Cell(area.LastRow, area.LastColumn));
    }

    /// <summary>
    /// GET.FORMULA(reference): the first cell's formula as R1C1 text, relative references relative to the cell
    /// (<c>=R[-5]C+R2C26</c>); a constant as its text; an empty cell as empty text.
    /// </summary>
    private static Operand GetFormula(FormulaEvaluator e, in Operand operand)
    {
        if (operand.Kind != OperandKind.Reference)
        {
            return Operand.Of(ExcelError.Value);
        }

        var area = operand.GetArea(0);
        var document = (area.Source ?? e.Calculator).Document;
        var cell = document.Cells.Find(area.FirstRow, area.FirstColumn);
        if (cell is null)
        {
            return Operand.Of(string.Empty);
        }

        if (cell.Formula is not { } formula)
        {
            return Operand.Of(ConstantText(cell.Value));
        }

        if (formula.IsArrayFormula || formula.IsTable)
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        var text = new TextBuffer(stackalloc char[256]);
        try
        {
            text.Append('=');
            FormulaDecompiler.AppendR1C1(ref text, formula.Expression, formula.Fixups, document, new ExcelCellAddress(area.FirstRow, area.FirstColumn));
            return Operand.Of(text.ToString());
        }
        finally
        {
            text.Dispose();
        }
    }

    /// <summary>
    /// GET.NAME(name): a name's definition as R1C1 text (<c>=R1C11</c>); one ARGUMENT has bound gives its value
    /// (<c>=7</c>); an unknown name, or one with no definition (deleted), is #NAME?.
    /// </summary>
    private static Operand GetName(FormulaEvaluator e, in Operand operand)
    {
        if (!TryText(e, operand, out string text, out var error))
        {
            return error;
        }

        var calculator = e.Calculator;
        string nameText = text.TrimStart('!');
        if (calculator.MacroNames.TryGetValue(nameText, out var bound))
        {
            return Operand.Of("=" + ConstantText(e.ToValue(bound), quoted: true));
        }

        ExcelDefinedName? found = null;
        foreach (var name in calculator.Document.Names)
        {
            if (ExcelText.Equal(name.Name, nameText))
            {
                found = name;
                break;
            }
        }

        if (found is { Definition.IsEmpty: false })
        {
            var buffer = new TextBuffer(stackalloc char[256]);
            try
            {
                buffer.Append('=');
                FormulaDecompiler.AppendDefinitionR1C1(ref buffer, found, calculator.Document);
                return Operand.Of(buffer.ToString());
            }
            finally
            {
                buffer.Dispose();
            }
        }

        return Operand.Of(ExcelError.Name);
    }

    // A constant as a formula shows it: a number as General does, text as it is (or quoted), TRUE, FALSE or an error.
    private static string ConstantText(ExcelValue value, bool quoted = false) => value.Kind switch
    {
        ExcelValueKind.Number => ExcelValueFormatter.FormatGeneral(value.Number),
        ExcelValueKind.Text => quoted ? "\"" + value.Text!.Replace("\"", "\"\"") + "\"" : value.Text!,
        ExcelValueKind.Empty => string.Empty,
        _ => value.ToString(),
    };
}
