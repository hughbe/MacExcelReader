using System.Globalization;
using MacExcelReader.Internal;

namespace MacExcelReader;

// The macro-sheet functions that read cells and names: OFFSET, ABSREF, RELREF, DEREF, GET.FORMULA and GET.NAME
// (docs/Calculation.md). They compile only on macro sheets, so they run inside function macros.
internal static partial class WorksheetFunctions
{
    private const int MaxRow = 16383, MaxColumn = 255;

    /// <summary>
    /// OFFSET(reference, rows, columns): the reference moved by whole rows and columns, each rounded down (−0.5 is −1,
    /// `Macro Sweep`); a cell past the sheet's edge is #REF!.
    /// </summary>
    private static Operand Offset(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (reference, rowsArgument, columnsArgument) = arguments;
        if (reference.Kind != OperandKind.Reference || reference.AreaCount != 1)
        {
            return reference.IsError ? reference : Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, rowsArgument, out double rows, out var error) || !TryNumber(e, columnsArgument, out double columns, out error))
        {
            return error;
        }

        var area = reference.GetArea(0);
        double firstRow = area.FirstRow + Math.Floor(rows), lastRow = area.LastRow + Math.Floor(rows);
        double firstColumn = area.FirstColumn + Math.Floor(columns), lastColumn = area.LastColumn + Math.Floor(columns);
        if (firstRow < 0 || lastRow > MaxRow || firstColumn < 0 || lastColumn > MaxColumn)
        {
            return Operand.Of(ExcelError.Reference);
        }

        return Operand.Of(new CellArea((int)firstRow, (int)lastRow, (int)firstColumn, (int)lastColumn) { Source = area.Source });
    }

    /// <summary>
    /// ABSREF(text, reference): R1C1 text (<c>R[1]C:R[2]C</c>) read relative to the reference's first cell. Text that
    /// is no reference, a number, a logical value or nothing among them, is #REF! (`Macro Sweep`); a value for the
    /// reference is #VALUE!.
    /// </summary>
    private static Operand AbsRef(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, reference) = arguments;
        if (!textArgument.IsGiven())
        {
            return Operand.Of(ExcelError.Reference);
        }

        if (!TryText(e, textArgument, out string text, out var error))
        {
            return error;
        }

        // An error for the reference is passed on (`Macro Fuzz`: ABSREF("R[1]C[1]",IF(TRUE,#N/A)) is #N/A).
        if (reference.Kind != OperandKind.Reference)
        {
            return reference.IsError ? reference : Operand.Of(ExcelError.Value);
        }

        var origin = reference.GetArea(0);
        var parts = text.Split(':');
        if (parts.Length > 2 || !TryR1C1Cell(parts[0], origin, out int firstRow, out int firstColumn))
        {
            return Operand.Of(ExcelError.Reference);
        }

        int lastRow = firstRow, lastColumn = firstColumn;
        if (parts.Length == 2 && !TryR1C1Cell(parts[1], origin, out lastRow, out lastColumn))
        {
            return Operand.Of(ExcelError.Reference);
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

    // DEREF(reference): the reference's value, 0 for an empty cell (`Macro Fuzz`: FORMULA(DEREF(!H1)) enters 0); any
    // other value is #VALUE!, an error passed on (DEREF(IF(TRUE,1)) is #VALUE!).
    private static Operand Deref(FormulaEvaluator e, in Operand reference)
        => reference.Kind == OperandKind.Reference ? Operand.Of(e.ToValue(reference) is { Kind: ExcelValueKind.Empty } ? 0 : e.ToValue(reference))
            : reference.IsError ? reference : Operand.Of(ExcelError.Value);

    /// <summary>
    /// RELREF(reference, relative to): the reference as R1C1 text relative to the other's first cell, a union's areas
    /// joined by commas (<c>RC,RC[1]</c>). The two on different documents is #VALUE! (`Macro Sweep`: RELREF(E2,!D1));
    /// both on the active sheet is not (`Macro Fuzz`: RELREF(!D1,!R2) is R[-1]C[-14]).
    /// </summary>
    private static Operand RelRef(FormulaEvaluator e, in Operand reference, in Operand relativeTo)
    {
        // An error in either is passed on, the first one's first (`Macro Fuzz`: RELREF(E2,IF(TRUE,#N/A)) is #N/A); any
        // other value is #VALUE!.
        foreach (var argument in (ReadOnlySpan<Operand>)[reference, relativeTo])
        {
            if (argument.Kind != OperandKind.Reference)
            {
                return argument.IsError ? argument : Operand.Of(ExcelError.Value);
            }
        }

        var origin = relativeTo.GetArea(0);
        var sheet = origin.Source ?? e.Calculator;
        for (int i = 0; i < reference.AreaCount; i++)
        {
            if ((reference.GetArea(i).Source ?? e.Calculator) != sheet)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        var text = new System.Text.StringBuilder();
        for (int i = 0; i < reference.AreaCount; i++)
        {
            var area = reference.GetArea(i);
            if (i > 0)
            {
                text.Append(',');
            }

            Cell(text, area.FirstRow, area.FirstColumn);
            if (!area.IsCell)
            {
                Cell(text.Append(':'), area.LastRow, area.LastColumn);
            }
        }

        return Operand.Of(text.ToString());

        void Cell(System.Text.StringBuilder text, int row, int column)
        {
            text.Append('R');
            if (row != origin.FirstRow)
            {
                text.Append('[').Append(row - origin.FirstRow).Append(']');
            }

            text.Append('C');
            if (column != origin.FirstColumn)
            {
                text.Append('[').Append(column - origin.FirstColumn).Append(']');
            }
        }
    }

    /// <summary>
    /// GET.FORMULA(reference): the first cell's formula as R1C1 text, relative references relative to the cell
    /// (<c>=R[-5]C+R2C26</c>); a constant as its text; an empty cell as empty text.
    /// </summary>
    private static Operand GetFormula(FormulaEvaluator e, in Operand operand) => GetFormula(e, operand, r1c1: true);

    // A formula as text, R1C1 style (relative to its cell) or A1 style, as GET.FORMULA and GET.CELL(6) give it.
    private static Operand GetFormula(FormulaEvaluator e, in Operand operand, bool r1c1)
    {
        // An error is passed on (`Macro Sweep`: GET.FORMULA(#N/A) is #N/A). Excel 1.5 reads text as FORMULA.GOTO does,
        // R1C1 from the active cell (`Macro Fuzz`: GET.FORMULA("RC")); 1.00 gives #VALUE! for it.
        CellArea area;
        if (operand.Kind == OperandKind.Reference)
        {
            area = operand.GetArea(0);
        }
        else if (e.Version >= ExcelVersion.Excel150 && operand.Kind == OperandKind.Value && operand.Value is { Kind: ExcelValueKind.Text } value
            && e.Session is { } session && session.TryTextReference(value.Text!, out area))
        {
        }
        else
        {
            return operand.IsError ? operand : Operand.Of(ExcelError.Value);
        }

        var document = (area.Source ?? e.Calculator).Document;
        var cell = document.Cells.Find(area.FirstRow, area.FirstColumn);
        if (cell is null)
        {
            return Operand.Of(string.Empty);
        }

        if (cell.Formula is not { } formula)
        {
            return Operand.Of(cell.Value.Kind == ExcelValueKind.Number
                ? ExcelValueFormatter.FormatEntry(cell.Value.Number, cell.NumberFormat, document, e.Version, e.Language)
                : ConstantText(cell.Value, e.Language));
        }

        // Every cell of an array formula gives the array's formula without braces, counted from its first cell, and
        // every cell of a table its TABLE (`Formula Gaps`).
        if (formula.IsArrayFormula || formula.IsTable)
        {
            return Operand.Of(formula.ToDisplayText(document, new ExcelCellAddress(area.FirstRow, area.FirstColumn),
                r1c1 ? ExcelReferenceStyle.R1C1 : ExcelReferenceStyle.A1, e.Language));
        }

        var text = new TextBuffer(stackalloc char[256]);
        try
        {
            if (!r1c1)
            {
                return Operand.Of(formula.ToText(document, e.Language));
            }

            text.Append('=');
            FormulaDecompiler.AppendR1C1(ref text, formula.Expression, formula.Fixups, document, new ExcelCellAddress(area.FirstRow, area.FirstColumn), e.Language, plusSign: false);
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
            return Operand.Of("=" + ConstantText(e.ToValue(bound), e.Language, quoted: true));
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
                FormulaDecompiler.AppendDefinitionR1C1(ref buffer, found, calculator.Document, e.Language, plusSign: false);
                return Operand.Of(buffer.ToString());
            }
            finally
            {
                buffer.Dispose();
            }
        }

        return Operand.Of(ExcelError.Name);
    }

    /// <summary>
    /// REFTEXT(reference, a1): the reference as absolute text, R1C1 style (<c>R1C25:R2C25</c>) unless <i>a1</i> is TRUE
    /// (<c>$Y$1:$Y$2</c>), a union's areas joined by commas (<c>$D$1,$E$1</c>, `Macro Sweep`), with its document's
    /// name in front once when it is on another (<c>LW!R1C5</c>).
    /// </summary>
    private static Operand RefText(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (reference, style) = arguments;
        if (reference.Kind != OperandKind.Reference)
        {
            return reference.IsError ? reference : Operand.Of(ExcelError.Value);
        }

        if (!TryStyle(e, style, defaultA1: false, out bool a1, out var error))
        {
            return error;
        }

        var area = reference.GetArea(0);
        string text = a1 ? AbsoluteA1(area) : AbsoluteR1C1(area);
        for (int i = 1; i < reference.AreaCount; i++)
        {
            var next = reference.GetArea(i);
            text += "," + (a1 ? AbsoluteA1(next) : AbsoluteR1C1(next));
        }

        if ((area.Source ?? e.Calculator) != e.Calculator)
        {
            if (DocumentName(e, area.Source!) is not { } name)
            {
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            }

            text = QuotedDocument(name) + "!" + text;
        }

        return Operand.Of(text);
    }

    /// <summary>
    /// TEXTREF(text, a1): the reference the text names, read R1C1 style (relative parts from the formula's cell) unless
    /// <i>a1</i> is TRUE, on another document when the text names one (<c>LW!R1C5</c>); #REF! for text
    /// that names none.
    /// </summary>
    private static Operand TextRef(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, style) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryStyle(e, style, defaultA1: false, out bool a1, out error))
        {
            return error;
        }

        return TryReadReference(e, text, a1, out var area) ? Operand.Of(area) : Operand.Of(ExcelError.Reference);
    }

    /// <summary>
    /// INDIRECT(text, a1): the value of the reference the text names, read A1 style unless <i>a1</i> is
    /// FALSE; a range gives its cell in the formula's row or column, as a value always does. #REF! for text that names
    /// no reference.
    /// </summary>
    private static Operand Indirect(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (textArgument, style) = arguments;
        if (!TryText(e, textArgument, out string text, out var error) || !TryStyle(e, style, defaultA1: true, out bool a1, out error))
        {
            return error;
        }

        return TryReadReference(e, text, a1, out var area) ? Operand.Of(e.ToValue(Operand.Of(area))) : Operand.Of(ExcelError.Reference);
    }

    /// <summary>
    /// GET.DEF(definition, document): the name whose definition, as R1C1 text, is the text (the <c>=</c> may be left
    /// out: <c>R1C25</c>, <c>5</c>), on the macro sheet or the document named; #NAME? when no name has it.
    /// </summary>
    private static Operand GetDef(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (definitionArgument, documentArgument) = arguments;
        if (!TryText(e, definitionArgument, out string text, out var error))
        {
            return error;
        }

        var document = e.Calculator.Document;
        if (documentArgument.IsGiven())
        {
            if (!TryText(e, documentArgument, out string documentName, out error))
            {
                return error;
            }

            if (DocumentNamed(e, documentName) is not { } named)
            {
                return Operand.Of(ExcelError.Name);
            }

            document = named.Document;
        }

        string wanted = text.StartsWith('=') ? text : "=" + text;
        Span<char> scratch = stackalloc char[256];
        foreach (var name in document.Names)
        {
            if (name.Definition.IsEmpty)
            {
                continue;
            }

            var buffer = new TextBuffer(scratch);
            try
            {
                buffer.Append('=');
                FormulaDecompiler.AppendDefinitionR1C1(ref buffer, name, document, e.Language, plusSign: false);
                if (ExcelText.Equal(buffer.ToString(), wanted))
                {
                    return Operand.Of(name.Name);
                }
            }
            finally
            {
                buffer.Dispose();
            }
        }

        return Operand.Of(ExcelError.Name);
    }

    /// <summary>
    /// GET.CELL(type, reference): what Excel 1.5 knows of the reference's first cell (the active cell with none): 1 its
    /// reference as text, 2 its row, 3 its column, 4 its value's TYPE (256 when empty), 5 its value, 6 its formula as text (a constant
    /// as GET.FORMULA gives it), 7 its number format, 8 its alignment (1 General to 5 Fill), 9–12 its left, right, top
    /// and bottom borders, 13 shading (Excel 1.x has none), 14 locked, 15 hidden, 16 its column's width in whole characters,
    /// 17 the row height in pixels, 18 and 19 the standard font's name and size, 20 bold, 21 italic, 22 and 23
    /// underline and strike-through (none in Excel 1.x). Any other type is #VALUE!.
    /// </summary>
    private static Operand GetCell(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, reference) = arguments;
        if (!TryNumber(e, typeArgument, out double typeNumber, out var error))
        {
            return error;
        }

        CellArea area;
        if (reference.IsGiven() || arguments.Length > 1)
        {
            // A reference left empty is no reference (`Macro Sweep`: GET.CELL(1,) is #VALUE!).
            if (reference.Kind != OperandKind.Reference)
            {
                return reference.IsError ? reference : Operand.Of(ExcelError.Value);
            }

            area = reference.GetArea(0);
        }
        else if (e.Session is { Active: { } active } session)
        {
            area = CellArea.Of(session.Runner.ActiveCell.Row, session.Runner.ActiveCell.Column) with { Source = active };
        }
        else
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        var source = area.Source ?? e.Calculator;
        var document = source.Document;
        var cell = document.Cells.Find(area.FirstRow, area.FirstColumn);
        var state = document.State;
        int type = (int)Math.Truncate(typeNumber);
        switch ((CellInfo)type)
        {
            case CellInfo.Reference:
            {
                var at = CellArea.Of(area.FirstRow, area.FirstColumn);
                string text = e.Calculator.Document.State.ReferenceStyle == ExcelReferenceStyle.R1C1 ? AbsoluteR1C1(at) : AbsoluteA1(at);
                if (source == e.Calculator)
                {
                    return Operand.Of(text);
                }

                if (DocumentName(e, source) is not { } name)
                {
                    e.Unsupported();
                    return Operand.Of(ExcelError.Value);
                }

                return Operand.Of(QuotedDocument(name) + "!" + text);
            }

            case CellInfo.Row:
                return Operand.Of(area.FirstRow + 1.0);
            case CellInfo.Column:
                return Operand.Of(area.FirstColumn + 1.0);
            case CellInfo.Type:
            {
                var value = source.GetCellValue(area.FirstRow, area.FirstColumn);
                return value.IsEmpty ? Operand.Of(EmptyCellType) : Type(e, Operand.Of(value));
            }
            case CellInfo.Contents:
            {
                var value = source.GetCellValue(area.FirstRow, area.FirstColumn);
                return Operand.Of(value.IsEmpty ? 0 : value);
            }

            case CellInfo.Formula:
                return GetFormula(e, Operand.Of(area), r1c1: state.ReferenceStyle == ExcelReferenceStyle.R1C1 || e.Calculator.Document.State.ReferenceStyle == ExcelReferenceStyle.R1C1);
            case CellInfo.NumberFormat:
                return document.GetNumberFormat(cell?.NumberFormat ?? 0, e.Language) is { } format
                    ? Operand.Of(format.ToText(e.Calculator.Version, e.Language))
                    : Operand.Of(ExcelError.Value);
            case CellInfo.Alignment:
                return Operand.Of((int)(cell?.Alignment ?? ExcelAlignment.General) + 1.0);
            case CellInfo.LeftBorder:
                return Operand.Of(cell?.LeftBorder ?? false);
            case CellInfo.RightBorder:
                return Operand.Of(cell?.RightBorder ?? false);
            case CellInfo.TopBorder:
                return Operand.Of(cell?.TopBorder ?? false);
            case CellInfo.BottomBorder:
                return Operand.Of(cell?.BottomBorder ?? false);
            case CellInfo.Shaded or CellInfo.Underline or CellInfo.StrikeThrough:
                return Operand.Of(false);
            case CellInfo.Locked:
                return Operand.Of(cell?.IsLocked ?? true);
            case CellInfo.Hidden:
                return Operand.Of(cell?.IsHidden ?? false);
            case CellInfo.ColumnWidth:
            {
                return Operand.Of(state.GetColumnWidthInCharacters(area.FirstColumn));
            }

            case CellInfo.RowHeight:
                return Operand.Of((double)state.CachedRowHeight);
            case CellInfo.FontName:
                return FontName(e, state.StandardFont);
            case CellInfo.FontSize:
                return Operand.Of((double)state.StandardFontSize);
            case CellInfo.Bold:
                return Operand.Of(cell?.Bold ?? false);
            case CellInfo.Italic:
                return Operand.Of(cell?.Italic ?? false);
            default:
                return Operand.Of(ExcelError.Value);
        }
    }

    /// <summary>
    /// GET.DOCUMENT(type, name): what Excel 1.5 knows of a document (the active one with no name): 1 its name, 3 its
    /// kind (1 worksheet, 2 chart, 3 macro sheet), 6 whether it has a password, 7 whether its contents are protected,
    /// 9–12 the first and last rows and columns its cells use, 13 its windows, 14 the calculation mode (1 automatic,
    /// 2 automatic except tables, 3 manual), 15 iteration, 16 its most iterations, 17 its largest change, 19 precision
    /// as displayed, 20 the 1904 date system (always, on the Macintosh), 21 and 22 the standard font's name and size,
    /// 23–26 its bold, italic, underline and strike-through (none). Its folder, whether it has changed or is read-only,
    /// whether its windows are protected and whether remote references update (2, 4, 5, 8, 18) are Excel's to know.
    /// Any other type is #VALUE!.
    /// </summary>
    private static Operand UnsupportedValue(FormulaEvaluator e)
    {
        e.Unsupported();
        return Operand.Of(ExcelError.Value);
    }

    private static Operand GetDocument(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, nameArgument) = arguments;
        if (!TryNumber(e, typeArgument, out double typeNumber, out var error))
        {
            return error;
        }

        ExcelCalculator? source;
        string? name;
        var session = e.Session;
        if (nameArgument.IsGiven() || arguments.Length > 1)
        {
            if (!TryText(e, nameArgument, out string text, out error))
            {
                return error;
            }

            source = DocumentNamed(e, text);
            name = text;
            if (session is not null)
            {
                foreach (string window in session.Runner.Windows)
                {
                    if (ExcelText.Equal(window, text))
                    {
                        name = window;
                    }
                }
            }

            // A document that is not open gives #N/A (`Macro Sweep`: GET.DOCUMENT(3,0) and GET.DOCUMENT(3,)).
            if (source is null)
            {
                return Operand.Of(ExcelError.NotAvailable);
            }
        }
        else if (session is { Active: { } active } && session.Runner.Windows.Count > 0)
        {
            source = active;
            name = session.Runner.DocumentNameOf(session.Runner.Windows[0]);
        }
        else if (session is { Active: null, Runner.ActiveChart: not null } && session.Runner.Windows.Count > 0)
        {
            // A chart in front (`Chart Sweep 1.5`): its name, kind 2, no folder while it was never saved, read-only
            // as a document never saved is, and its contents not protected.
            string chartName = session.Runner.DocumentNameOf(session.Runner.Windows[0]);
            return (DocumentInfo)Math.Truncate(typeNumber) switch
            {
                DocumentInfo.Name => Operand.Of(chartName),
                DocumentInfo.Folder => Operand.Of(ExcelError.NotAvailable),
                DocumentInfo.Kind => Operand.Of(2.0),
                DocumentInfo.ReadOnly => Operand.Of(true),
                DocumentInfo.ContentsProtected => Operand.Of(false),
                < DocumentInfo.Name or > DocumentInfo.StrikeThrough => Operand.Of(ExcelError.Value),
                _ => UnsupportedValue(e),
            };
        }
        else
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        var document = source.Document;
        var state = document.State;
        switch ((DocumentInfo)Math.Truncate(typeNumber))
        {
            case DocumentInfo.Name:
                return Operand.Of(name);
            case DocumentInfo.Folder when session?.Runner.Unsaved.Contains(document) == true:
                // A document never saved is in no folder (`Macro Sweep`: GET.DOCUMENT(2) of NEW's worksheet).
                return Operand.Of(ExcelError.NotAvailable);
            case DocumentInfo.Folder when session?.Runner.Mac.DocumentFolder?.Invoke(name) is { } folder:
                return Operand.Of(folder);
            case DocumentInfo.Kind:
                return Operand.Of(document.Kind switch { ExcelDocumentKind.Chart => 2.0, ExcelDocumentKind.MacroSheet => 3.0, _ => 1.0 });
            case DocumentInfo.Changed:
                // Changed since saved: recalculated on opening, as a sheet whose state asks for it is (`Macro Get`), or
                // edited by one of the runner's commands; SET.VALUE does not count.
                return Operand.Of(state.RecalculationState != ExcelRecalculationState.Clean
                    || (session is not null && session.Runner.Changed.Contains(document)));
            case DocumentInfo.ReadOnly when session?.Runner.Unsaved.Contains(document) == true:
                // A document never saved counts as read-only (`Macro Sweep`: GET.DOCUMENT(5) of NEW's worksheet).
                return Operand.Of(true);
            case DocumentInfo.ReadOnly or DocumentInfo.Password or DocumentInfo.WindowsProtected or DocumentInfo.UpdatesRemoteReferences:
                // Read-only (a document in memory is not), and three Excel 1.5 always gives FALSE (4e.01): a password,
                // protected windows, and remote references updating.
                return Operand.Of(false);
            case DocumentInfo.ContentsProtected:
                return Operand.Of(state.IsProtected);
            case >= DocumentInfo.FirstRow and <= DocumentInfo.LastColumn when document.Kind != ExcelDocumentKind.Chart:
            {
                int firstRow = int.MaxValue, lastRow = -1, firstColumn = int.MaxValue, lastColumn = -1;
                foreach (var entry in document.Cells.NonEmptyCells)
                {
                    firstRow = Math.Min(firstRow, entry.Row);
                    lastRow = Math.Max(lastRow, entry.Row);
                    firstColumn = Math.Min(firstColumn, entry.Column);
                    lastColumn = Math.Max(lastColumn, entry.Column);
                }

                if (lastRow < 0)
                {
                    e.Unsupported();
                    return Operand.Of(ExcelError.Value);
                }

                return Operand.Of((int)Math.Truncate(typeNumber) switch { 9 => firstRow, 10 => lastRow, 11 => firstColumn, _ => lastColumn } + 1.0);
            }

            case DocumentInfo.Windows when session is not null:
            {
                int windows = 0;
                foreach (string window in session.Runner.Windows)
                {
                    if (ExcelText.Equal(session.Runner.DocumentNameOf(window), name))
                    {
                        windows++;
                    }
                }

                return Operand.Of((double)windows);
            }

            case DocumentInfo.CalculationMode:
                return Operand.Of(state.CalculationMode switch { ExcelCalculationMode.Manual => 3.0, ExcelCalculationMode.AutomaticExceptTables => 2.0, _ => 1.0 });
            case DocumentInfo.Iteration:
                return Operand.Of(state.Iteration);
            case DocumentInfo.MaxIterations:
                return Operand.Of((double)state.MaxIterations);
            case DocumentInfo.MaxChange:
                return Operand.Of(state.MaxChange);
            case DocumentInfo.PrecisionAsDisplayed:
                return Operand.Of(!state.FullPrecision);
            case DocumentInfo.Date1904:
                return Operand.Of(true);
            case DocumentInfo.FontName:
                return FontName(e, state.StandardFont);
            case DocumentInfo.FontSize:
                return Operand.Of((double)state.StandardFontSize);
            case DocumentInfo.Bold or DocumentInfo.Italic or DocumentInfo.Underline or DocumentInfo.StrikeThrough:
                return Operand.Of(false);
            case DocumentInfo.Folder or DocumentInfo.Windows or (>= DocumentInfo.FirstRow and <= DocumentInfo.LastColumn):
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            default:
                return Operand.Of(ExcelError.Value);
        }
    }

    /// <summary>
    /// GET.WINDOW(type, name): of the window named, or the active window (the runner's first), 1 its title, 2 its number (1, the runner
    /// knowing one window per document), 3 to 6 its place and size, 7 hidden (FALSE), 8 whether it shows formulas, 9
    /// gridlines, 10 headings, 11 zeros (TRUE), 12 the gridline colour, 13 and 14 its first column and row showing, 16
    /// the last row showing with its fraction, 17 the active pane, 18 and 19 whether it is split, from the window the
    /// document saved, and 15 the last column showing; 13 to 16 give a value for each pane of a split window. Any other
    /// type is #VALUE!.
    /// </summary>
    private static Operand GetWindow(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (typeArgument, nameArgument) = arguments;
        if (!TryNumber(e, typeArgument, out double typeNumber, out var error))
        {
            return error;
        }

        var type = (WindowInfo)Math.Truncate(typeNumber);
        if (type is < WindowInfo.Title or > WindowInfo.SplitUpperAndLower)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (e.Session is not { } session || session.Runner.Windows.Count == 0 || (session.Active is null && session.Runner.ActiveChart is null))
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        var runner = session.Runner;
        var document = session.Active?.Document;
        string title = runner.Windows[0];
        if (arguments.Length > 1)
        {
            // A window named: an error is passed on and a range of cells is #VALUE!; anything else is read as text,
            // which an empty argument takes from the last call that named one (left over from memory). A name that
            // is no open window gives 0 whatever the type (`Get Window Names`).
            string? name = runner.LastWindowName;
            if (nameArgument.IsGiven())
            {
                if (nameArgument.Kind == OperandKind.Reference && (nameArgument.AreaCount != 1 || !nameArgument.GetArea(0).IsCell))
                {
                    return Operand.Of(ExcelError.Value);
                }

                if (!e.TryText(e.ToValue(nameArgument), out string text, out var textError))
                {
                    return Operand.Of(textError);
                }

                name = text;

                runner.LastWindowName = name;
            }

            int colon = name?.LastIndexOf(':') ?? -1;
            string? documentName = colon > 0 && int.TryParse(name.AsSpan(colon + 1), out _) ? name![..colon] : name;
            if (documentName is null || runner.Windows.Find(open => ExcelText.Equal(runner.DocumentNameOf(open), documentName)) is not { } open)
            {
                return Operand.Of(0.0);
            }

            if (runner.DocumentTitled(open) is not { Windows.Count: > 0 } named)
            {
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            }

            (document, title) = (named, open);
        }

        // A chart in front (`Chart Sweep 1.5`, `Zoom Probe`): its title and number, never hidden, and its window's place
        // and size as a sheet's, the screen's while FULL has it zoomed.
        if (document is null)
        {
            var chartRect = runner.ActiveChart is { } chart ? runner.ScreenRect(chart) ?? WindowRect.Of(chart) : (WindowRect?)null;
            switch (type)
            {
                case WindowInfo.Title:
                    return Operand.Of(title);
                case WindowInfo.Number:
                    return Operand.Of(1.0);
                case WindowInfo.X when chartRect is { } rect:
                    return Operand.Of(rect.Left + (double)WindowGeometry.Frame);
                case WindowInfo.Y when chartRect is { } rect:
                    return Operand.Of(rect.Top - WindowGeometry.TitleBar + (double)WindowGeometry.Frame);
                case WindowInfo.Width when chartRect is { } rect:
                    return Operand.Of((double)rect.Width);
                case WindowInfo.Height when chartRect is { } rect:
                    return Operand.Of(rect.Height + (double)WindowGeometry.TitleBar);
                case WindowInfo.Hidden:
                    return Operand.Of(false);
                default:
                    e.Unsupported();
                    return Operand.Of(ExcelError.Value);
            }
        }

        if (document.Windows.Count == 0)
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        var window = document.Windows[0];
        switch (type)
        {
            case WindowInfo.Title:
                return Operand.Of(title);
            case WindowInfo.Number:
                return Operand.Of(1.0);
            case WindowInfo.Formulas:
                return Operand.Of(window.DisplayFormulas);
            case WindowInfo.Gridlines:
                return Operand.Of(window.DisplayGridlines);
            case WindowInfo.Headings:
                return Operand.Of(window.DisplayHeadings);
            case WindowInfo.X:
                // The window's place and size from its content rectangle (spec §13): past the frame, above the title
                // bar, its width, and its height with the title bar (`Macro Get`, `Macro Open Items`); a window FULL
                // zoomed gives the screen it fills (`Move Full`, `Macro Probes`).
                return Operand.Of(ShownRect(e, window).Left + (double)WindowGeometry.Frame);
            case WindowInfo.Y:
                return Operand.Of(ShownRect(e, window).Top - WindowGeometry.TitleBar + (double)WindowGeometry.Frame);
            case WindowInfo.Width:
                return Operand.Of((double)ShownRect(e, window).Width);
            case WindowInfo.Height:
                return Operand.Of(ShownRect(e, window).Height + (double)WindowGeometry.TitleBar);
            case WindowInfo.Hidden:
                // Hidden and zeros shown: Excel 1.5 always gives FALSE and TRUE (4e.01).
                return Operand.Of(false);
            case WindowInfo.Zeros:
                return Operand.Of(true);
            case WindowInfo.GridlineColor:
                // The gridline colour, 0 for automatic, else its number from 1 (spec §13).
                return Operand.Of(window.GridlineColor is { } color ? (int)color + 1.0 : 0.0);
            case >= WindowInfo.FirstColumn and <= WindowInfo.LastRow:
            {
                // One value for each pane (4e.01): upper left; then upper right, or lower left when the window is split
                // only across; then lower left and lower right (`Split Windows`). Excel counts the panes from splits it
                // clears while the panes are frozen, so a frozen window gives the upper-left pane's value alone, up to
                // the frozen lines (`Formula Gaps`: columns I to K and rows 6 to 9 give 9, 6, 11 and 9).
                if (type is WindowInfo.LastColumn or WindowInfo.LastRow && document.State.CachedRowHeight == 0)
                {
                    e.Unsupported();
                    return Operand.Of(ExcelError.Value);
                }

                bool across = window.HorizontalSplit != 0 && !window.PanesFrozen, down = window.VerticalSplit != 0 && !window.PanesFrozen;
                int panes = (across ? 2 : 1) * (down ? 2 : 1);
                if (panes == 1)
                {
                    return Operand.Of(PaneValue(window, document.State, type, right: false, lower: false));
                }

                var values = new ExcelValue[1, panes];
                for (int pane = 0; pane < panes; pane++)
                {
                    var (right, lower) = pane switch { 0 => (false, false), 1 => down ? (true, false) : (false, true), 2 => (false, true), _ => (true, true) };
                    values[0, pane] = PaneValue(window, document.State, type, right, lower);
                }

                return Operand.Of(values);
            }

            case WindowInfo.ActivePane:
                return Operand.Of(window.ActivePane + 1.0);
            case WindowInfo.SplitLeftAndRight:
                return Operand.Of(window.VerticalSplit != 0);
            case WindowInfo.SplitUpperAndLower:
                return Operand.Of(window.HorizontalSplit != 0);
            default:
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
        }
    }

    // Where a window shows on the screen: the screen FULL zoomed it to, else its own rectangle.
    private static WindowRect ShownRect(FormulaEvaluator e, ExcelWindow window)
        => e.Session?.Runner.ScreenRect(window) ?? WindowRect.Of(window);

    // GET.CELL's type of an empty cell, where TYPE gives a number's (1).
    private const double EmptyCellType = 256;

    // GET.WINDOW 13 to 16 for one pane: its first column and row, and its last column and row showing with the
    // fraction of them that shows (4e.01, `Split Windows`). A left pane's columns start after the row headings and end
    // at the vertical split, a right pane's start past the split bar; without a split they end before the vertical
    // scroll bar. Rows the same way: an upper pane's start after the heading row and end at the horizontal split, a
    // lower pane's start past the split bar and end before the horizontal scroll bar. Widths double while formulas
    // show; Excel takes them from the macro sheet's (Excel bugs). Excel counts a split hidden for want of room (spec §13)
    // as making panes, but gives the first panes the window without it, and the hidden ones' last column or row as their
    // first.
    private static double PaneValue(ExcelWindow window, ExcelSheetState state, WindowInfo type, bool right, bool lower)
    {
        int width = window.Right - window.Left, height = window.Bottom - window.Top;
        int firstColumn = right ? window.LeftColumnRightPanes : window.LeftColumn;
        int firstRow = lower ? window.TopRowLowerPanes : window.TopRow;
        switch (type)
        {
            case WindowInfo.FirstColumn:
                return firstColumn + 1.0;
            case WindowInfo.FirstRow:
                return firstRow + 1.0;
            case WindowInfo.LastColumn when right && window.VerticalSplit < 0:
                return firstColumn + 1.0;
            case WindowInfo.LastRow when lower && window.HorizontalSplit < 0:
                return firstRow + 1.0;
            case WindowInfo.LastColumn:
            {
                int edge = !right && window.VerticalSplit > 0 ? window.VerticalSplit : width - WindowGeometry.ScrollBar;
                int x = right ? window.VerticalSplit + WindowGeometry.SplitBar : window.DisplayHeadings ? window.RowHeadingWidth : 0;
                int column = firstColumn, columnWidth = 0;
                while (x <= edge && column < ExcelCellGrid.MaxColumns)
                {
                    columnWidth = state.GetColumnWidth(column) << (window.DisplayFormulas ? 1 : 0);
                    x += columnWidth;
                    column++;
                }

                if (column >= ExcelCellGrid.MaxColumns && x <= edge)
                {
                    return ExcelCellGrid.MaxColumns;
                }

                column--;
                return columnWidth == 0 ? column : column + (edge - (x - columnWidth) + 1) / (double)columnWidth;
            }

            default:
            {
                int rowHeight = state.CachedRowHeight;
                int bottom = lower || window.HorizontalSplit <= 0 ? height - WindowGeometry.ScrollBar : window.HorizontalSplit;
                int top = lower ? window.HorizontalSplit + WindowGeometry.SplitBar : window.DisplayHeadings ? rowHeight : 0;
                int pixels = Math.Min(bottom - top + 1, (ExcelCellGrid.MaxRows - firstRow) * rowHeight);
                return firstRow + pixels / rowHeight + (pixels % rowHeight) / (double)rowHeight;
            }
        }
    }

    /// <summary>
    /// GET.WORKSPACE(type): 1 the environment (<c>Macintosh</c>), 2 Excel's version (<c>1.5</c>), 4 whether references
    /// show R1C1 style, and what Excel 1.5 always gives for 3, 5 to 12, 15 and 19 (4e.01). The screen's size (13, 14),
    /// memory (16, 17) and a maths coprocessor (18) come from the runner's <see cref="ExcelMacintosh"/>, and are not
    /// carried out without it. Any other type is #VALUE!.
    /// </summary>
    private static Operand GetWorkspace(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var typeArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (!TryNumber(e, typeArgument, out double typeNumber, out var error))
        {
            return error;
        }

        switch ((WorkspaceInfo)Math.Truncate(typeNumber))
        {
            case WorkspaceInfo.Environment:
                return Operand.Of("Macintosh");
            case WorkspaceInfo.Version:
                return Operand.Of(e.Calculator.Version switch
                {
                    ExcelVersion.Excel100 => "1.00",
                    ExcelVersion.Excel101 => "1.01",
                    ExcelVersion.Excel103 => "1.03",
                    ExcelVersion.Excel104 => "1.04",
                    _ => "1.5",
                });
            case WorkspaceInfo.R1C1:
                return Operand.Of(e.Calculator.Document.State.ReferenceStyle == ExcelReferenceStyle.R1C1);
            case WorkspaceInfo.FixedDecimals or WorkspaceInfo.Mode or WorkspaceInfo.X or WorkspaceInfo.Y:
                // Fixed decimals, the mode (0, ready, while a macro runs) and the workspace's place: Excel 1.5 gives 0
                // (4e.01).
                return Operand.Of(0.0);
            case WorkspaceInfo.ScrollBars or WorkspaceInfo.StatusBar or WorkspaceInfo.FormulaBar or WorkspaceInfo.Mouse:
                // The scroll bars, status bar and formula bar showing, and a mouse: always TRUE.
                return Operand.Of(true);
            case WorkspaceInfo.RemoteRequests:
                return Operand.Of(false);
            case WorkspaceInfo.MenuKey:
                return Operand.Of(ExcelError.NotAvailable);
            case WorkspaceInfo.WindowState:
                return Operand.Of(3.0);
            case WorkspaceInfo.ScreenWidth when e.Session?.Runner.Mac.ScreenWidth is { } width:
                return Operand.Of((double)width);
            case WorkspaceInfo.ScreenHeight when e.Session?.Runner is { Mac.ScreenHeight: { } height } runner:
                return Operand.Of((double)WindowLayout.WorkspaceHeight(height, runner.MessageShown));
            case WorkspaceInfo.FreeMemory when e.Session?.Runner.Mac.FreeMemory is { } free:
                return Operand.Of((double)free);
            case WorkspaceInfo.TotalMemory when e.Session?.Runner.Mac.TotalMemory is { } total:
                return Operand.Of((double)total);
            case WorkspaceInfo.Coprocessor when e.Session?.Runner.Mac.Coprocessor is { } coprocessor:
                return Operand.Of(coprocessor);
            case >= WorkspaceInfo.FixedDecimals and <= WorkspaceInfo.Mouse:
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            default:
                return Operand.Of(ExcelError.Value);
        }
    }

    // A Macintosh font's name, by its number (Inside Macintosh, the Font Manager).
    private static Operand FontName(FormulaEvaluator e, int number)
    {
        string? name = MacFont.FamilyName(number);
        if (name is null)
        {
            e.Unsupported();
            return Operand.Of(ExcelError.Value);
        }

        return Operand.Of(name);
    }

    // The a1 argument of REFTEXT, TEXTREF and INDIRECT: TRUE for A1 style, FALSE for R1C1.
    private static bool TryStyle(FormulaEvaluator e, in Operand style, bool defaultA1, out bool a1, out Operand error)
    {
        a1 = defaultA1;
        error = default;
        if (!style.IsGiven())
        {
            return true;
        }

        if (!FormulaEvaluator.TryBoolean(e.ToValue(style), e.Language, out a1, out var code))
        {
            error = Operand.Of(code);
            return false;
        }

        return true;
    }

    // Reference text: an optional document name and !, then a cell, area, or whole rows or columns, A1 or R1C1 style.
    internal static bool TryReadReference(FormulaEvaluator e, string text, bool a1, out CellArea area)
    {
        area = default;
        var source = e.Calculator;
        string reference = text.Trim();
        int bang = reference.LastIndexOf('!');
        if (bang >= 0)
        {
            string document = reference[..bang];
            if (document.Length >= 2 && document[0] == '\'' && document[^1] == '\'')
            {
                document = document[1..^1].Replace("''", "'");
            }

            if (document.Length == 0 || DocumentNamed(e, document) is not { } found)
            {
                return false;
            }

            source = found;
            reference = reference[(bang + 1)..];
        }

        if (!a1)
        {
            if (!R1C1Formula.TryToA1("=" + reference, e.Cell, out string converted, out int references, bareLines: true, language: e.Language) || references != 1)
            {
                return false;
            }

            reference = converted[1..];
        }

        if (!TryA1Area(reference.Replace("$", string.Empty), out area))
        {
            return false;
        }

        area = area with { Source = source };
        return true;
    }

    // A1 text without dollars: B2, B2:C5, 1:3 (whole rows) or A:C (whole columns).
    private static bool TryA1Area(string text, out CellArea area)
    {
        area = default;
        if (ExcelRange.TryParse(text, out var range))
        {
            area = new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn);
            return true;
        }

        int colon = text.IndexOf(':');
        if (colon <= 0 || colon == text.Length - 1)
        {
            return false;
        }

        string first = text[..colon], last = text[(colon + 1)..];
        if (int.TryParse(first, NumberStyles.None, CultureInfo.InvariantCulture, out int top)
            && int.TryParse(last, NumberStyles.None, CultureInfo.InvariantCulture, out int bottom))
        {
            if (top < 1 || bottom < top || bottom > MaxRow + 1)
            {
                return false;
            }

            area = new CellArea(top - 1, bottom - 1, 0, MaxColumn);
            return true;
        }

        if (TryColumn(first, out int left) && TryColumn(last, out int right) && left <= right)
        {
            area = new CellArea(0, MaxRow, left, right);
            return true;
        }

        return false;

        static bool TryColumn(string letters, out int column)
        {
            column = -1;
            if (letters.Length is < 1 or > 2)
            {
                return false;
            }

            int value = 0;
            foreach (char c in letters)
            {
                if (!char.IsAsciiLetter(c))
                {
                    return false;
                }

                value = value * 26 + (char.ToUpperInvariant(c) - 'A' + 1);
            }

            column = value - 1;
            return column <= MaxColumn;
        }
    }

    private static bool IsWholeRows(in CellArea area) => area.FirstColumn == 0 && area.LastColumn == MaxColumn;

    private static bool IsWholeColumns(in CellArea area) => area.FirstRow == 0 && area.LastRow == MaxRow;

    internal static string AbsoluteR1C1(in CellArea area)
    {
        if (IsWholeRows(area) && !IsWholeColumns(area))
        {
            return area.FirstRow == area.LastRow ? $"R{area.FirstRow + 1}" : $"R{area.FirstRow + 1}:R{area.LastRow + 1}";
        }

        if (IsWholeColumns(area) && !IsWholeRows(area))
        {
            return area.FirstColumn == area.LastColumn ? $"C{area.FirstColumn + 1}" : $"C{area.FirstColumn + 1}:C{area.LastColumn + 1}";
        }

        string first = $"R{area.FirstRow + 1}C{area.FirstColumn + 1}";
        return area.IsCell ? first : first + $":R{area.LastRow + 1}C{area.LastColumn + 1}";
    }

    internal static string AbsoluteA1(in CellArea area)
    {
        if (IsWholeRows(area) && !IsWholeColumns(area))
        {
            return $"${area.FirstRow + 1}:${area.LastRow + 1}";
        }

        if (IsWholeColumns(area) && !IsWholeRows(area))
        {
            string Letters(int column) => new ExcelCellAddress(0, column).ToString()[..^1];
            return $"${Letters(area.FirstColumn)}:${Letters(area.LastColumn)}";
        }

        return CommandSession.Absolute(area);
    }

    // The name of another document's calculator: the active document's window in a command macro, else the name it was
    // linked by.
    internal static string? DocumentName(FormulaEvaluator e, ExcelCalculator source)
        => e.Session is { } session && source == session.Active && session.Runner.Windows.Count > 0
            ? session.Runner.DocumentNameOf(session.Runner.Windows[0])
            : source.LinkName;

    // The calculator of a document named by its window or its name in the external-document table.
    private static ExcelCalculator? DocumentNamed(FormulaEvaluator e, string name)
        => e.Session is { } session && session.Runner.Windows.Count > 0 && ExcelText.Equal(name, session.Runner.DocumentNameOf(session.Runner.Windows[0]))
            ? session.Active
            : e.Calculator.ResolveDocument(name);

    // A document's name as a reference writes it: quoted, quotes doubled, unless it is letters, digits, . and _.
    internal static string QuotedDocument(string name)
    {
        foreach (char c in name)
        {
            if (!(char.IsLetterOrDigit(c) || c is '.' or '_'))
            {
                return "'" + name.Replace("'", "''") + "'";
            }
        }

        return name;
    }

    // A constant as a formula shows it: a number as General does, text as it is (or quoted), and a logical value or an
    // error in the language (VRAI, #VALEUR! in the French 1.01).
    internal static string ConstantText(ExcelValue value, ExcelLanguage language, bool quoted = false) => value.Kind switch
    {
        ExcelValueKind.Number => ExcelValueFormatter.FormatGeneral(value.Number, language.International.DecimalSeparator),
        ExcelValueKind.Text => quoted ? "\"" + value.Text!.Replace("\"", "\"\"") + "\"" : value.Text!,
        ExcelValueKind.Empty => string.Empty,
        _ => language.ValueText(value),
    };

    // An array as constant text in the language: ={1,2;3,4}, or ={1.2;3.4} in the French 1.01.
    internal static string ArrayConstantText(ExcelValue[,] array, ExcelLanguage language)
    {
        var text = new System.Text.StringBuilder("={");
        for (int row = 0; row < array.GetLength(0); row++)
        {
            for (int column = 0; column < array.GetLength(1); column++)
            {
                if (row > 0 || column > 0)
                {
                    text.Append(column == 0 ? language.ArrayRowSeparator : language.ArrayColumnSeparator);
                }

                text.Append(ConstantText(array[row, column], language, quoted: true));
            }
        }

        return text.Append('}').ToString();
    }
}
