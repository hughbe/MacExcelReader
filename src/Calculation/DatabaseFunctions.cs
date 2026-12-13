using MacExcelReader.Internal;

namespace MacExcelReader;

// The database functions DCOUNT, DSUM, DAVERAGE, DMIN, DMAX, DSTDEV and DVAR (12.06 in 1.00, with the criteria
// compiled by 4c.0e and 4c.20 and matched by 12.03; docs/Calculation.md).
internal static partial class WorksheetFunctions
{
    // The comparisons a criterion's operator allows, as 12.03 tests them.
    private const int Less = 1, Same = 2, Greater = 4;

    private enum CriterionKind : byte
    {
        Any,        // an empty criteria cell
        Number,
        Text,
        Logical,    // TRUE, FALSE or an error
        Nothing,    // an operator with nothing after it
        EmptyOnly,  // "="
        NonEmpty,   // "<>"
        Computed,   // under a header that names no field: a formula worked out for each record
    }

    private readonly record struct Criterion(CriterionKind Kind, int Mask, double Number = 0, string? Text = null, bool Prefix = false, bool Wildcards = false, ExcelValue Logical = default);

    /// <summary>
    /// DCOUNT, DSUM, DAVERAGE, DMIN, DMAX, DSTDEV and DVAR: the database's first row names its fields and each row after
    /// it is a record; the criteria's first row names fields too, and each row after it is an alternative whose cells
    /// must all match. The field's numbers in the matching records are then counted, added and so on as COUNT, SUM,
    /// AVERAGE, MIN, MAX, STDEV and VAR do; an error among them is the result, except for DCOUNT.
    /// </summary>
    private static Operand Database(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, FunctionNumber number)
    {
        var (databaseArgument, fieldArgument, criteriaArgument) = arguments;

        // An error given as an argument is the result, the first from the left: DSUM(J1:L5,"Price",#N/A) is #N/A
        // (`Calc Sweep`), and DSUM(J1:L5,#N/A,5) #N/A (`Calc Fuzz S9`).
        foreach (var argument in arguments)
        {
            if (argument.Kind == OperandKind.Value && argument.Value.Kind == ExcelValueKind.Error)
            {
                return argument;
            }
        }

        if (databaseArgument.Kind != OperandKind.Reference || databaseArgument.AreaCount != 1 || criteriaArgument.Kind != OperandKind.Reference || criteriaArgument.AreaCount != 1)
        {
            return Operand.Of(ExcelError.Value);
        }

        var database = databaseArgument.GetArea(0);
        var criteria = criteriaArgument.GetArea(0);

        if (database.Rows < 2 || criteria.Rows < 2)
        {
            return Operand.Of(ExcelError.Value);
        }

        int field = -1;
        if (fieldArgument.IsGiven())
        {
            if (!TryField(e, database, fieldArgument, out field, out var fieldError))
            {
                return fieldError;
            }
        }
        else if (number == FunctionNumber.Dcounta)
        {
            // With no field DCOUNTA counts nothing (Functions 1.5 Stats).
            return Operand.Of(0.0);
        }
        else if (number != FunctionNumber.Dcount)
        {
            return Operand.Of(ExcelError.Value);
        }

        var compiled = CompileCriteria(e, database, criteria, out var columns, out bool elsewhere);
        if (elsewhere)
        {
            // A computed criterion in another document is not worked out.
            e.Unsupported();
        }

        // Its own list: a computed criterion's formula may use the shared one.
        var numbers = new List<double>();
        int records = 0, values = 0;
        for (int row = database.FirstRow + 1; row <= database.LastRow; row++)
        {
            if (!Matches(e, database, criteria, compiled, columns, row))
            {
                continue;
            }

            records++;
            if (field < 0)
            {
                continue;
            }

            var value = field == OffSheetField ? ExcelValue.Empty : e.CellValue(database, row, database.FirstColumn + field);
            if (number == FunctionNumber.Dcounta)
            {
                // DCOUNTA counts every value: numbers, text and the rest.
                values += value.IsEmpty ? 0 : 1;
                continue;
            }

            if (value.Kind == ExcelValueKind.Number)
            {
                numbers.Add(value.Number);
            }
            else if (value.Kind == ExcelValueKind.Error && number != FunctionNumber.Dcount)
            {
                return Operand.Of(value.Error);
            }
        }

        return number switch
        {
            FunctionNumber.Dcount => Operand.Of(field < 0 ? records : numbers.Count),
            FunctionNumber.Dsum => Sum(e, numbers),
            FunctionNumber.Daverage => Average(e, numbers),
            FunctionNumber.Dmin => Min(e, numbers),
            FunctionNumber.Dmax => Max(e, numbers),
            FunctionNumber.Dstdev => StandardDeviation(e, numbers),
            FunctionNumber.Dcounta => Operand.Of((double)values),
            FunctionNumber.Dproduct => Product(e, numbers),
            FunctionNumber.Dstdevp => PopulationStandardDeviation(e, numbers),
            FunctionNumber.Dvarp => PopulationVariance(e, numbers),
            _ => Variance(e, numbers),
        };
    }

    // The field: a column counted from 1 (a number truncated, TRUE as 1), a field name, or a cell holding either.
    private static bool TryField(FormulaEvaluator e, CellArea database, in Operand operand, out int field, out Operand error)
    {
        field = -1;
        error = Operand.Of(ExcelError.Value);
        var value = e.ToValue(operand);
        switch (value.Kind)
        {
            case ExcelValueKind.Error:
                error = Operand.Of(value.Error);
                return false;
            case ExcelValueKind.Text:
                field = FieldNamed(e, database, value);
                return field >= 0;
            case ExcelValueKind.Number or ExcelValueKind.Boolean:
            {
                // A whole number in 16 bits, cut toward zero, so 32768 and up are #VALUE!; then the column, worked out in
                // 16 bits as VLOOKUP's, must not pass the database's last: a field far enough past it wraps negative,
                // passes, and names no cell, so DSUM(J1:L5,32767,N1:N2) is 0 (`Calc Sweep`).
                double number = value.Kind == ExcelValueKind.Boolean ? (value.Boolean ? 1 : 0) : Math.Truncate(value.Number);
                if (number < 1 || number > short.MaxValue)
                {
                    return false;
                }

                short column = (short)(database.FirstColumn + (int)number - 1);
                if (column > database.LastColumn)
                {
                    return false;
                }

                field = column < 0 ? OffSheetField : column - database.FirstColumn;
                return true;
            }

            default:
                return false;
        }
    }

    // A field number that wrapped past the sheet's columns, which names no cell.
    private const int OffSheetField = int.MaxValue;

    // The column whose name in the database's first row is this text, without regard to case (4c.12), or -1.
    private static int FieldNamed(FormulaEvaluator e, CellArea database, ExcelValue name)
    {
        if (name.Kind != ExcelValueKind.Text)
        {
            return -1;
        }

        for (int c = 0; c < database.Columns; c++)
        {
            var header = e.CellValue(database, database.FirstRow, database.FirstColumn + c);
            if (header.Kind == ExcelValueKind.Text && ExcelText.Equal(header.Text!, name.Text!))
            {
                return c;
            }
        }

        return -1;
    }

    /// <summary>
    /// A criteria cell (<c>4c.20</c>): a number or a logical value or error matches the same; text starts with an
    /// optional operator (&lt;, &gt;, &lt;=, &gt;=, = or &lt;&gt;), and the rest is the constant it reads as (a number,
    /// TRUE, FALSE or an error) or else text. Text with no operator matches the start of a record's text; with none,
    /// = or &lt;&gt; it may hold the wildcards ? and *. "=" alone matches an empty cell and "&lt;&gt;" alone any other.
    /// </summary>
    private static Criterion Compile(FormulaEvaluator e, ExcelValue cell)
    {
        switch (cell.Kind)
        {
            case ExcelValueKind.Number:
                return new Criterion(CriterionKind.Number, Same, cell.Number);
            case ExcelValueKind.Boolean or ExcelValueKind.Error:
                return new Criterion(CriterionKind.Logical, Same, Logical: cell);
        }

        string text = cell.Text ?? "";
        int first = 0, second = 0, start = 0;
        bool prefix = false, operatorGiven = false;
        int sign = text.Length > 0 ? text[0] - '=' : 2;
        if (sign is -1 or 1)
        {
            // < or >, then = or (after <) >.
            int next = text.Length > 1 ? text[1] - '=' : 2;
            first = sign;
            start = 1;
            if (next == 0)
            {
                second = 0;
                start = 2;
                operatorGiven = true;
            }
            else if (next == 1 && sign == -1)
            {
                if (text.Length == 2)
                {
                    return new Criterion(CriterionKind.NonEmpty, 0);
                }

                second = 1;
                start = 2;
            }
            else
            {
                second = sign;
                operatorGiven = true;
            }
        }
        else if (sign == 0)
        {
            if (text.Length == 1)
            {
                return new Criterion(CriterionKind.EmptyOnly, 0);
            }

            start = 1;
        }
        else
        {
            prefix = true;
        }

        int mask = (1 << (first + 1)) | (1 << (second + 1));
        var rest = text.AsSpan(start);
        if (rest.IsEmpty)
        {
            return new Criterion(CriterionKind.Nothing, 0);
        }

        if (TryConstant(e, rest, out var constant))
        {
            return constant.Kind == ExcelValueKind.Number
                ? new Criterion(CriterionKind.Number, mask, constant.Number)
                : new Criterion(CriterionKind.Logical, mask, Logical: constant);
        }

        // <, >, <= and >= compare the text as it is; otherwise ? and * are wildcards.
        bool wildcards = !operatorGiven && rest.IndexOfAny('*', '?') >= 0;
        return new Criterion(CriterionKind.Text, mask, Text: rest.ToString(), Prefix: prefix, Wildcards: wildcards);
    }

    // Text read as one constant as a typed entry is (11.13): a number or date as the release's VALUE reads it (spaces, a
    // sign, $, commas, %; `Criteria Typed` in 1.00, 1.01, 1.03 and 1.5), TRUE, FALSE or an error.
    private static bool TryConstant(FormulaEvaluator e, ReadOnlySpan<char> text, out ExcelValue value)
    {
        value = default;
        string trimmed = text.Trim(' ').ToString();
        if (trimmed.Length == 0)
        {
            return false;
        }

        if (ExcelNumberText.TryParse(trimmed, e.Version, e.LocalNow.Year, out double number, out _))
        {
            value = ExcelValue.FromNumber(number);
            return true;
        }

        text = trimmed;

        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
        {
            value = ExcelValue.FromBoolean(text[0] is 'T' or 't');
            return true;
        }

        foreach (var error in (ReadOnlySpan<ExcelError>)[ExcelError.Null, ExcelError.DivideByZero, ExcelError.Value, ExcelError.Reference, ExcelError.Name, ExcelError.Number, ExcelError.NotAvailable])
        {
            if (text.Equals(ExcelValue.FromError(error).ToString(), StringComparison.OrdinalIgnoreCase))
            {
                value = ExcelValue.FromError(error);
                return true;
            }
        }

        return false;
    }

    // Each criteria cell compiled once, row by row, with the database column each criteria column names (−1 for none, a
    // computed criterion). Elsewhere when a computed criterion is in another document.
    private static Criterion[] CompileCriteria(FormulaEvaluator e, CellArea database, CellArea criteria, out int[] columns, out bool elsewhere)
    {
        int width = criteria.Columns;
        var compiled = new Criterion[(criteria.Rows - 1) * width];
        columns = new int[width];
        elsewhere = false;
        for (int c = 0; c < width; c++)
        {
            columns[c] = FieldNamed(e, database, e.CellValue(criteria, criteria.FirstRow, criteria.FirstColumn + c));
            for (int r = 1; r < criteria.Rows; r++)
            {
                var cell = e.CellValue(criteria, criteria.FirstRow + r, criteria.FirstColumn + c);
                elsewhere |= !cell.IsEmpty && columns[c] < 0 && criteria.Source is not null;
                compiled[(r - 1) * width + c] = cell.IsEmpty ? new Criterion(CriterionKind.Any, 0)
                    : columns[c] < 0 ? new Criterion(CriterionKind.Computed, 0)
                    : Compile(e, cell);
            }
        }

        return compiled;
    }

    /// <summary>
    /// Which records of a database (its rows after the first) match the criteria, as the database functions and the
    /// database commands find them, a computed criterion worked out on the criteria's document; null for a database
    /// or criteria with no records.
    /// </summary>
    internal static bool[]? MatchingRecords(FormulaEvaluator e, CellArea database, CellArea criteria)
    {
        if (database.Rows < 2 || criteria.Rows < 2)
        {
            return null;
        }

        var compiled = CompileCriteria(e, database, criteria, out var columns, out _);

        var matches = new bool[database.Rows - 1];
        for (int row = database.FirstRow + 1; row <= database.LastRow; row++)
        {
            matches[row - database.FirstRow - 1] = Matches(e, database, criteria, compiled, columns, row);
        }

        return matches;
    }

    /// <summary>The database column (from 0) a field name names, ignoring case; −1 for none.</summary>
    internal static int DatabaseField(FormulaEvaluator e, CellArea database, ExcelValue name) => FieldNamed(e, database, name);

    // Whether a record matches any criteria row (12.03): every cell of the row must match.
    private static bool Matches(FormulaEvaluator e, CellArea database, CellArea criteria, Criterion[] compiled, int[] columns, int row)
    {
        int width = columns.Length;
        for (int r = 0; r < criteria.Rows - 1; r++)
        {
            bool all = true;
            for (int c = 0; c < width && all; c++)
            {
                var criterion = compiled[r * width + c];
                all = criterion.Kind switch
                {
                    CriterionKind.Any => true,
                    CriterionKind.Computed => ComputedMatches(e, criteria.Source ?? e.Calculator, database, new ExcelCellAddress(criteria.FirstRow + r + 1, criteria.FirstColumn + c), row),
                    _ => Satisfies(criterion, e.CellValue(database, row, database.FirstColumn + columns[c])),
                };
            }

            if (all)
            {
                return true;
            }
        }

        return false;
    }

    private static bool Satisfies(in Criterion criterion, ExcelValue value)
    {
        int order;
        switch (criterion.Kind)
        {
            case CriterionKind.EmptyOnly:
                return value.IsEmpty;
            case CriterionKind.NonEmpty:
                return !value.IsEmpty;
            case CriterionKind.Nothing:
                return false;
            case CriterionKind.Number when value.Kind == ExcelValueKind.Number:
                order = CompareNumbers(value.Number, criterion.Number);
                break;
            case CriterionKind.Logical when value.Kind is ExcelValueKind.Boolean or ExcelValueKind.Error:
            {
                var logical = criterion.Logical;
                if ((value.Kind == ExcelValueKind.Error) != (logical.Kind == ExcelValueKind.Error))
                {
                    return false;
                }

                int left = value.Kind == ExcelValueKind.Error ? (int)value.Error : value.Boolean ? 1 : 0;
                int right = logical.Kind == ExcelValueKind.Error ? (int)logical.Error : logical.Boolean ? 1 : 0;
                order = left.CompareTo(right);
                break;
            }

            case CriterionKind.Text when value.Kind == ExcelValueKind.Text:
                order = criterion.Wildcards
                    ? (WildcardMatch(value.Text!, criterion.Text!, criterion.Prefix) ? 0 : 1)
                    : CompareText(value.Text!, criterion.Text!, criterion.Prefix);
                break;
            default:
                return false;
        }

        int bit = order < 0 ? Less : order > 0 ? Greater : Same;
        return (criterion.Mask & bit) != 0;
    }

    // Numbers compare as Excel's comparison does, by their bits as signed 64-bit integers, the two swapped when both are
    // negative: so −0 is below 0.
    private static int CompareNumbers(double record, double criterion)
    {
        long left = BitConverter.DoubleToInt64Bits(record), right = BitConverter.DoubleToInt64Bits(criterion);
        return (left & right) < 0 ? right.CompareTo(left) : left.CompareTo(right);
    }

    // Text compares without regard to case; with no operator, a record that starts with the criterion is the same.
    private static int CompareText(string record, string criterion, bool prefix)
    {
        if (prefix && record.Length > criterion.Length && ExcelText.Equal(record[..criterion.Length], criterion))
        {
            return 0;
        }

        return Math.Sign(ExcelText.Compare(record, criterion));
    }

    // ? matches any one character and * any run of them, without regard to case (4c.1f); with no operator the pattern
    // need only match the start of the text.
    internal static bool WildcardMatch(string text, string pattern, bool prefix)
    {
        int t = 0, p = 0, star = -1, resume = 0;
        while (t < text.Length)
        {
            if (p < pattern.Length && (pattern[p] == '?' || (pattern[p] != '*' && ExcelText.Equal(pattern[p].ToString(), text[t].ToString()))))
            {
                t++;
                p++;
            }
            else if (p < pattern.Length && pattern[p] == '*')
            {
                star = p++;
                resume = t;
            }
            else if (p == pattern.Length && prefix)
            {
                return true;
            }
            else if (star >= 0)
            {
                p = star + 1;
                t = ++resume;
            }
            else
            {
                return false;
            }
        }

        while (p < pattern.Length && pattern[p] == '*')
        {
            p++;
        }

        return p == pattern.Length;
    }

    // A computed criterion (4c.1b, 4c.1e): its formula, written for the first record, worked out with each reference
    // into the database's columns whose row is relative moved down to the record; or a constant. TRUE, a number other
    // than 0 and the text TRUE match.
    private static bool ComputedMatches(FormulaEvaluator e, ExcelCalculator criteria, CellArea database, ExcelCellAddress cell, int row)
    {
        var stored = criteria.Document.Cells.Find(cell);
        ExcelValue value;
        if (stored?.Formula is { } formula)
        {
            if (!criteria.TryEvaluate(formula, cell, new RecordContext(row - database.FirstRow - 1, database.FirstColumn, database.LastColumn), out value))
            {
                e.Unsupported();
                return false;
            }
        }
        else
        {
            value = criteria.GetCellValue(cell.Row, cell.Column);
        }

        return FormulaEvaluator.TryBoolean(value, e.Language, out bool result, out _) && result;
    }
}
