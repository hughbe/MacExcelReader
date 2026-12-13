using MacExcelReader.Internal;

namespace MacExcelReader;

// ALERT and INPUT (docs/Calculation.md, "Command macros").
internal sealed partial class CommandSession
{
    // ALERT(message, type): TRUE for OK, FALSE for Cancel, which only type 1 offers.
    private Operand Alert(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        var (messageArgument, typeArgument) = arguments;
        if (Runner.Alert is null || arguments.Length < 2 || !e.TryText(e.ToValue(messageArgument), out string message, out _)
            || !e.TryNumber(e.ToValue(typeArgument), out double type, out _))
        {
            return Operand.Missing;
        }

        // A type other than 1 to 3 gives #VALUE! (`Macro Errors 2`: ALERT("x",9)).
        if ((int)type is < (int)ExcelAlertType.Confirmation or > (int)ExcelAlertType.Caution)
        {
            return Operand.Of(ExcelError.Value);
        }

        var kind = (ExcelAlertType)(int)type;
        bool ok = Runner.Alert(message, kind);
        return Operand.Of(kind != ExcelAlertType.Confirmation || ok);
    }

    // The types INPUT asks for (none, 0, for a formula).
    private const ExcelValueTypes InputTypes = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical
        | ExcelValueTypes.Reference | ExcelValueTypes.Error | ExcelValueTypes.Array;

    // INPUT(prompt, type, title) (Excel 1.5, `Macro Open Items`): FALSE for Cancel; otherwise what was typed, asked for
    // again until the type can take it, as Excel asks after "Number is invalid".
    private Operand Input(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (promptArgument, typeArgument, titleArgument) = arguments;
        if (Runner.Input is null || active is null || arguments.Length < 2 || !e.TryText(e.ToValue(promptArgument), out string prompt, out _)
            || !e.TryNumber(e.ToValue(typeArgument), out double typeNumber, out _))
        {
            return Operand.Missing;
        }

        var type = (ExcelValueTypes)(int)typeNumber;
        string title = "Input";
        // Excel takes any type, 99 included, and asks (`Macro Errors 3`: INPUT("x",99) cancelled gives FALSE).
        if (typeNumber < 0
            || (titleArgument.IsGiven() && !e.TryText(e.ToValue(titleArgument), out title, out _)))
        {
            return Operand.Missing;
        }

        for (int asked = 0; asked < 100; asked++)
        {
            string? answer = Runner.Input(prompt, type, title);
            if (answer is null)
            {
                return Operand.Of(false);
            }

            if (ReadAnswer(e, answer, type, active) is { Kind: not OperandKind.Missing } result)
            {
                return result;
            }
        }

        return Operand.Missing;
    }

    // What INPUT makes of an answer, or Missing for one the type cannot take. Type 0 gives a formula as R1C1 text relative
    // to the active cell (=E1*2 typed in A1 is =RC[4]*2); a formula is otherwise worked out on the active document, its
    // value given the type. A reference (8) is read A1 style on the active document, an array (64) from its braces.
    // Where the type takes text (2) any other answer is the text as typed; otherwise it is read as a typed entry, an
    // error constant included, and given the type as ARGUMENT gives its value one.
    private Operand ReadAnswer(FormulaEvaluator e, string answer, ExcelValueTypes type, ExcelCalculator active)
    {
        if (answer.StartsWith('='))
        {
            ExcelFormula formula;
            try
            {
                formula = ExcelFormula.Parse(answer, active.Document, Runner.Version, language: Runner.Language);
            }
            catch (ExcelFormulaSyntaxException)
            {
                return Operand.Missing;
            }

            if (type == ExcelValueTypes.None)
            {
                var text = new TextBuffer(stackalloc char[256]);
                try
                {
                    text.Append('=');
                    FormulaDecompiler.AppendR1C1(ref text, formula.Expression, formula.Fixups, active.Document, Runner.ActiveCell, Runner.Language, plusSign: false);
                    return Operand.Of(text.ToString());
                }
                finally
                {
                    text.Dispose();
                }
            }

            if (!active.TryEvaluate(formula, Runner.ActiveCell, out var worked))
            {
                e.Unsupported();
                return Operand.Of(ExcelError.Value);
            }

            return Typed(e.ConvertToType(worked, type), worked);
        }

        var value = e.Language.TryParseError(answer.Trim(' '), out var error) ? ExcelValue.FromError(error) : TypedEntry.Value(answer, e.Version, e.Language, e.LocalNow.Year, out _);
        if (type == ExcelValueTypes.None)
        {
            // Type 0 makes any other answer a formula of its typed value: `5` is `=5` and `abc` is `="abc"`, in Excel
            // 1.00 and 1.5 (`Formula Gaps`).
            return Operand.Of("=" + WorksheetFunctions.ConstantText(value, e.Language, quoted: true));
        }

        if ((type & ExcelValueTypes.Reference) != 0 && WorksheetFunctions.TryReadReference(e, answer, a1: true, out var area))
        {
            return Operand.Of(area.Source == e.Calculator ? area with { Source = active } : area);
        }

        if ((type & ExcelValueTypes.Array) != 0 && TryArrayConstant(answer, e.Version, e.Language, e.LocalNow.Year, out var array))
        {
            return Operand.Of(array);
        }

        if ((type & ExcelValueTypes.Text) != 0)
        {
            return Operand.Of(answer);
        }

        return Typed(e.ConvertToType(value, type), value);

        // A conversion that fails is no answer: Excel asks again.
        static Operand Typed(ExcelValue converted, ExcelValue original)
            => converted.Kind == ExcelValueKind.Error && original.Kind != ExcelValueKind.Error ? Operand.Missing : Operand.Of(converted);
    }

    // An array typed in braces: rows parted by semicolons and elements by commas, each read as a typed entry, text in
    // quotes as it is.
    private static bool TryArrayConstant(string text, ExcelVersion version, ExcelLanguage language, int year, out ExcelValue[,] array)
    {
        array = new ExcelValue[0, 0];
        var span = text.AsSpan().Trim(' ');
        if (span.Length < 2 || span[0] != '{' || span[^1] != '}')
        {
            return false;
        }

        var rows = span[1..^1].ToString().Split(language.ArrayRowSeparator);
        var cells = rows.Select(row => row.Split(language.ArrayColumnSeparator)).ToArray();
        int columns = cells[0].Length;
        if (cells.Any(row => row.Length != columns))
        {
            return false;
        }

        array = new ExcelValue[cells.Length, columns];
        for (int r = 0; r < cells.Length; r++)
        {
            for (int c = 0; c < columns; c++)
            {
                string element = cells[r][c].Trim(' ');
                array[r, c] = element.Length >= 2 && element[0] == '"' && element[^1] == '"' ? element[1..^1].Replace("\"\"", "\"")
                    : language.TryParseError(element, out var error) ? ExcelValue.FromError(error)
                    : TypedEntry.Value(element, version, language, year, out _);
            }
        }

        return true;
    }
}
