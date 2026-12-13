using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

// Calls to function macros, and the functions that steer a macro as it runs: ARGUMENT, RESULT, RETURN, the loops,
// SET.NAME and SET.VALUE (docs/Calculation.md, "Function macros").
internal sealed partial class FormulaEvaluator
{
    /// <summary>
    /// A call to a function macro (function 255, spec §15.4): the first operand is the macro's name, a reference to the
    /// cell it starts at on a macro sheet, and the rest are its arguments. The macro sheet's calculator runs it.
    /// </summary>
    private void CallFunctionMacro(int start, int argumentCount)
    {
        var target = _stack[start];

        // A macro on a document that is not open, just after an import, is #REF! (`COMMISSION TEMPLATE`).
        if (_missingExternal || (Current.MissingDocumentsAreErrors && ToValue(target).Kind == ExcelValueKind.Error))
        {
            _count = start;
            Push(Operand.Of(ExcelError.Reference));
            return;
        }

        // A call to a name with no definition is the name's #NAME? (`Clip Shown`: Excel 1.00, which has no CHAR function,
        // gives ="a"&CHAR(9)&"b" #NAME?, CHAR an undefined name).
        if (target.Kind != OperandKind.Reference && ToValue(target) is { Kind: ExcelValueKind.Error } error)
        {
            _count = start;
            Push(Operand.Of(error));
            return;
        }

        if (target.Kind != OperandKind.Reference || target.AreaCount != 1)
        {
            Unsupported();
            return;
        }

        var area = target.GetArea(0);
        var macro = area.Source ?? Current;
        if (macro.Document.Kind != ExcelDocumentKind.MacroSheet)
        {
            Unsupported();
            return;
        }

        // Each argument as the caller sees it: its value, taken in the caller's row or column, and the operand itself
        // with its cells tied to the caller's document.
        var arguments = new MacroArgument[argumentCount - 1];
        for (int i = 1; i < argumentCount; i++)
        {
            var operand = _stack[start + i];
            arguments[i - 1] = new MacroArgument(WithSource(operand, Current), ToValue(operand), operand.Kind == OperandKind.Missing);
        }

        var caller = new CellArea(Cell.Row, Cell.Row, Cell.Column, Cell.Column) { Source = Current };
        if (!macro.TryRunFunctionMacro(new ExcelCellAddress(area.FirstRow, area.FirstColumn), arguments, caller, _calculator.CurrentRun?.Session, _calculator.CurrentRun?.ErrorHandling, out var returned, out var resultType))
        {
            Unsupported();
            return;
        }

        // A reference RETURN gave: taken whole (an array- or reference-class call) under RESULT(8), it is the same
        // cells on the calling sheet; otherwise its value, the cell in the caller's row or column of the macro sheet's.
        _count = start;
        if (returned.Kind == OperandKind.Reference && CallClass != TokenClass.Value && (resultType & ExcelValueTypes.Reference) != 0)
        {
            var areas = new CellArea[returned.AreaCount];
            for (int i = 0; i < areas.Length; i++)
            {
                areas[i] = returned.GetArea(i) with { Source = _source };
            }

            Push(Operand.Of(areas));
            return;
        }

        // A reference RESULT allows gives its value as it is; anything else is converted to RESULT's type.
        var value = ToValue(returned);
        Push(Operand.Of(returned.Kind == OperandKind.Reference && (resultType & ExcelValueTypes.Reference) != 0 ? value : ConvertToType(value, resultType)));
    }

    private static Operand WithSource(in Operand operand, ExcelCalculator source)
    {
        if (operand.Kind != OperandKind.Reference)
        {
            return operand;
        }

        var areas = new CellArea[operand.AreaCount];
        for (int i = 0; i < areas.Length; i++)
        {
            var area = operand.GetArea(i);
            areas[i] = area with { Source = area.Source ?? source };
        }

        return Operand.Of(areas);
    }

    /// <summary>
    /// The functions that steer a function macro as it runs: ARGUMENT (83) binds a name to the next argument,
    /// converted to its type (7, a number, text or a logical value, unless given; a missing one is #N/A); RESULT (171)
    /// sets the type of the result; RETURN (55) ends the run with its value; GOTO (53) carries on from a cell.
    /// </summary>
    // The functions that steer a macro's run and read or set its state, rather than work out a value.
    private static bool IsMacroControl(FunctionNumber number)
        => number is FunctionNumber.Goto or FunctionNumber.Halt or FunctionNumber.Return or FunctionNumber.Argument or FunctionNumber.Error
            or FunctionNumber.Caller or FunctionNumber.Result or FunctionNumber.SetValue or FunctionNumber.SetName
            or FunctionNumber.Step or FunctionNumber.For or FunctionNumber.While or FunctionNumber.Next or FunctionNumber.Break
            or FunctionNumber.Wait;

    // A command that failed, giving #VALUE! or #REF! (docs/Calculation.md, "Error checking"): with error checking on, the
    // host answers Excel's alert, Continue leaving the cell the error and Halt ending the run; after ERROR(TRUE, ref) the
    // run goes on from that macro instead; after ERROR(FALSE) the run carries on. False when it is not carried out.
    private bool TryReportFailure(MacroRun run, ref Operand result)
    {
        var handling = run.ErrorHandling;
        var kind = result.Value.Error == ExcelError.Reference ? ExcelMacroErrorKind.IllegalReference : ExcelMacroErrorKind.Failed;
        result = Operand.Of(kind == ExcelMacroErrorKind.IllegalReference ? ExcelError.Reference : ExcelError.Value);
        if (handling.Checking)
        {
            if (run.Session?.Runner.MacroError is not { } answer)
            {
                return false;
            }

            if (!answer(new ExcelMacroError(Cell, kind)))
            {
                run.Halted = true;
                handling.Owner.Halted = true;
            }
        }
        else if (handling.Macro is { } macro)
        {
            // Excel goes back to the run's own loop for it, which the runner does only from the run itself.
            if (handling.Owner != run)
            {
                return false;
            }

            run.Jump = macro;
        }

        return true;
    }

    private Operand MacroControl(MacroRun run, FunctionNumber number, ReadOnlySpan<Operand> arguments)
    {
        switch (number)
        {
            case FunctionNumber.Error:
            {
                // ERROR(checking, ref): checking on or off; on with a macro on the macro sheet sends failures to it,
                // without the alert. Left out, checking stays as it was; the macro is dropped either way.
                var (checkingArgument, macroArgument) = arguments;
                var handling = run.ErrorHandling;
                if (checkingArgument.IsGiven())
                {
                    if (!TryBoolean(ToValue(checkingArgument), Version, out bool checking, out _))
                    {
                        return Operand.Of(ExcelError.Value);
                    }

                    handling.Checking = checking;
                }

                handling.Macro = null;
                if (handling.Checking && macroArgument.IsGiven())
                {
                    if (macroArgument.Kind != OperandKind.Reference || (macroArgument.GetArea(0).Source ?? _calculator) != _calculator)
                    {
                        return Operand.Missing;
                    }

                    var area = macroArgument.GetArea(0);
                    handling.Checking = false;
                    handling.Macro = new ExcelCellAddress(area.FirstRow, area.FirstColumn);
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Argument:
            {
                var (nameArgument, typeArgument) = arguments;
                if (!nameArgument.IsGiven() || !TryText(ToValue(nameArgument), out string name, out _))
                {
                    return Operand.Missing;
                }

                var type = AnyValue;
                if (typeArgument.IsGiven())
                {
                    if (!TryNumber(ToValue(typeArgument), out double typeNumber, out _))
                    {
                        return Operand.Missing;
                    }

                    type = (ExcelValueTypes)(int)typeNumber;
                }

                var argument = run.Next < run.Arguments.Length ? run.Arguments[run.Next] : new MacroArgument(Operand.Missing, default, Missing: true);
                run.Next++;
                if ((type & ExcelValueTypes.Reference) != 0)
                {
                    // A reference: one on the macro sheet is bound as it is. Excel leaves the name as it was for one
                    // from the calling sheet (#N/A in the Function Macros sample); the calculator does the same.
                    if (argument.Raw.Kind == OperandKind.Reference && argument.Raw.AreaCount == 1
                        && (argument.Raw.GetArea(0).Source ?? _calculator) == _calculator)
                    {
                        _calculator.MacroNames[name] = argument.Raw;
                    }
                    else if (type == ExcelValueTypes.Reference)
                    {
                        return Operand.Of(true);
                    }
                    else
                    {
                        _calculator.MacroNames[name] = Operand.Of(ConvertMacroValue(argument, type));
                    }
                }
                else
                {
                    _calculator.MacroNames[name] = Operand.Of(ConvertMacroValue(argument, type));
                }

                return Operand.Of(true);
            }

            case FunctionNumber.Result:
                if (arguments is [var resultArgument, ..] && resultArgument.IsGiven() && TryNumber(ToValue(resultArgument), out double resultType, out _))
                {
                    run.ResultType = (ExcelValueTypes)(int)resultType;
                }

                return Operand.Of(true);
            case FunctionNumber.Return:
                run.Returned = arguments is [var returned, ..] && returned.IsGiven() ? WithSource(returned, _calculator) : Operand.Of(true);
                return Operand.Of(true);
            case FunctionNumber.Halt:
                // HALT ends the run; the call is #N/A.
                run.Halted = true;
                return Operand.Of(true);
            case FunctionNumber.Caller:
                // A macro started as a command has no calling cell (`Macro Sweep`: CALLER() in Go is #REF!).
                return run.Caller is { } caller ? Operand.Of(caller) : Operand.Of(ExcelError.Reference);
            case FunctionNumber.Step or FunctionNumber.Wait:
                // STEP shows Excel's single-step dialog and WAIT pauses until a time; neither changes anything.
                return Operand.Of(true);
            case FunctionNumber.SetName:
                return SetName(run, arguments);
            case FunctionNumber.For:
                return For(run, arguments);
            case FunctionNumber.While:
                return While(run, arguments);
            case FunctionNumber.Next:
                return Next(run);
            case FunctionNumber.Break:
            {
                // BREAK leaves the innermost loop: the run carries on after its NEXT. With none it is an error.
                if (run.Loops.Count == 0)
                {
                    return Operand.Of(ExcelError.Value);
                }

                var loop = run.Loops[^1];
                run.Loops.RemoveAt(run.Loops.Count - 1);
                SkipLoop(run, loop.Start);
                return Operand.Of(true);
            }
            case var command when !IsMacroControl(command):
                return run.Session!.Command(this, number, arguments);
            case FunctionNumber.SetValue:
            {
                // SET.VALUE(cells, values): the macro sheet's cells take the values, each the matching element.
                var (cells, values) = arguments;
                if (!values.IsGiven())
                {
                    return Operand.Missing;
                }

                // A reference to another document gives #VALUE!, and so does `!N5`, the active document's, even while
                // the macro sheet is the active document (`Macro Errors 3`, `Macro Errors 4`).
                if (cells.Kind != OperandKind.Reference || cells.GetArea(0).Source is not null)
                {
                    return Operand.Of(ExcelError.Value);
                }

                for (int i = 0; i < cells.AreaCount; i++)
                {
                    var area = cells.GetArea(i);
                    for (int r = 0; r < area.Rows; r++)
                    {
                        for (int c = 0; c < area.Columns; c++)
                        {
                            var value = values.IsArrayLike ? Element(values, r, c) : ToValue(values);
                            _calculator.SetMacroValue(area.FirstRow + r, area.FirstColumn + c, value);
                        }
                    }
                }

                return Operand.Of(true);
            }

            default:
                // GOTO(cell).
                if (arguments is not [var target, ..] || target.Kind != OperandKind.Reference || target.AreaCount != 1
                    || (target.GetArea(0).Source ?? _calculator) != _calculator)
                {
                    return Operand.Missing;
                }

                run.Jump = new ExcelCellAddress(target.GetArea(0).FirstRow, target.GetArea(0).FirstColumn);
                return Operand.Of(true);
        }
    }

    /// <summary>
    /// FOR(counter, start, end, step): the counter (a name, as ARGUMENT binds one) starts at start; the cells down to
    /// the matching NEXT run while it has not passed end, NEXT adding step (1 if left out) each time. A loop that starts
    /// past its end is skipped.
    /// </summary>
    private Operand For(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        var (counterArgument, startArgument, endArgument, stepArgument) = arguments;
        if (arguments.Length < 3 || !TryText(ToValue(counterArgument), out string counter, out _))
        {
            return Operand.Missing;
        }

        double step = 1;
        if (!TryNumber(ToValue(startArgument), out double start, out var code) || !TryNumber(ToValue(endArgument), out double end, out code)
            || (stepArgument.IsGiven() && !TryNumber(ToValue(stepArgument), out step, out code)))
        {
            return Operand.Of(code);
        }

        bool whole = start == Math.Floor(start) && step == Math.Floor(step);
        if (ReadsAsReference(counter))
        {
            // Excel refuses a name that reads as a reference (r, r2): no loop starts, and the run goes on to the next
            // cell, so the body runs once and its NEXT is an error too (`Macro Loops`, `Macro Open Items`).
            return Operand.Of(ExcelError.Value);
        }

        if (!SetCounter(counter, start, whole))
        {
            return Operand.Missing;
        }

        if (step >= 0 ? start > end : start < end)
        {
            SkipLoop(run, Cell);
        }
        else
        {
            run.Loops.Add(new MacroLoop(Cell, counter, end, step, whole));
        }

        return Operand.Of(true);
    }

    /// <summary>WHILE(test): the cells down to the matching NEXT run while the test is TRUE; NEXT works it out again.</summary>
    private Operand While(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        if (arguments is not [var testArgument])
        {
            return Operand.Of(ExcelError.Value);
        }

        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        if (!TryBoolean(ToValue(testArgument), Version, out bool test, out var code))
        {
            return Operand.Of(code);
        }

        if (test)
        {
            run.Loops.Add(new MacroLoop(Cell, null, 0, 0, Whole: true));
        }
        else
        {
            SkipLoop(run, Cell);
        }

        return Operand.Of(true);
    }

    /// <summary>
    /// NEXT(): the end of the innermost loop. A WHILE is worked out again; a FOR's counter, read from its name (which
    /// SET.NAME may have changed), takes its step, and the loop runs again unless that passes the end.
    /// </summary>
    private Operand Next(MacroRun run)
    {
        if (run.Loops.Count == 0)
        {
            // A NEXT with no loop is an error, and the run goes on.
            return Operand.Of(ExcelError.Value);
        }

        var loop = run.Loops[^1];
        if (loop.Counter is not { } counter)
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
            run.Jump = loop.Start;
            return Operand.Of(true);
        }

        // A counter that is no longer a number, or a fraction where start and step were whole (SET.NAME of 1.5 in a loop
        // from 1, `Macro Open Items`), ends the loop.
        if (!TryNumber(NameValue(counter), out double value, out _) || (loop.Whole && value != Math.Floor(value)))
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
            return Operand.Of(true);
        }

        value += loop.Step;
        if (!SetCounter(counter, value, loop.Whole))
        {
            return Operand.Missing;
        }

        if (loop.Step >= 0 ? value <= loop.End : value >= loop.End)
        {
            run.Jump = new ExcelCellAddress(loop.Start.Row + 1, loop.Start.Column);
        }
        else
        {
            run.Loops.RemoveAt(run.Loops.Count - 1);
        }

        return Operand.Of(true);
    }

    // Whether a name reads as a reference, which Excel 1.5 refuses as a name to set (15.08 there): a cell in A1 style
    // (R2) or rows, columns or a cell in R1C1 style (R, R2, C3, R1C1, R[-1]C).
    internal static bool ReadsAsReference(ReadOnlySpan<char> name) => ReadsAsA1Reference(name) || ReadsAsR1C1Reference(name);

    // A1 to IV16384.
    internal static bool ReadsAsA1Reference(ReadOnlySpan<char> name)
    {
        var span = name;
        int letters = 0;
        while (letters < span.Length && char.IsAsciiLetter(span[letters]))
        {
            letters++;
        }

        if (letters is 1 or 2 && letters < span.Length && Digits(span[letters..]) is > 0 and <= 16384
            && (letters == 1 || char.ToUpperInvariant(span[0]) < 'I' || (char.ToUpperInvariant(span[0]) == 'I' && char.ToUpperInvariant(span[1]) <= 'V')))
        {
            return true;
        }

        return false;
    }

    private static int Digits(ReadOnlySpan<char> s)
    {
        foreach (char c in s)
        {
            if (!char.IsAsciiDigit(c))
            {
                return -1;
            }
        }

        return s.Length <= 5 ? int.Parse(s, System.Globalization.CultureInfo.InvariantCulture) : int.MaxValue;
    }

    // R, C, RnCn and the like.
    internal static bool ReadsAsR1C1Reference(ReadOnlySpan<char> span)
    {
        int i = 0;
        bool any = Part(span, 'R', ref i);
        any |= Part(span, 'C', ref i);
        return any && i == span.Length;

        static bool Part(ReadOnlySpan<char> s, char letter, ref int i)
        {
            if (i >= s.Length || char.ToUpperInvariant(s[i]) != letter)
            {
                return false;
            }

            i++;
            if (i < s.Length && s[i] == '[')
            {
                int close = s[i..].IndexOf(']');
                if (close < 0)
                {
                    return false;
                }

                i += close + 1;
            }
            else
            {
                while (i < s.Length && char.IsAsciiDigit(s[i]))
                {
                    i++;
                }
            }

            return true;
        }
    }

    // FOR's counter is a name on the macro sheet holding its value: an integer while start and step are whole numbers,
    // else a double even when whole (`n` is 3 as 1F 4008… in Macro Loops), as Excel 1.5 saves it.
    private bool SetCounter(string counter, double value, bool whole)
    {
        var document = _calculator.Document;
        _calculator.MacroNames.Remove(counter);
        var name = document.FindName(counter);
        if (name is null)
        {
            name = new ExcelDefinedName(counter);
            document.Names.Add(name);
        }

        return CommandSession.DefineAsValue(name, value, document, fraction: !whole);
    }

    // A name's value as a formula on the macro sheet sees it: a number constant read straight from its definition.
    private ExcelValue NameValue(string name)
    {
        if (!_calculator.MacroNames.ContainsKey(name) && _calculator.Document.FindName(name) is { } defined)
        {
            var tokens = defined.Definition.Span;
            if (tokens.Length == 3 && tokens[0] == 0x1E)
            {
                return BinaryPrimitives.ReadUInt16BigEndian(tokens[1..]);
            }

            if (tokens.Length == 9 && tokens[0] == 0x1F)
            {
                return BinaryPrimitives.ReadDoubleBigEndian(tokens[1..]);
            }
        }

        try
        {
            return _calculator.TryEvaluate(ExcelFormula.Parse("=" + name, _calculator.Document), Cell, out var value) ? value : ExcelValue.FromError(ExcelError.Name);
        }
        catch (ExcelFormulaSyntaxException)
        {
            return ExcelValue.FromError(ExcelError.Name);
        }
    }

    // Carries the run on after the NEXT that matches a FOR or WHILE: the first below it, in its column, that closes no
    // loop opened in between; past the sheet's end when there is none.
    private void SkipLoop(MacroRun run, ExcelCellAddress start)
    {
        var cells = _calculator.Document.Cells;
        int depth = 0;
        for (int row = start.Row + 1; row < cells.RowCount; row++)
        {
            if (cells.Find(row, start.Column)?.Formula is not { } formula)
            {
                continue;
            }

            if (Calls(formula.Expression, FunctionNumber.For) || Calls(formula.Expression, FunctionNumber.While))
            {
                depth++;
            }
            else if (Calls(formula.Expression, FunctionNumber.Next) && depth-- == 0)
            {
                run.Jump = new ExcelCellAddress(row + 1, start.Column);
                return;
            }
        }

        run.Jump = new ExcelCellAddress(cells.RowCount, start.Column);
    }

    // Whether a formula calls a function.
    private static bool Calls(ReadOnlySpan<byte> expression, FunctionNumber function)
    {
        foreach (var token in FormulaTokens.Enumerate(expression))
        {
            int p = token.Offset + 1;
            int number = token.Code switch
            {
                0x21 or 0x39 => expression[p] + (token.Code == 0x39 ? 256 : 0),
                0x22 or 0x3A => expression[p + 1] + (token.Code == 0x3A ? 256 : 0),
                _ => -1,
            };
            if (number == (int)function)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// SET.NAME(name, value): defines a name on the macro sheet as a reference, written absolute (one on another
    /// document as an external reference to it), or as a value, worked out now; with no value the name is deleted, so
    /// formulas that use it are #NAME?. It replaces what ARGUMENT bound to the name.
    /// </summary>
    private Operand SetName(MacroRun run, ReadOnlySpan<Operand> arguments)
    {
        var (nameArgument, valueArgument) = arguments;
        if (arguments.Length == 0)
        {
            return Operand.Missing;
        }

        // An error for the name, or text that is not a name, is refused with #VALUE! (`Macro Errors 2`: SET.NAME(1/0,1),
        // SET.NAME("1x",1)); so is a name that reads as a reference, and the name is left as it was.
        if (!TryText(ToValue(nameArgument), out string text, out _))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (ReadsAsReference(text) || !CommandSession.IsLabelName(text))
        {
            return Operand.Of(ExcelError.Value);
        }

        bool given = valueArgument.IsGiven();
        string? reference = null;
        if (given && valueArgument.Kind == OperandKind.Reference && (reference = ReferenceDefinition(run, valueArgument)) is null)
        {
            return Operand.Missing;
        }

        // An array is defined as an array constant (`Macro Sweep`: SET.NAME("nm2",{1,2,3}) is TRUE).
        if (given && valueArgument.Array is { } array)
        {
            reference = ArrayConstant(array);
        }

        var document = _calculator.Document;
        _calculator.MacroNames.Remove(text);
        var name = document.FindName(text);
        if (!given)
        {
            if (name is not null)
            {
                name.Definition = ReadOnlyMemory<byte>.Empty;
            }

            return Operand.Of(true);
        }

        if (name is null)
        {
            name = new ExcelDefinedName(text);
            document.Names.Add(name);
        }

        if (reference is null)
        {
            return CommandSession.DefineAsValue(name, ToValue(valueArgument), document) ? Operand.Of(true) : Operand.Missing;
        }

        name.SetDefinition(reference, default, document);
        return Operand.Of(true);
    }

    // An array as constant text: ={1,2;3,4}.
    private static string ArrayConstant(ExcelValue[,] array)
    {
        var text = new System.Text.StringBuilder("={");
        for (int row = 0; row < array.GetLength(0); row++)
        {
            for (int column = 0; column < array.GetLength(1); column++)
            {
                if (row + column > 0)
                {
                    text.Append(column == 0 ? ';' : ',');
                }

                text.Append(WorksheetFunctions.ConstantText(array[row, column], quoted: true));
            }
        }

        return text.Append('}').ToString();
    }

    // A reference as a name's definition: absolute, and on another document named by the window it is in; a union as
    // each of its areas in turn (`Macro Sweep`: SET.NAME("nm2",(D1,E1)) and SET.NAME("nm2",(!D1,!E1)) are TRUE). Null
    // for one the runner cannot name.
    private string? ReferenceDefinition(MacroRun run, in Operand reference)
    {
        var source = reference.GetArea(0).Source ?? _calculator;
        string prefix;
        if (source == _calculator)
        {
            prefix = "";
        }
        else if (run.Session is { } session && source == session.Active && session.Runner.Windows.Count > 0)
        {
            // The macro sheet links to the document, as the definition's external reference needs.
            string document = session.Runner.Windows[0];
            var links = _calculator.Document.ExternalDocuments;
            if (!links.Exists(link => ExcelText.Equal(link.Name, document)))
            {
                links.Add(new ExcelExternalDocument(document));
            }

            prefix = "'" + document.Replace("'", "''") + "'!";
        }
        else
        {
            return null;
        }

        var text = new System.Text.StringBuilder("=");
        for (int i = 0; i < reference.AreaCount; i++)
        {
            var area = reference.GetArea(i);
            if ((area.Source ?? _calculator) != source)
            {
                return null;
            }

            text.Append(i > 0 ? "," : "").Append(prefix).Append(CommandSession.Absolute(area));
        }

        return text.ToString();
    }

    // ARGUMENT's and RESULT's type when none is given: a number, text or a logical value.
    internal const ExcelValueTypes AnyValue = ExcelValueTypes.Number | ExcelValueTypes.Text | ExcelValueTypes.Logical;

    private ExcelValue ConvertMacroValue(in MacroArgument argument, ExcelValueTypes type)
        => argument.Missing ? ExcelValue.FromError(ExcelError.NotAvailable) : ConvertToType(argument.Value, type);

    /// <summary>
    /// A value as ARGUMENT's or RESULT's type wants it (1 number, 2 text, 4 logical, added together): an error, or a
    /// value of an accepted kind, stays; anything else is converted to the first accepted kind it can be, or #VALUE!.
    /// </summary>
    public ExcelValue ConvertToType(ExcelValue value, ExcelValueTypes type)
    {
        var kind = value.Kind switch
        {
            ExcelValueKind.Number or ExcelValueKind.Empty => ExcelValueTypes.Number,
            ExcelValueKind.Text => ExcelValueTypes.Text,
            ExcelValueKind.Boolean => ExcelValueTypes.Logical,
            _ => ExcelValueTypes.Error,
        };
        if (kind == ExcelValueTypes.Error || (type & kind) != 0)
        {
            return value.IsEmpty ? 0 : value;
        }

        if ((type & ExcelValueTypes.Number) != 0 && TryNumber(value, out double number, out _))
        {
            return number;
        }

        if ((type & ExcelValueTypes.Text) != 0 && TryText(value, out string text, out _))
        {
            return text;
        }

        if ((type & ExcelValueTypes.Logical) != 0 && TryBoolean(value, Version, out bool logical, out _))
        {
            return logical;
        }

        return ExcelValue.FromError(ExcelError.Value);
    }
}
