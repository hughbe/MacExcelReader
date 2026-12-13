using System.Buffers.Binary;
using MacExcelReader.Internal;

namespace MacExcelReader;

// DEFINE.NAME and DELETE.NAME, and the names commands find and define (docs/Calculation.md, "Command macros").
internal sealed partial class CommandSession
{
    /// <summary>
    /// DEFINE.NAME(name, refers to): defines a name on the active document as a reference (written absolute), R1C1
    /// formula text, or a value; with no refers-to, as the selection, each of its ranges (`Macro Fuzz`:
    /// DEFINE.NAME("nu") with D1 and F3 selected defines R1C4,R3C6).
    /// </summary>
    private Operand DefineName(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (nameArgument, refersTo) = arguments;

        // A protected document gives #VALUE! (14.11 in 1.00; `Command Arguments`).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null)
        {
            return Operand.Missing;
        }

        // Text that is not a name gives #VALUE!, as does an error (`Reference Arguments`: DEFINE.NAME(99,1),
        // DEFINE.NAME("",1); `Macro Fuzz`: DEFINE.NAME(#N/A)).
        if (!e.TryText(e.ToValue(nameArgument), out string nameText, out _) || !IsLabelName(nameText, Runner.Language))
        {
            return Operand.Of(ExcelError.Value);
        }

        var document = active.Document;
        string? definition = null;
        var value = default(ExcelValue);
        if (arguments.Length < 2)
        {
            var parts = new string[Runner.Selection.Count];
            for (int i = 0; i < parts.Length; i++)
            {
                var range = Runner.Selection[i];
                parts[i] = Absolute(new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn));
            }

            definition = "=" + string.Join(',', parts);
        }
        else if (refersTo.Kind == OperandKind.Reference)
        {
            // Cells on another document give #REF!; a union defines the name as it (`Other Documents`).
            var parts = new string[refersTo.AreaCount];
            for (int i = 0; i < parts.Length; i++)
            {
                var area = refersTo.GetArea(i);
                if (!IsOn(e, area, active))
                {
                    return Operand.Of(ExcelError.Reference);
                }

                parts[i] = Absolute(area);
            }

            definition = "=" + string.Join(',', parts);
        }
        else
        {
            value = e.ToValue(refersTo);

            // Empty text defines nothing and gives #VALUE! (`Macro Sweep`: DEFINE.NAME("nm","")).
            if (value.Kind == ExcelValueKind.Text && value.Text!.Length == 0)
            {
                return Operand.Of(ExcelError.Value);
            }

            if (value.Kind == ExcelValueKind.Text && value.Text!.StartsWith('='))
            {
                // Text Excel cannot compile, such as A1 references, gives #VALUE! (`Recalculation` R08: "=$D$2").
                if (R1C1Formula.TryParse(value.Text, Runner.ActiveCell, document, addExternalDocuments: true, Runner.Version, Runner.Language) is null || !R1C1Formula.TryToA1(value.Text, Runner.ActiveCell, out definition, out _, language: Runner.Language))
                {
                    return Operand.Of(ExcelError.Value);
                }
            }
        }

        // A macro's type, even 0 or left empty, on a worksheet, which has no macros, gives #VALUE!, after the refers-to is
        // read (`Macro Sweep`; `Macro Fuzz`: DEFINE.NAME("nm",D6,D6) is #REF!).
        if (arguments.Length > 2 && document.Kind == ExcelDocumentKind.Worksheet)
        {
            return Operand.Of(ExcelError.Value);
        }

        var name = FindName(document, nameText);
        if (name is null)
        {
            name = new ExcelDefinedName(nameText);
            document.Names.Add(name);
        }

        if (definition is null)
        {
            if (!DefineAsValue(name, value, document))
            {
                return Operand.Of(false);
            }
        }
        else
        {
            try
            {
                name.SetDefinition(definition, default, document, Runner.Version, Runner.Language);
            }
            catch (ExcelFormulaSyntaxException)
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        PrintNames.Update(document, Runner.Printer.Type);
        Recalculate(active);
        return Operand.Of(true);
    }

    // DELETE.NAME(name): the name is left with no definition, so formulas that use it are #NAME?.
    private Operand DeleteName(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (nameArgument, _) = arguments;

        // A protected document gives #VALUE! (14.11 in 1.00; `Command Arguments`).
        if (active?.Document.State.IsProtected == true)
        {
            return Operand.Of(ExcelError.Value);
        }

        // No name is no label, #VALUE! (`Macro Sweep`: DELETE.NAME()).
        if (active is not null && arguments.Length == 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (active is null || !e.TryText(e.ToValue(nameArgument), out string nameText, out _))
        {
            return Operand.Missing;
        }

        // Text that is not a name gives #VALUE!, and a name the document lacks TRUE (`Reference Arguments`:
        // DELETE.NAME(99), DELETE.NAME("nothere")).
        if (!IsLabelName(nameText, Runner.Language))
        {
            return Operand.Of(ExcelError.Value);
        }

        if (FindName(active.Document, nameText) is not { } name)
        {
            return Operand.Of(true);
        }

        name.Definition = ReadOnlyMemory<byte>.Empty;
        PrintNames.Update(active.Document, Runner.Printer.Type);
        Recalculate(active);
        return Operand.Of(true);
    }

    private static ExcelDefinedName? FindName(ExcelDocument document, string text)
    {
        foreach (var name in document.Names)
        {
            if (ExcelText.Equal(name.Name, text))
            {
                return name;
            }
        }

        return null;
    }

    // Defines a name as a value: a number token holding it to its last digit (a whole number to 65535 as an integer,
    // unless worked out as a fraction), or text, TRUE, FALSE or an error as their constants. False for text too long
    // for a definition.
    internal static bool DefineAsValue(ExcelDefinedName name, ExcelValue value, ExcelDocument document, bool fraction = false)
    {
        if (value.Kind is ExcelValueKind.Number or ExcelValueKind.Empty)
        {
            double number = value.IsEmpty ? 0 : value.Number;
            byte[] tokens;
            if (!fraction && number is >= 0 and <= ushort.MaxValue && number == Math.Floor(number) && !double.IsNegative(number))
            {
                tokens = [0x1E, 0, 0];
                BinaryPrimitives.WriteUInt16BigEndian(tokens.AsSpan(1), (ushort)number);
            }
            else
            {
                tokens = new byte[9];
                tokens[0] = 0x1F;
                BinaryPrimitives.WriteDoubleBigEndian(tokens.AsSpan(1), number);
            }

            name.Definition = tokens;
            return true;
        }

        try
        {
            name.SetDefinition("=" + (value.Kind == ExcelValueKind.Text ? "\"" + value.Text!.Replace("\"", "\"\"") + "\"" : value.ToString()), default, document);
            return true;
        }
        catch (ExcelFormulaSyntaxException)
        {
            return false;
        }
    }

    internal static string Absolute(CellArea area)
    {
        static string Cell(int row, int column)
        {
            string a1 = new ExcelCellAddress(row, column).ToString();
            int digits = a1.IndexOfAny("0123456789".ToCharArray());
            return "$" + a1[..digits] + "$" + a1[digits..];
        }

        return area.IsCell ? Cell(area.FirstRow, area.FirstColumn) : Cell(area.FirstRow, area.FirstColumn) + ":" + Cell(area.LastRow, area.LastColumn);
    }
}
