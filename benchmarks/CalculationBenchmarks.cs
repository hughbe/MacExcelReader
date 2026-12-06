using System.Buffers;
using BenchmarkDotNet.Attributes;

namespace MacExcelReader.Benchmarks;

/// <summary>
/// Benchmarks for calculation: recalculating a large generated sheet whole and after one change, a command macro's loop,
/// and the text and WKS exports.
/// </summary>
[MemoryDiagnoser]
public class CalculationBenchmarks
{
    private const int Rows = 2000;

    private ExcelDocument _sheet = null!;
    private ExcelCalculator _calculator = null!;
    private ExcelDocument _macros = null!;
    private readonly ArrayBufferWriter<byte> _output = new();

    [GlobalSetup]
    public void Setup()
    {
        _sheet = CreateFormulaSheet(Rows);
        _calculator = new ExcelCalculator(_sheet);
        _calculator.Recalculate();
        _macros = CreateLoopMacro(500);
    }

    [Benchmark]
    public int RecalculateAll() => _calculator.Recalculate();

    [Benchmark]
    public int RecalculateChange()
    {
        _sheet.Cells[Rows / 2, 0].SetNumber(7);
        return _calculator.Recalculate([new ExcelCellAddress(Rows / 2, 0)]);
    }

    [Benchmark]
    public bool RunLoopMacro()
    {
        var runner = new ExcelMacroRunner(_macros, ExcelVersion.Excel150) { ActiveDocument = ExcelDocument.CreateWorksheet() };
        return runner.Run("Go");
    }

    [Benchmark]
    public int ExportText()
    {
        _output.ResetWrittenCount();
        _sheet.ExportText(_output);
        return _output.WrittenCount;
    }

    [Benchmark]
    public int ExportWks()
    {
        _output.ResetWrittenCount();
        _sheet.ExportWks(_output);
        return _output.WrittenCount;
    }

    /// <summary>
    /// Creates a worksheet whose rows hold a number and formulas over it: arithmetic, a short SUM, IF giving text, a
    /// VLOOKUP into the first two columns, joined text and a date.
    /// </summary>
    internal static ExcelDocument CreateFormulaSheet(int rows)
    {
        var document = ExcelDocument.CreateWorksheet();
        string[] formulas =
        [
            "=A{0}*2+1",
            "=SUM(A{0}:B{0})+MAX(A{0},B{0})",
            "=IF(B{0}>100,\"big\",\"small\")",
            "=VLOOKUP(A{0},$A$1:$B$" + rows + ",2)",
            "=D{0}&\" \"&TEXT(C{0},\"0.00\")",
            "=DATE(1984,1,A{0})",
            "=ROUND(SQRT(ABS(C{0}))/3,2)",
        ];
        for (int row = 0; row < rows; row++)
        {
            document.Cells[row, 0].SetNumber(row * 1.5);
            for (int i = 0; i < formulas.Length; i++)
            {
                document.Cells[row, i + 1].SetFormula(ExcelFormula.Parse(string.Format(formulas[i], row + 1), document));
            }
        }

        return document;
    }

    /// <summary>Creates a macro sheet whose Go macro enters a value and a formula in each of the first rows of the sheet.</summary>
    internal static ExcelDocument CreateLoopMacro(int count)
    {
        var macros = ExcelDocument.CreateMacroSheet();
        var go = new ExcelDefinedName("Go") { MacroKind = ExcelMacroKind.Command };
        go.SetDefinition("=$A$1", default, macros);
        macros.Names.Add(go);
        string[] lines =
        [
            $"=FOR(\"i\",1,{count})",
            "=SELECT(OFFSET(!$A$1,i-1,0))",
            "=FORMULA(i*2)",
            "=SELECT(OFFSET(!$B$1,i-1,0))",
            "=FORMULA(\"=RC[-1]+1\")",
            "=NEXT()",
            "=RETURN()",
        ];
        for (int i = 0; i < lines.Length; i++)
        {
            macros.Cells[i, 0].SetFormula(ExcelFormula.Parse(lines[i], macros, ExcelVersion.Excel150, addExternalDocuments: true));
        }

        return macros;
    }
}
