using System.Text.RegularExpressions;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;

namespace MacExcelReader.Tests;

/// <summary>
/// Compiles every C# example in the README and docs/Usage.md against the library, so a change to the API that breaks
/// one fails here. Each example is compiled as the body of a method. A name it uses without declaring, which an
/// earlier example or the text around it introduces (<c>document</c>, <c>fonts</c>, <c>chart</c>), becomes a
/// parameter of the type <see cref="Context"/> gives it; any other name, and any other error, fails the test.
/// </summary>
public partial class DocumentationTests
{
    private static readonly string DocsDirectory = Path.Combine(AppContext.BaseDirectory, "Docs");

    // The names the examples take from around them, and their types.
    private static readonly Dictionary<string, string> Context = new()
    {
        ["bytes"] = "byte[]",
        ["calculator"] = "ExcelCalculator",
        ["cell"] = "ExcelCell",
        ["chart"] = "ChartDocument",
        ["clock"] = "TimeProvider",
        ["data"] = "byte[]",
        ["document"] = "ExcelDocument",
        ["folder"] = "string",
        ["fonts"] = "MacFontSet",
        ["fonts103"] = "MacFontSet",
        ["format"] = "ExcelNumberFormat",
        ["formula"] = "ExcelFormula",
        ["macros"] = "ExcelDocument",
        ["macroSheet"] = "ExcelDocument",
        ["main"] = "Chart",
        ["newChart"] = "ChartDocument",
        ["Open"] = "Func<string, ExcelDocument?>",
        ["options"] = "ExcelPrintPreviewOptions",
        ["printing"] = "ChartPrinting",
        ["record"] = "byte[]",
        ["Send"] = "Action<byte[]>",
        ["sheet"] = "ExcelDocument",
        ["stream"] = "Stream",
        ["total"] = "double",
        ["Use"] = "Action<ReadOnlySpan<char>>",
        ["workspace"] = "ExcelWorkspace",
        ["Write"] = "Action<ReadOnlySpan<char>>",
    };

    private const string Usings = """
        using System;
        using System.Buffers;
        using System.Collections.Generic;
        using System.IO;
        using System.Linq;
        using System.Text;
        using System.Threading;
        using System.Threading.Tasks;
        using MacExcelReader;
        using MacExcelReader.Charts;
        using MacExcelReader.Rendering;
        using MacOSRoman;

        """;

    private static readonly Lazy<List<MetadataReference>> References = new(() =>
    {
        var references = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator)
            .Select(path => (MetadataReference)MetadataReference.CreateFromFile(path)).ToList();
        references.Add(MetadataReference.CreateFromFile(typeof(ExcelDocument).Assembly.Location));
        references.Add(MetadataReference.CreateFromFile(typeof(MacRoman).Assembly.Location));
        return references;
    });

    // A Windows checkout may give the documents CRLF line endings.
    private static string ReadDocument(string file) => File.ReadAllText(Path.Combine(DocsDirectory, file)).ReplaceLineEndings("\n");

    public static TheoryData<string, int> Examples()
    {
        var data = new TheoryData<string, int>();
        foreach (string file in new[] { "README.md", "Usage.md" })
        {
            string text = ReadDocument(file);
            foreach (Match block in CodeBlock().Matches(text))
            {
                data.Add(file, LineOf(text, block.Index));
            }
        }

        return data;
    }

    [Theory]
    [MemberData(nameof(Examples))]
    public void Example_Compiles(string file, int line)
    {
        string text = ReadDocument(file);
        var block = CodeBlock().Matches(text).Single(match => LineOf(text, match.Index) == line);

        // `{ ... }` stands for code the reader writes; `using` directives go before the method.
        string code = Elision().Replace(block.Groups[1].Value, "{ }");
        var usings = new List<string>();
        code = UsingDirective().Replace(code, match =>
        {
            usings.Add(match.Value);
            return "";
        });

        var parameters = new List<string>();
        while (true)
        {
            var errors = Compile(usings, parameters, code);
            var undeclared = errors.Where(error => error.Id == "CS0103")
                .Select(error => UndeclaredName().Match(error.GetMessage()).Groups[1].Value)
                .Where(name => Context.ContainsKey(name) && !parameters.Any(p => p.EndsWith(" " + name, StringComparison.Ordinal)))
                .Distinct()
                .ToList();
            if (undeclared.Count == 0)
            {
                Assert.True(errors.Count == 0, $"{file}:{line}: " + string.Join("; ", errors.Select(error => $"{error.Id} {error.GetMessage()}")));
                return;
            }

            parameters.AddRange(undeclared.Select(name => $"{Context[name]} {name}"));
        }
    }

    private static List<Diagnostic> Compile(List<string> usings, List<string> parameters, string code)
    {
        string source = Usings + string.Join("\n", usings)
            + $"\nstatic class Example\n{{\n    static async Task Run({string.Join(", ", parameters)})\n    {{\n{code}\n    }}\n}}\n";
        var tree = CSharpSyntaxTree.ParseText(source, new CSharpParseOptions(LanguageVersion.Preview));
        var compilation = CSharpCompilation.Create("Example", [tree], References.Value,
            new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));

        // A line that names a property to show it (`state.CalculationMode;`) is not a statement, and is allowed.
        return compilation.GetDiagnostics()
            .Where(diagnostic => diagnostic.Severity == DiagnosticSeverity.Error && diagnostic.Id != "CS0201")
            .ToList();
    }

    private static int LineOf(string text, int index) => text.AsSpan(0, index).Count('\n') + 1;

    [GeneratedRegex("```csharp\n(.*?)```", RegexOptions.Singleline)]
    private static partial Regex CodeBlock();

    [GeneratedRegex(@"\{ (\.\.\.|…) \}")]
    private static partial Regex Elision();

    [GeneratedRegex(@"^using [A-Za-z.]+;\r?\n", RegexOptions.Multiline)]
    private static partial Regex UsingDirective();

    [GeneratedRegex("'(.*?)'")]
    private static partial Regex UndeclaredName();
}
