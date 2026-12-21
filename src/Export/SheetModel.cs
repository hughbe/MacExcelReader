using MacExcelReader.Internal;

namespace MacExcelReader.Export;

// A cell's formatting, as both formats' style tables hold it (spec §9).
internal readonly record struct CellStyle(int NumberFormat, ExcelAlignment Alignment, bool Bold, bool Italic,
    bool LeftBorder, bool RightBorder, bool TopBorder, bool BottomBorder, bool Locked, bool Hidden)
{
    public static CellStyle Default => new(0, ExcelAlignment.General, false, false, false, false, false, false, Locked: true, Hidden: false);

    public static CellStyle FromWords(ushort word1, ushort word2) => new(
        CellWords.NumberFormat(word1), CellWords.Alignment(word1),
        CellWords.Has(word2, CellWords.BoldBit), CellWords.Has(word2, CellWords.ItalicBit),
        CellWords.Has(word2, CellWords.LeftBorderBit), CellWords.Has(word2, CellWords.RightBorderBit),
        CellWords.Has(word2, CellWords.TopBorderBit), CellWords.Has(word2, CellWords.BottomBorderBit),
        CellWords.Has(word2, CellWords.LockedBit), CellWords.Has(word2, CellWords.HiddenBit));

    // Which of the sheet's four fonts it uses: plain, bold, italic, bold italic.
    public int Font => (Bold ? 1 : 0) | (Italic ? 2 : 0);

    public bool HasBorder => LeftBorder || RightBorder || TopBorder || BottomBorder;
}

internal enum ExportCellKind
{
    Blank,
    Value,
    Formula,
    // A cell of an array formula other than its top-left one.
    ArrayMember,
    // A result cell of a table.
    TableMember,
}

internal sealed class ExportCell
{
    public int Row { get; init; }

    public int Column { get; init; }

    public int Style { get; init; }

    public ExportCellKind Kind { get; set; }

    // The value, or a formula's current result.
    public ExcelValue Value { get; set; }

    public FormulaNode? Formula { get; set; }

    public bool Volatile { get; init; }

    // For the top-left cell of an array formula: its range.
    public ExcelRange? ArrayRange { get; init; }

    // For the top-left result cell of a table: the results' range and its inputs.
    public ExcelRange? TableRange { get; init; }

    public ExcelCellAddress? RowInput { get; init; }

    public ExcelCellAddress? ColumnInput { get; init; }

    // Whether the table's row or column input cell was deleted (spec §12.6); its address is then the cell it was.
    public bool RowInputDeleted { get; init; }

    public bool ColumnInputDeleted { get; init; }

    // For an array or table member: the top-left cell.
    public ExcelCellAddress? Anchor { get; init; }
}

internal sealed class ExportName(ExcelDefinedName source, int index, string name, FormulaNode? definition)
{
    public ExcelDefinedName Source { get; } = source;

    // Its 1-based place among the document's names, which name tokens use.
    public int Index { get; } = index;

    // The name as written, or for a built-in name its English name (Print_Area).
    public string Name { get; set; } = name;

    public BuiltInName BuiltIn { get; init; }

    public FormulaNode? Definition { get; } = definition;
}

// The built-in names the formats share, by BIFF's codes (OOo §5.67).
internal enum BuiltInName
{
    None = -1,
    Criteria = 5,
    PrintArea = 6,
    PrintTitles = 7,
}

internal sealed class ExportLink(int index, string documentName, ExcelExportLink target)
{
    // Its 1-based place in the external documents.
    public int Index { get; } = index;

    public string DocumentName { get; } = documentName;

    public ExcelExportLink Target { get; } = target;

    // The document itself: Excel 1.03 and later name it with an empty string (spec §8).
    public bool IsSelf => DocumentName.Length == 0;

    // Whichever sheet is active (=!A1), which a workbook has no way to say.
    public bool IsActiveSheet => DocumentName == "\0";
}

// What the two exports share: the document's cells, styles, number formats, names and links, worked out once.
internal sealed class SheetModel
{
    // Characters a sheet name cannot hold.
    private static ReadOnlySpan<char> SheetNameInvalid => [':', '\\', '/', '?', '*', '[', ']'];
    public const int MaxSheetName = 31;

    // The rows and columns the format's sheets have.
    private readonly int _rows, _columns;

    // A sheet name not yet in the workbook, whatever its case: the name cleaned, or with " (2)", " (3)" and so on.
    public static string UniqueSheetName(string name, ISet<string> used)
    {
        string first = CleanSheetName(name);
        string sheet = first;
        for (int n = 2; !used.Add(sheet); n++)
        {
            string suffix = $" ({n})";
            sheet = first[..Math.Min(first.Length, MaxSheetName - suffix.Length)] + suffix;
        }

        return sheet;
    }

    public SheetModel(ExcelDocument document, ExcelExportOptions? options, string extension, int rows, int columns)
    {
        (_rows, _columns) = (rows, columns);
        Document = document;
        options ??= new ExcelExportOptions();
        Language = options.Language ?? ExcelLanguage.English;
        SheetName = CleanSheetName(options.SheetName);
        Styles.Add(CellStyle.Default);
        StyleIndex[CellStyle.Default] = 0;

        var linkTarget = options.LinkTarget ?? (name => new ExcelExportLink(ExcelExportOptions.GetFileName(name) + extension, ExcelExportOptions.DefaultSheetName));
        for (int i = 0; i < document.ExternalDocuments.Count; i++)
        {
            string name = document.ExternalDocuments[i].Name;
            var target = name.Length == 0 || name == "\0" ? default : linkTarget(name);
            Links.Add(new ExportLink(i + 1, name, target with { Sheet = CleanSheetName(target.Sheet) }));
        }

        ReadNames();
        ReadCells();
    }

    public ExcelDocument Document { get; }

    public ExcelLanguage Language { get; }

    public string SheetName { get; }

    public bool IsMacroSheet => Document.Kind == ExcelDocumentKind.MacroSheet;

    public List<CellStyle> Styles { get; } = [];

    public Dictionary<CellStyle, int> StyleIndex { get; } = [];

    public List<ExportCell> Cells { get; } = [];

    public List<ExportName> Names { get; } = [];

    public List<ExportLink> Links { get; } = [];

    public List<ExcelExportIssue> Issues { get; } = [];

    // The text of a number format, as English Excel writes it.
    public string NumberFormatText(int index)
    {
        var format = Document.GetNumberFormat(index, ExcelLanguage.English) ?? ExcelNumberFormat.BuiltIn[0];
        return format.ToText(Document.Version == ExcelFormatVersion.Version18 ? ExcelVersion.Excel150 : ExcelVersion.Excel100);
    }

    // The sheet's font, by family name and size in points; a family the table does not know is Geneva, the
    // application font.
    public string FontName => MacFont.FamilyName(Document.State.StandardFont) ?? "Geneva";

    public int FontSize => Document.State.StandardFontSize is > 0 and var size ? size : 10;

    public ExportName? NameAt(int index) => index >= 1 && index <= _namesByIndex.Length ? _namesByIndex[index - 1] : null;

    public ExportLink? LinkAt(int index) => index >= 1 && index <= Links.Count ? Links[index - 1] : null;

    // The width of a column in characters of the font's digits, as GET.CELL gives it.
    public double ColumnCharacters(int column) => Document.State.GetColumnWidthInCharacters(column);

    private ExportName?[] _namesByIndex = [];

    private void ReadNames()
    {
        _namesByIndex = new ExportName?[Document.Names.Count];
        for (int i = 0; i < Document.Names.Count; i++)
        {
            var source = Document.Names[i];
            var builtIn = BuiltInOf(source.Name);
            var definition = source.Definition.IsEmpty ? null : FormulaTree.ReadDefinition(source);
            string name = builtIn switch
            {
                BuiltInName.PrintArea => "Print_Area",
                BuiltInName.PrintTitles => "Print_Titles",
                BuiltInName.Criteria => "Criteria",
                _ => source.Name,
            };
            var export = new ExportName(source, i + 1, name, definition) { BuiltIn = builtIn };
            _namesByIndex[i] = export;
            Names.Add(export);
        }

        RenameNames();
    }

    // Renames the names the format cannot hold: each character a name cannot have becomes an underscore, and a name that
    // starts with a digit or a point, or that the format's grid reads as a cell (TAX1 in xlsx), gets one in front, as
    // Excel does when it opens an older workbook. Excel 1.x's own names have only letters, digits, points and underscores,
    // but a SYLK file can define any (docs/Import.md).
    private void RenameNames()
    {
        var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        List<ExportName>? renamed = null;
        foreach (var name in Names)
        {
            if (name.BuiltIn != BuiltInName.None)
            {
                continue;
            }

            if (IsName(name.Name))
            {
                used.Add(name.Name);
            }
            else
            {
                (renamed ??= []).Add(name);
            }
        }

        foreach (var name in renamed ?? [])
        {
            string text = string.Create(name.Name.Length, name.Name, static (span, name) =>
            {
                for (int i = 0; i < span.Length; i++)
                {
                    span[i] = IsNameCharacter(name[i]) ? name[i] : '_';
                }
            });

            while (!IsName(text) || !used.Add(text))
            {
                text = "_" + text;
            }

            Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.NameRenamed, null, name.Source.Name));
            name.Name = text;
        }
    }

    private bool IsName(string text)
    {
        foreach (char c in text)
        {
            if (!IsNameCharacter(c))
            {
                return false;
            }
        }

        return text.Length > 0 && (char.IsLetter(text[0]) || text[0] is '_' or '\\') && !XlsxFormulaWriter.IsCellLike(text, _rows, _columns);
    }

    private static bool IsNameCharacter(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?';

    private BuiltInName BuiltInOf(string name)
    {
        if (NameKey.Equal(name, Language.PrintAreaName))
        {
            return BuiltInName.PrintArea;
        }

        if (NameKey.Equal(name, Language.PrintTitlesName))
        {
            return BuiltInName.PrintTitles;
        }

        return NameKey.Equal(name, Language.CriteriaName) ? BuiltInName.Criteria : BuiltInName.None;
    }

    private void ReadCells()
    {
        var grid = Document.Cells;
        for (int row = 0; row < grid.RowCount; row++)
        {
            for (int column = 0; column < grid.ColumnCount; column++)
            {
                grid.GetWords(row, column, out _, out ushort word1, out ushort word2);
                var type = CellWords.Type(word1);
                var style = CellStyle.FromWords(word1, word2);
                if (type == ExcelCellType.Empty && style == CellStyle.Default)
                {
                    continue;
                }

                if (!StyleIndex.TryGetValue(style, out int styleIndex))
                {
                    styleIndex = Styles.Count;
                    Styles.Add(style);
                    StyleIndex[style] = styleIndex;
                }

                // Only an imported text file has cells past Excel 1.x's own sheet.
                if (row >= _rows || column >= _columns)
                {
                    Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.CellLeftOut, new ExcelCellAddress(row, column), null));
                    continue;
                }

                if (type == ExcelCellType.Empty)
                {
                    Cells.Add(new ExportCell { Row = row, Column = column, Style = styleIndex, Kind = ExportCellKind.Blank });
                    continue;
                }

                var cell = grid.Find(row, column)!;
                var exported = cell.Formula is { } formula
                    ? FormulaCell(row, column, styleIndex, formula)
                    : new ExportCell { Row = row, Column = column, Style = styleIndex, Kind = ExportCellKind.Value, Value = cell.Value };

                // An error code Excel does not define, left over from memory by a WKS import or by INSERT on hidden
                // columns, is shown as #ERR and its code (docs/ExcelBugs.md). Later formats hold only the defined
                // errors, so the cell gets that text.
                if (exported.Value.Kind == ExcelValueKind.Error && !Enum.IsDefined(exported.Value.Error))
                {
                    exported.Value = ExcelValue.FromText(ExcelLanguage.English.ErrorText(exported.Value.Error));
                    Issues.Add(new ExcelExportIssue(ExcelExportIssueKind.ErrorWrittenAsText, new ExcelCellAddress(row, column), null));
                }

                Cells.Add(exported);
            }
        }
    }

    private ExportCell FormulaCell(int row, int column, int style, ExcelFormula formula)
    {
        var result = formula.Result;
        if (formula.IsArrayFormula || formula.IsTable)
        {
            var anchor = formula.SharedAnchor;
            if (!formula.IsSharedAnchor || formula.SharedRange is not { } range)
            {
                return new ExportCell
                {
                    Row = row, Column = column, Style = style, Value = result, Anchor = anchor,
                    Kind = formula.IsTable ? ExportCellKind.TableMember : ExportCellKind.ArrayMember,
                };
            }

            if (formula.IsTable)
            {
                var (rowInput, columnInput) = formula.TableInputs ?? default;
                return new ExportCell
                {
                    Row = row, Column = column, Style = style, Value = result, Kind = ExportCellKind.Formula,
                    Formula = new SharedNode(table: true), TableRange = range, RowInput = rowInput, ColumnInput = columnInput,
                    RowInputDeleted = formula.RowInputDeleted, ColumnInputDeleted = formula.ColumnInputDeleted,
                    Anchor = new ExcelCellAddress(row, column),
                };
            }

            var shared = FormulaTree.Read(formula.SharedExpression, formula.SharedFixups, out bool sharedVolatile);
            return new ExportCell
            {
                Row = row, Column = column, Style = style, Value = result, Kind = ExportCellKind.Formula, Formula = shared,
                Volatile = sharedVolatile, ArrayRange = range, Anchor = new ExcelCellAddress(row, column),
            };
        }

        var tree = FormulaTree.Read(formula.Expression, formula.Fixups, out bool isVolatile);
        return new ExportCell
        {
            Row = row, Column = column, Style = style, Value = result, Kind = ExportCellKind.Formula, Formula = tree, Volatile = isVolatile,
        };
    }

    public static string CleanSheetName(string? name)
    {
        if (string.IsNullOrEmpty(name))
        {
            return ExcelExportOptions.DefaultSheetName;
        }

        var chars = name.Length > MaxSheetName ? name.ToCharArray(0, MaxSheetName) : name.ToCharArray();
        for (int i = 0; i < chars.Length; i++)
        {
            if (SheetNameInvalid.Contains(chars[i]) || char.IsControl(chars[i]))
            {
                chars[i] = '_';
            }
        }

        // A sheet name cannot start or end with an apostrophe.
        if (chars[0] == '\'')
        {
            chars[0] = '_';
        }

        if (chars[^1] == '\'')
        {
            chars[^1] = '_';
        }

        return new string(chars);
    }

    // The document's own name from a Mac path: the part after the last colon.
    public static string LastPathPart(string path) => path[(path.LastIndexOf(':') + 1)..];
}
