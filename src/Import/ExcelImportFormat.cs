namespace MacExcelReader;

/// <summary>
/// The reader Excel's Open picks for a file that is not an Excel document (docs/Import.md).
/// </summary>
public enum ExcelImportFormat
{
    /// <summary>Tab-separated text, the reader for anything no other reader takes.</summary>
    Text,

    /// <summary>SYLK: the file starts with <c>ID</c>.</summary>
    Sylk,

    /// <summary>Lotus 1-2-3 (WKS or WK1) or Symphony: the file starts with a zero word, a BOF record's type.</summary>
    Wks,

    /// <summary>Multiplan: the file's Finder type is <c>MPBN</c>.</summary>
    Multiplan,

    /// <summary>An Excel 2.x file, which Excel 1.5 refuses ("Can't open normal PC Excel document - use SYLK format.").</summary>
    Excel2,
}
