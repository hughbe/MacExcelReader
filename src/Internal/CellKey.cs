namespace MacExcelReader.Internal;

/// <summary>
/// A cell's row and column packed in one int, the column in the low eight bits since a sheet has
/// <see cref="ExcelCellGrid.MaxColumns"/> columns: the key the grid, the calculator and the runner keep sets and maps of
/// cells by, which sorts row by row.
/// </summary>
internal static class CellKey
{
    private const int ColumnBits = 8, ColumnMask = ExcelCellGrid.MaxColumns - 1;

    public static int Of(int row, int column) => (row << ColumnBits) | column;

    public static int Of(ExcelCellAddress cell) => Of(cell.Row, cell.Column);

    public static int Row(int key) => key >> ColumnBits;

    public static int Column(int key) => key & ColumnMask;

    public static ExcelCellAddress Address(int key) => new(Row(key), Column(key));
}
