namespace MacExcelReader.Import;

// The cell table of a document an importer is building, sized as Excel's Open sizes it (docs/Import.md, "Choosing a
// reader"): in the count form, exactly the rows and columns in use, until a format command on a row, column or the
// sheet turns it to the last-index form, with a blank margin after them (spec §6.1). From then on, the cells it grows
// into take the formats of the margin row and column they extend, so a format given to whole rows, columns or the
// sheet reaches the cells added after it (`S Row Col Format`, `S Sheet Format`).
internal sealed class ImportTable(ExcelDocument document)
{
    private const int MaxRow = ExcelCellGrid.MaxRows, MaxColumn = ExcelCellGrid.MaxColumns;

    // The rows and columns in use, and the table's size as grown here: a cell entered before its row or column is
    // taken in may have grown the grid already.
    private int _rows, _columns, _tableRows, _tableColumns;

    public bool HasMargin { get; private set; }

    // The number format the cells the table grows into are created with, unlocked, when it has no margin: General, until
    // a WKS formula Excel cannot translate, whose value is a positive NaN, sets its own (docs/ExcelBugs.md).
    public int NewCellFormat { get; set; }

    // Grows the cells in use to take a cell in.
    public void Use(int row, int column)
    {
        if (row >= _rows || column >= _columns)
        {
            _rows = Math.Max(_rows, row + 1);
            _columns = Math.Max(_columns, column + 1);
            Grow(HasMargin ? _rows + 1 : _rows, HasMargin ? _columns + 1 : _columns);
        }
    }

    // The format commands' grid sizing (03.15): the table takes a margin from here on.
    public void StartMargin()
    {
        if (!HasMargin)
        {
            HasMargin = true;
            Grow(_rows + 1, _columns + 1);
        }
    }

    // The cells a format reaches: a cell itself, or a row, column or the sheet as the format commands reach them: the
    // range is taken into the cells in use (a range of whole columns adds no rows, one of whole rows no columns), and
    // its cells within them and the margin after them are formatted.
    public IEnumerable<ExcelCell> FormatCells(ExcelRange target)
    {
        if (target.FirstRow == target.LastRow && target.FirstColumn == target.LastColumn)
        {
            Use(target.LastRow, target.LastColumn);
            yield return document.Cells[target.FirstRow, target.FirstColumn];
            yield break;
        }

        int rows = Math.Max(_rows, target.LastRow == MaxRow - 1 ? target.FirstRow : target.LastRow + 1);
        int columns = Math.Max(_columns, target.LastColumn == MaxColumn - 1 ? target.FirstColumn : target.LastColumn + 1);
        StartMargin();
        (_rows, _columns) = (rows, columns);
        Grow(rows + 1, columns + 1);
        for (int row = target.FirstRow; row <= Math.Min(target.LastRow, rows); row++)
        {
            for (int column = target.FirstColumn; column <= Math.Min(target.LastColumn, columns); column++)
            {
                yield return document.Cells[row, column];
            }
        }
    }

    // Leaves a table with no margin in the count form, grown to every cell a worksheet's formulas refer to (`=E31`
    // makes 31 rows). A formula referring to whole rows or columns gives the table its margin instead, at that size
    // (`T To Last Row`, `M Extent Row`).
    public void Finish()
    {
        if (HasMargin)
        {
            return;
        }

        if (document.Kind == ExcelDocumentKind.Worksheet && _rows > 0)
        {
            var (referencedRows, referencedColumns) = document.GetReferencedExtent(out bool wholeRowsOrColumns);
            _rows = Math.Max(_rows, referencedRows);
            _columns = Math.Max(_columns, referencedColumns);
            if (wholeRowsOrColumns)
            {
                StartMargin();
                return;
            }

            document.Cells.Grow(_rows, _columns);
        }

        document.State.SetCountForm(_rows, _columns);
    }

    private void Grow(int rows, int columns)
    {
        int oldRows = _tableRows, oldColumns = _tableColumns;
        rows = Math.Max(rows, oldRows);
        columns = Math.Max(columns, oldColumns);
        if (rows == oldRows && columns == oldColumns)
        {
            return;
        }

        document.Cells.Grow(rows, columns);
        (_tableRows, _tableColumns) = (rows, columns);
        if (!HasMargin && NewCellFormat != 0)
        {
            for (int row = 0; row < rows; row++)
            {
                for (int column = row < oldRows ? oldColumns : 0; column < columns; column++)
                {
                    if (document.Cells.Find(row, column) is not { HasFormats: true })
                    {
                        var cell = document.Cells[row, column];
                        cell.NumberFormat = NewCellFormat;
                        cell.IsLocked = false;
                    }
                }
            }
        }

        if (!HasMargin || oldRows == 0 || oldColumns == 0)
        {
            return;
        }

        for (int column = oldColumns; column < columns; column++)
        {
            for (int row = 0; row < oldRows; row++)
            {
                CopyFormats(row, oldColumns - 1, row, column);
            }
        }

        for (int row = oldRows; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                CopyFormats(oldRows - 1, column, row, column);
            }
        }
    }

    private void CopyFormats(int fromRow, int fromColumn, int row, int column)
    {
        if (document.Cells.Find(fromRow, fromColumn) is { } source && source.HasFormats)
        {
            document.Cells[row, column].CopyFormatsFrom(source);
        }
    }

    // Columns so many characters wide: the width of 0 that many times and the padding, at most 765 pixels (6a.04, 6f.01).
    public void SetWidth(int first, int last, int characters)
    {
        var state = document.State;
        int pixels = characters == 0 ? 0 : (int)Math.Min((long)characters * state.DigitWidth + ExcelSheetState.ColumnPadding, ExcelSheetState.MaxColumnWidth);
        state.SetColumnWidthInPixels(first, last, pixels);
    }
}
