namespace MacExcelReader;

/// <summary>
/// What the last undoable command changed (docs/Calculation.md, "Undo"): the document it acted on, the selection it
/// had, and what each part of the change replaced. Undoing swaps each part back, newest first, so the record then
/// holds what the undo replaced and a second undo redoes the command; the selection stays the one the command had.
/// </summary>
internal sealed class UndoRecord(ExcelDocument? document, ExcelRange[] selection, ExcelCellAddress activeCell)
{
    private readonly List<Part> _parts = [];

    /// <summary>Gets the document the command acted on, null for a chart's.</summary>
    public ExcelDocument? Document { get; } = document;

    /// <summary>Gets the selection the command had, which undoing and redoing select again.</summary>
    public ExcelRange[] Selection { get; } = selection;

    /// <summary>Gets the active cell the command had.</summary>
    public ExcelCellAddress ActiveCell { get; } = activeCell;

    /// <summary>Keeps the cells of an area as they are, to put back.</summary>
    public void KeepCells(ExcelDocument target, ExcelRange range) => _parts.Add(new CellsPart(target, range));

    /// <summary>Keeps everything a command can move in a document: its cells, names, column widths and page breaks.</summary>
    public void KeepDocument(ExcelDocument target) => _parts.Add(new DocumentPart(target));

    /// <summary>Keeps what the clipboard holds, to put back.</summary>
    public void KeepClipboard(ExcelMacroRunner runner) => _parts.Add(new ClipboardPart(runner));

    /// <summary>Swaps every part back, newest first, leaving the record holding what it replaced.</summary>
    public void Swap()
    {
        for (int i = _parts.Count - 1; i >= 0; i--)
        {
            _parts[i].Swap();
        }

        _parts.Reverse();
    }

    private abstract class Part
    {
        public abstract void Swap();
    }

    // Detached copies of an area's cells, null where there is none.
    private sealed class CellsPart : Part
    {
        private readonly ExcelDocument _document;
        private readonly ExcelRange _range;
        private ExcelCell?[] _cells;

        public CellsPart(ExcelDocument document, ExcelRange range)
        {
            _document = document;
            _range = range;
            _cells = Copy();
        }

        public override void Swap()
        {
            var current = Copy();
            int columns = _range.LastColumn - _range.FirstColumn + 1;
            for (int i = 0; i < _cells.Length; i++)
            {
                Put(_document, _range.FirstRow + i / columns, _range.FirstColumn + i % columns, _cells[i]);
            }

            _cells = current;
        }

        private ExcelCell?[] Copy()
        {
            int columns = _range.LastColumn - _range.FirstColumn + 1;
            var cells = new ExcelCell?[(_range.LastRow - _range.FirstRow + 1) * columns];
            for (int i = 0; i < cells.Length; i++)
            {
                cells[i] = Detach(_document, _range.FirstRow + i / columns, _range.FirstColumn + i % columns);
            }

            return cells;
        }
    }

    // Every cell of a document, its names' definitions, its column widths and page breaks, for the commands that move
    // cells and the references to them (INSERT, EDIT.DELETE, PASTE).
    private sealed class DocumentPart : Part
    {
        private readonly ExcelDocument _document;
        private Snapshot _saved;

        public DocumentPart(ExcelDocument document)
        {
            _document = document;
            _saved = Take(document);
        }

        public override void Swap()
        {
            var current = Take(_document);
            var grid = _document.Cells;
            for (int row = 0; row < grid.RowCount; row++)
            {
                for (int column = 0; column < grid.ColumnCount; column++)
                {
                    Put(_document, row, column, null);
                }
            }

            foreach (var (row, column, cell) in _saved.Cells)
            {
                Put(_document, row, column, cell);
            }

            _document.Names.Clear();
            foreach (var (name, definition, arrays) in _saved.Names)
            {
                name.RestoreDefinition(definition, arrays);
                _document.Names.Add(name);
            }

            for (int column = 0; column < _saved.Widths.Length; column++)
            {
                _document.State.SetColumnWidth(column, _saved.Widths[column]);
            }

            _document.ColumnPageBreaks.Clear();
            _document.ColumnPageBreaks.AddRange(_saved.ColumnBreaks);
            _document.RowPageBreaks.Clear();
            _document.RowPageBreaks.AddRange(_saved.RowBreaks);
            _saved = current;
        }

        private static Snapshot Take(ExcelDocument document)
        {
            var grid = document.Cells;
            var cells = new List<(int, int, ExcelCell)>();
            for (int row = 0; row < grid.RowCount; row++)
            {
                for (int column = 0; column < grid.ColumnCount; column++)
                {
                    if (Detach(document, row, column) is { } cell)
                    {
                        cells.Add((row, column, cell));
                    }
                }
            }

            var names = new (ExcelDefinedName, ReadOnlyMemory<byte>, List<byte[]>?)[document.Names.Count];
            for (int i = 0; i < names.Length; i++)
            {
                var name = document.Names[i];
                names[i] = (name, name.Definition.ToArray(), name.ArrayConstantBlocks);
            }

            var widths = new ushort[ExcelCellGrid.MaxColumns];
            for (int column = 0; column < widths.Length; column++)
            {
                widths[column] = document.State.GetColumnWidth(column);
            }

            return new Snapshot(cells, names, widths, [.. document.ColumnPageBreaks], [.. document.RowPageBreaks]);
        }

        private readonly record struct Snapshot(List<(int Row, int Column, ExcelCell Cell)> Cells,
            (ExcelDefinedName Name, ReadOnlyMemory<byte> Definition, List<byte[]>? ArrayConstants)[] Names, ushort[] Widths, byte[] ColumnBreaks, ushort[] RowBreaks);
    }

    // What the clipboard held: the old clipboard comes back when COPY, CUT or PASTE is undone.
    private sealed class ClipboardPart(ExcelMacroRunner runner) : Part
    {
        private (ExcelDocument Document, ExcelRange Range, bool Cut)? _clipboard = runner.Clipboard;

        public override void Swap() => (runner.Clipboard, _clipboard) = (_clipboard, runner.Clipboard);
    }

    // A detached copy of a cell, or null for none.
    private static ExcelCell? Detach(ExcelDocument document, int row, int column)
    {
        if (document.Cells.Find(row, column) is not { } cell)
        {
            return null;
        }

        var copy = new ExcelCell();
        copy.CopyFrom(cell);
        return copy;
    }

    // Puts a detached copy back where it was, or empties the cell for none.
    private static void Put(ExcelDocument document, int row, int column, ExcelCell? source)
    {
        if (source is null)
        {
            if (document.Cells.Find(row, column) is { } cell)
            {
                cell.Clear();
                cell.ClearFormats();
            }

            return;
        }

        document.Cells[row, column].CopyFrom(source);
    }
}
