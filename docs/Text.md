# How Excel 1.x exports text

Excel's Save As with the Text type, and `SAVE.AS(name, 3)`, writes a sheet as tab-delimited text instead of the
document format the [format specification](Spec.md) describes. This describes what Excel 1.00 writes, byte for
byte; `ExcelDocument.ExportText` follows it. It uses the spec's conventions and cites code as [SYLK](Sylk.md) does.

The text writer is `6e.00` in 1.00, reached from Save As's dispatch (`47.05`) through `72.01` like the SYLK and
WKS writers. It is described here from its code and checked against Excel's export of `Save As Source` (`File
Commands`; the file is `tests/Data/Excel Exports/Save As Text`), which `ExcelDocument.ExportText` reproduces byte
for byte.

**Extent.** Every row from 0 to word `0x014` − 1 and every column from 0 to word `0x274` − 1 (spec §6.1): the grid
Excel uses, its blank margin left out. So an empty trailing row or column the grid covers, which formats or a
formula's reference can give it, is written as empty cells; nothing past the grid is.

**Cells.** Each cell is the text Excel displays for it (`6b.03`, the routine that draws cells; docs/Display.md):
a number in its number format (`3.00`, `13%`, `1E+20`, `1/2/84`), text as it is, TRUE, FALSE and errors by name
(`#N/A`), and a formula its value the same way. The text is not cut to the column's width. An empty cell is
nothing. The writer passes the cell routine a byte of the front window's record (offset 209), which looks like its
"show formulas" flag, so a sheet shown with formulas may export formulas instead **(inferred)**.

**Quotes.** A cell whose text holds a double quote or a comma is written between double quotes, each quote inside
doubled: `a,b` is `"a,b"`, `say "hi"` is `"say ""hi"""`.

**Separators.** A tab (`09`) before every cell of a row but the first, a carriage return (`0D`) before every row
but the first, so nothing ends the last row. Characters are Mac OS Roman bytes, as stored.

```
Intended formula (text)⇥Formula⇥⇥1⇥2⇥1/2/84⇥↵
⇥⇥⇥1.5⇥0.5⇥⇥↵
W⇥⇥⇥-2⇥ab⇥⇥↵
…
⇥⇥⇥⇥⇥⇥far
```

**What Excel does with the window.** Save As with Text, like any Save As, gives the window the file's name
(`Test:ST`) and leaves the document as it was, still a worksheet.

## Open questions

* Whether the front window's formula display makes the text hold formulas (offset 209 above), and as A1 or R1C1.
* Text longer than 255 characters cannot be in a cell, so the line has no length limit to test.
