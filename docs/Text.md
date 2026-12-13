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
(`#N/A`), and a formula its value the same way. A number, logical value or error is fitted to its column as the
screen shows it: General cut to the digits that fit, and a row of `#` for what does not fit; text is whole. So 1/3 is
`0.3` in a column 3 characters wide, `0.33333333` in one of the standard width and `0.33333333333333` in one 30 wide,
and 12345 and TRUE are `##` in the narrow one (`Text Width` and `Text Width 1.5` in `tests/Data/Excel Exports`, the
sheet `tests/Data/Text Width Input` saved by Excel 1.00 and 1.5, which write the same). An empty cell is nothing.

**Formulas shown.** The writer passes the cell routine the front window's formula display (offset 209 of its
record, the window's offset 26 in the file; docs/Display.md, "Formulas shown"), so with formulas shown each cell is
what it shows there: a formula's text in the document's reference style (`=D1+1`, or `=RC[-1]+1`, relative
references counted from the cell), a number in General (`29221` for `1/2/84`, `0.125` for `13%`), text, TRUE, FALSE
and errors as they are. Every cell of an array formula shows the array's formula without braces, its R1C1 references
counted from the array's first cell; every cell of a table shows `=TABLE(,X1)`, its inputs as `X1` without dollar
signs, or `R1C24` in R1C1 style (`Text Formulas`, `Text Arrays`, `Text Tables` and their `R1C1` versions in
`tests/Data/Excel Exports`, saved after `DISPLAY(TRUE)` and `A1.R1C1(FALSE)`).

Excel 1.5 writes the same, but with formulas shown a number in a date or time format is its date and time, as 1.5
shows it there (docs/Display.md, "Formulas shown"): `1/2/1984` for `1/2/84`, `1/2/1984  1:30:00 PM`, `12:00:30 PM`,
`-1/6/1904` for −5, and a number past the dates it shows in General (`Text Formulas 1.5` and its `R1C1` version;
`Text Constants` and `Text Constants 1.5`, the constants entered by `tests/Data/text-constants.txt`). Its exports of
`Array Formulas` and `Tables` are 1.00's byte for byte. `ExportText(output, ExcelVersion.Excel150)` follows it.

**Quotes.** A cell whose text holds a double quote or the list separator (a comma; from 1.01 the System's, so a
semicolon on a French System, which leaves `1,5` unquoted: `Intl Probe`) is written between double quotes, each quote inside
doubled: `a,b` is `"a,b"`, `say "hi"` is `"say ""hi"""`, `=TABLE(,X1)` is `"=TABLE(,X1)"`. No cell's text is
longer than 255 characters, so neither is any part of a line.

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
