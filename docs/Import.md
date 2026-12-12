# How Excel 1.x opens other formats

Excel's Open reads not only its own documents ([the spec](Spec.md)) but SYLK, text, Lotus 1-2-3 worksheets and
Multiplan documents, turning each into a new worksheet or macro sheet. This describes what Excel 1.00 makes of each,
and what later releases change. It uses the spec's conventions and cites code as [SYLK](Sylk.md) does.
`ExcelDocument.ImportText` follows the text reader; the other readers are not yet in the library.

## Contents

1. [Choosing a reader](#1-choosing-a-reader)
2. [Text](#2-text)

## 1. Choosing a reader

Open (`46.03` in 1.00) reads a file of Finder type `XLBN` or `XLPG` as a document (`46.06`), a chart as a chart
(`5e.00`), and hands anything else to the import entry `72.00`, which picks a reader from the Finder type and the
first two bytes:

| File | Reader |
|---|---|
| Finder type `MPBN` | Multiplan (`67.00`) |
| First word `4944` (`ID`) | SYLK (`6a.00`) |
| First word `0000` | WKS (`6f.00`) |
| Anything else, or a file shorter than 2 bytes | Text (`6e.02`) |

So a text file that starts with `ID` is read as SYLK, and Excel refuses it unless it is one (`ID Text`: `ID⇥x`). The
reader's number is kept in the document (offset 17 of its in-memory header).

Excel 1.5's import entry (`79.00`) adds two checks. A file whose first word is 0 is a WKS file when its next record
is a BOF of version `0404` and a WK1 file otherwise, read by the same reader (`76.00`). A file whose first word is
`0900`, the BOF of an Excel 2.x file, is refused with an alert (`0x24B`). Its readers are `71.00` for SYLK, `75.02` for
text and `6e.00` for Multiplan.

Every reader starts from a new sheet's settings and works out every formula once the file is read (`72.03`), row by
row. The table is left in the count form (spec §6.1): exactly the rows and columns the file filled, with no blank
margin, grown to every cell a worksheet's formulas refer to. Excel saves it that way, so `=E31` makes a 31-row table.

## 2. Text

The text reader is `6e.02`, with `6e.04` reading one field, `6e.05` one byte, and `6b.0a` turning a field into a
value through typed entry's parser (`21.05`, `11.13`). Excel 1.5's (`75.02`–`75.05`, `72.0a`) is the same code. The
rules below come from that code and were checked against Excel 1.00's import of its own text exports (`Excel
Exports`) and of 41 probe files (`tests/Data/Imports`, saved by Excel as the `Imports` samples).

**Fields.** A tab ends a field. A carriage return, a line feed or the two together end the field and the row, so
LF CR gives an empty row between and CR CR an empty row. Commas, semicolons and spaces are data, and leading and
trailing spaces stay in the field. The last line needs no line end. A field keeps its first 1,024 bytes; the rest are
read and dropped.

**Quotes.** A double quote is special only as a field's first byte. It is dropped and opens a quoted field, in which
a tab, CR or LF becomes a space (CR LF two) and `""` is one quote. Only a quote followed straight by a tab, CR or LF
closes it: in `"ab"cd⇥x↵y` the second quote is dropped and the field runs on, tabs and line ends as spaces, to the
next quote before a delimiter or the end of the file (`Quotes 1`, `Quotes 2`). A quote later in an unquoted field is
kept. Quotes never make a field text: `"123"` is the number 123 and `"=1+2"` a formula.

**Values.** Each field is read as typing it into the cell reads it (docs/Calculation.md, "Text and conversion"):

* A field that starts with `=` and is longer than that is a formula, compiled in the workspace's reference style
  from the cell it is in: A1 unless the workspace shows R1C1 (`ExcelImportOptions.R1C1References`).
  A field Excel cannot compile is kept as text, `=` and all, with no alert: `=1+`, `=$5`, and names Excel refuses
  (below).
* Anything else is TRUE or FALSE, an error value, a number, or a date or time if it reads as one, in the number
  format its form implies (`5%` is 0.05 in `0%`, `1/2/84` is 29221 in `m/d/yy`, `$5` is 5 in `$#,##0 ;($#,##0)`), and
  otherwise text. `-2` is a number, and `1` and `3.00` the integers 1 and 3 in General.
* A constant keeps its first 255 characters. A formula is compiled from all 1,024: a 600-character formula is entered
  whole (`Long Formula`).
* A NUL byte ends the field for reading a value, but text keeps it: `12`, NUL, `A` is the number 12, and `x`, NUL is
  two characters of text (`Nul`).
* An empty field leaves the cell empty.

A formula's names follow the compiler's rules (spec §11): a name must start with a letter, and one that reads as an
R1C1 reference (`r`, `RC`, `R1C24`) must already be defined. So `=_x`, `=r` and `=R1C24` are kept as text, while
`=Q1x`, `=IW1`, `=AAA1` and `=A0` are names, `#NAME?` until defined (`Names`). `=TABLE(,X1)` compiles as a call to
TABLE in an ordinary cell, which typing could not enter.

**Rows and columns.** Fields fill a row from column A, a line end starting the next row. The table grows to each
position as the reader reaches it and to each cell given a value, so empty fields and blank lines in the middle
count, but an empty last field does not: `3⇥=A1*2⇥` makes two columns, and a final line end adds no row. An empty
file is an empty sheet. Nothing checks the sheet's edge: the 257th field of a line goes in column 257 and the
16,385th line in row 16,385, and Excel saves those cells past the last row and column (`Wide`, `Tall`;
[Excel bugs and quirks](ExcelBugs.md#text-import-puts-cells-past-the-sheets-edge-excel-100)).

**Document type.** The import starts as a macro sheet with formulas shown, and becomes a worksheet with values shown
unless a formula used a macro-only function: a file with `=HALT()` opens as a macro sheet (`Halt`). Fonts, column
widths and every other setting are a new sheet's.

**Calculation.** Every formula is worked out once the file is read, row by row, so `=A2` above a 5 is 5 (`Order`).
When any formula calls TABLE, none is: every formula keeps 0, those before it too (`Table Abort 1`–`3`, the `TT` and
`TV` probes, `Text Tables`).

**Alerts.** Running out of memory while growing the table (`0x14D`) abandons the import. Otherwise the reader gives
none, but compiling can: in R1C1 style a field such as `=A1+1`, whose `A1` cannot be a name there, brings up the
Define Name dialog with "Illegal name" in the middle of the import ([Excel bugs and
quirks](ExcelBugs.md#importing-text-in-r1c1-style-stops-at-an-a1-reference-excel-100)).
