# How Excel 1.x opens other formats

Excel's Open reads not only its own documents ([the spec](Spec.md)) but SYLK, text, Lotus 1-2-3 worksheets and
Multiplan documents, turning each into a new worksheet or macro sheet. This describes what Excel 1.00 makes of each,
and what later releases change. It uses the spec's conventions and cites code as [SYLK](Sylk.md) does.
`ExcelDocument.ImportText` and `ExcelDocument.ImportSylk` follow the text and SYLK readers; the WKS and Multiplan
readers are not yet in the library.

## Contents

1. [Choosing a reader](#1-choosing-a-reader)
2. [Text](#2-text)
3. [SYLK](#3-sylk)
4. [Open questions](#open-questions)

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
row. The table stays in the count form (spec §6.1) unless a format command grows it: exactly the rows and columns the
file filled, with no blank margin, grown to every cell a worksheet's formulas refer to. Excel saves it that way, so
`=E31` makes a 31-row table.

The calculation settings a file gives (reference style, calculation mode, precision, iteration) take effect, as for
Excel's own files, only when no other document is open (spec §6); otherwise Excel keeps its own. The importers give
the document the file's settings, as for a file opened first.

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

## 3. SYLK

The SYLK reader is `6a.00`, with `6a.0b` splitting a record into fields and `6a.01`–`6a.0a` handling the records.
Excel 1.5's is `71.00`. The rules below come from the code and were checked against Excel 1.00's import of its 84 SYLK
exports and of 28 probe files (the `S` files in `tests/Data/Imports`). What Excel writes is in [SYLK](Sylk.md).

**Records.** A file must start with the bytes `ID`, or Open refuses it with " SYLK: invalid file format". A record
ends at a carriage return or a line feed (so CR LF leaves a blank line between, which is skipped), and its name, one
or two letters, must be followed by `;` or the line end: `ID`, `B`, `C`, `F`, `NN`, `NE`, `O`, `P` and `E` are read,
anything else (`D`, `W`, `NU`, lower case, `CX`) is skipped (`S Records`). Up to 1,125 characters after a record's
first are always read whole. `E` ends the file; a file without one is read to its end and that counts as an error.

**Fields.** After the name come fields, each a letter and a value up to the next `;`: `;;` is a `;`, trailing spaces
and tabs are dropped, and a `K` value starting with `"` is quoted text, its closing quote dropped. ESC starts an
escape: a byte 0x20–0x2F and one 0x30–0x3F give the byte of their low nibbles, and ESC `N` a letter or an accent and a
letter from Excel's tables ([SYLK](Sylk.md)); a bad escape is an error and drops only the ESC. A letter outside A–Y
starts a field that is ignored. A letter used twice drops the record after its `X` and `Y` are read
(`S Repeated Field`).

**Position.** `X` and `Y` (column and row, from 1) are read in every record and kept for the records after, and so
are `C` and `R` in `C` records. `B` gives the file's bounds, which Open does not use (`S Bounds`).

**Cells (`C`).** The cell at `Y`, `X` gets the first of these that is present and works:

| Field | Content |
|---|---|
| `S` | The cell at `R`, `C` copied here, as Paste copies it, a formula adjusted. Refused on a macro sheet. |
| `E` | A formula, its R1C1 text compiled as if typed into the cell. |
| `M` | An array formula over `Y`..`R` × `X`..`C`. |
| `T` | A table over the same range: `R<r>C<c>,R<r>C<c>`, either input may be left out. Refused on a macro sheet. |
| `I` | A cell inside an array or table: nothing. |
| `K` | A constant, when nothing above was given or worked. |

`K` holds quoted text (at most 255 characters), TRUE or FALSE in any case, an error value, or a number: an optional
minus, digits, a point and an exponent. Leading zeros do not count, and the decimal exponent of the first other digit
must lie within ±306, so `1E306` is refused and `1E-307` read; no digits at all is 0 (`K`, `K-` and `K.` are 0;
`S Constants`). Anything else is an error. A formula's `K` is never read: every formula, copies included, takes the
value worked out after reading (`S Copy`). `P` locks the cell and turns on document protection, `N` unlocks it and
`H` hides it; inside an array or table only `H` acts. A cell left with nothing does not grow the cells in use
(`S Text Long`).

**Formats (`F`).** `E` shows formulas, `G` hides gridlines and `H` headings. `N<font> <size>` sets the standard font
(0–511, 4–127 points), `W<first> <last> <width>` gives columns a width in characters (the 0 of the standard font
times the width, plus 5 pixels, at most 765), and `K` turns on thousands separators for every later format made from a
letter. `F` gives a format letter, its decimals and an alignment letter, `D` the same for the whole sheet followed by
the sheet's column width:

| Format letter | Format |
|---|---|
| `C`, `$` | `$0.00 ;($0.00)` with the decimals given |
| `E` | `0.00E+00` |
| `F`, `I` | `0.00` |
| `G` | General |
| `%` | `0.00%` |
| `D`, `*` | No change |

| Alignment letter | Alignment |
|---|---|
| `C` | Centre |
| `G` | General |
| `L` | Left |
| `R` | Right |
| `X` | Fill |
| `D`, `-` or none | No change |

After `K`, `C`, `F` and `%` formats take `#,##` (`$#,##0.00 ;($#,##0.00)`). `P<n>` picks the `n`th `P` record's format
instead. `S` gives the style: `D` bold, `I` italic, `L`, `R`, `T` and `B` borders. The format goes to row `R`, column
`C`, the whole sheet when `D` was given, or else the cell at `Y`, `X`.

**The table.** Cells grow the table in the count form, with no margin. Formatting a row, column or the sheet is a
format command (spec §6.1): it turns the table to the last-index form, with a blank margin after the cells in use,
and formats the margin's cells of those rows and columns too. From then on, every cell the table grows into takes the
formats of the margin row or column it extends, so a sheet, row or column format reaches cells added after it
(`S Sheet Format`, `S Row Col Format`). An `ID` without `N` unlocks the whole sheet with the cell-protection command,
so every cell starts unlocked and the table has a margin from the start (`S No N`). Excel's own exports format the
sheet with `F;…;D`, so their tables have the margin.

**Number formats (`P`).** Each `P` record's `P` field is compiled as a number format and numbered from 0; one that
does not compile is an error and leaves its number with no format.

**Settings (`O`).** `L` gives the A1 reference style, R1C1 otherwise; `M` manual calculation; `R` precision as
displayed; `A<count> <change>` iteration; `P` document protection; `E` makes the import a macro sheet, which is
refused once the sheet holds an array or table (Excel 1.00 crashes then: [Excel bugs and
quirks](ExcelBugs.md#oe-after-a-table-crashes-sylk-import-excel-100)). A macro sheet is not calculated: its
formulas keep 0.

**Names (`NN`).** `N` the name and `E` its R1C1 definition, relative references kept as offsets (spec §11). A
definition may use names not yet defined, which are added, and other documents. On a macro sheet `G` makes a command
macro, its first character the shortcut key, and `F` a function macro; on a worksheet both are ignored. A formula
that uses a name before its `NN` record loses it ([Excel bugs and
quirks](ExcelBugs.md#a-sylk-formula-naming-a-name-defined-later-points-at-another-name-excel-100)).

**Links (`NE`).** Unless `ID` had `E`, as Excel's own files do, `F` names a document, `S` its cells or a name and `E`
the cells here that show them: one cell gets the formula `='doc'!source`, more an array formula.

**Other documents.** A formula that refers to a document that is not open is worked out as Excel works it out on
opening: a formula that is only a link to another document's cell or area keeps 0, and any other reference into a
document that is not open, or call to a macro on one, gives #REF! (`=D17/CASHBUDGET!$B$11`, `=AUSTRALIA!E14`).

**Formula text.** Formulas are R1C1 whatever the workspace shows, so A1 text such as `A2` reads as a name, which
stops the import in Define Name ([Excel bugs and
quirks](ExcelBugs.md#importing-text-in-r1c1-style-stops-at-an-a1-reference-excel-100)).

**Errors.** Each record error brings up "Can't read record" with the line number and the cell or name, with OK, Cancel
(which abandons the Open) and Show All or Show Total; `ImportSylk` returns them as `ExcelImportError`s with the line,
cell and name. A record keeps its other fields' effects when one fails.

## Open questions

* **A relative row range to the last row.** Excel's SYLK import compiles `R[-20]:R[+16363]` in row 21 as two whole
  rows joined by the range operator, `=1:1:16384:16384`, where `R1:R16384` gives `=1:16384` (`Formulas 1.5 Sheet 1`,
  `Recompiled`, B21). The importer gives `=1:16384` for both.
* **A1 text after a sheet name.** Excel reads `Other!A1` and `!A1+1` in a SYLK formula as `=Other!A1` and `=!A1+1`,
  though `A1` is not an R1C1 reference (`Links`, D1 and D2). The importer cannot compile them and enters the cells'
  `K` values.

