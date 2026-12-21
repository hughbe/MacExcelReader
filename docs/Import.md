# How Excel 1.x opens other formats

Excel's Open reads not only its own documents ([the spec](Spec.md)) but SYLK, text, Lotus 1-2-3 worksheets and
Multiplan documents, turning each into a new worksheet or macro sheet. This describes what Excel 1.00 makes of each,
and what later releases change. It uses the spec's conventions and cites code as [SYLK](Sylk.md) does.
`ExcelDocument.ImportText`, `ExcelDocument.ImportSylk`, `ExcelDocument.ImportWks` and `ExcelDocument.ImportMultiplan`
follow the four readers.

## Contents

1. [Choosing a reader](#1-choosing-a-reader)
2. [Text](#2-text)
3. [SYLK](#3-sylk)
4. [WKS](#4-wks)
5. [Multiplan](#5-multiplan)
6. [Translated releases](#6-translated-releases)
7. [Open questions](#open-questions)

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
`=E31` makes a 31-row table. A formula referring to whole rows or columns (an area running to the last row or column,
`1:1`, `A:A`, `A1:A16384`) gives the table the last-index form instead, with its margin, at the same size: `=SUM(1:1)`
in B2 of a text file makes a 3 × 3 table where `=SUM(A1:B1)` makes 2 × 2 (`T To Last Row`, `T Whole Column`, `T Plain
Range`, `M Extent Row`). The table is grown in memory with no limit of its own (`03.15` frees what memory it can
and tries again, then gives "Out of memory" and abandons the import), so a formula referring to a far cell can stop
the import on a small Mac: in the harness, `$IV$1` (256 columns) and `$A$16384` (16,384 rows) open (`W Far IV1`, `W Far
A16384`), but `$IV$2000`, `$Z$16384` and `$IV$16384` do not, the last from WKS, text or SYLK alike. The importers grow
the table.

The calculation settings a file gives (reference style, calculation mode, precision, iteration) take effect, as for
Excel's own files, only when no other document is open (spec §6); otherwise Excel keeps its own. The importers give
the document the file's settings, as for a file opened first.

## 2. Text

The text reader is `6e.02`, with `6e.04` reading one field, `6e.05` one byte, and `6b.0a` turning a field into a
value through typed entry's parser (`21.05`, `11.13`). Excel 1.5's (`75.02`–`75.05`, `72.0a`) is the same code. The
rules below come from that code and were checked against Excel 1.00's import of its own text exports (`Excel
Exports`) and of 46 probe files (`tests/Data/Imports`, saved by Excel as the `Imports` samples).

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
  two characters of text (`Nul Byte`).
* An empty field leaves the cell empty.

A formula's names follow the compiler's rules (spec §11): a name must start with a letter, and one that reads as an
R1C1 reference (`r`, `RC`, `R1C24`) must already be defined; Excel 1.5 lets a name start with `_`, so its `=_x` is
`#NAME?`. So `=_x`, `=r` and `=R1C24` are kept as text, while
`=Q1x`, `=IW1`, `=AAA1` and `=A0` are names, `#NAME?` until defined (`Names`). `=TABLE(,X1)` compiles as a call to
TABLE in an ordinary cell, which typing could not enter.

**Rows and columns.** Fields fill a row from column A, a line end starting the next row. The table grows to each
position as the reader reaches it and to each cell given a value, so empty fields and blank lines in the middle
count, but an empty last field does not: `3⇥=A1*2⇥` makes two columns, and a final line end adds no row. An empty
file is an empty sheet. Nothing checks the sheet's edge: the 257th field of a line goes in column 257 and the
16,385th line in row 16,385, and Excel saves those cells past the last row and column (`Wide`, `Tall`;
[Excel bugs and quirks](ExcelBugs.md#text-import-puts-cells-past-the-sheets-edge-excel-100)).

**Document type.** The import starts as a macro sheet with formulas shown, and becomes a worksheet with values shown
unless a formula used something only a macro sheet takes: a macro-only function (`=HALT()`, `Halt`) or a reference to
the active document with a bare `!` (`=!A1`, `Bang Names`; spec §15.4). Fonts, column widths and every other setting
are a new sheet's.

**Calculation.** Every formula is worked out once the file is read, row by row, so `=A2` above a 5 is 5 (`Order`).
When any formula calls TABLE, none is: every formula keeps 0, those before it too (`Table Abort 1`–`3`, the `TT` and
`TV` probes, `Text Tables`). Nor is a macro sheet's: its formulas keep 0 (`Macro Calc`, `=1+1` beside `=HALT()`). A
reference into a document that is not open is #REF! (`Sheet Calc`, `=Other!A1`), as in SYLK.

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
(0–511, any font number in Excel 1.5, 4–127 points; `S Big Font`), `W<first> <last> <width>` gives columns a width in characters (the 0 of the standard font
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

Which names `NN` takes depends on the release and the workspace's reference style (`S NN 01`–`10` in the R1C1 style,
`S NN L01`–`L06` in A1, `S Names`). Excel 1.00 skips a name the compiler would not take, as an error (`1abc`, `a b`,
`R1C1`), except one that reads as an A1 reference and not an R1C1 one (`A1`): in the A1 style that is defined, and in
R1C1 it stops the import in the "Name-reference conflict" dialog asking for another name. Excel 1.01 and later check
nothing in the A1 style, defining `1abc`, `a b`, `R1C1` and `1bad` as they are; in the R1C1 style they stop at any name
the compiler would not take, so Excel 1.5 defines `_x` and stops at the rest. The importer takes the dialog as Cancel
and refuses the file.

**Links (`NE`).** Unless `ID` had `E`, as Excel's own files do, `F` names a document, `S` its cells or a name and `E`
the cells here that show them: one cell gets the formula `='doc'!source`, more an array formula.

**Other documents.** A document's name is stored as the release's compiler stores it (spec §8): Excel 1.5's resolves
a partial path against the folder the file was opened from, which the importer does not have, so it keeps `'::DATA'`
as written. A formula that refers to a document that is not open is worked out as Excel works it out on
opening: a formula that is only a link to another document's cell or area keeps 0, and any other reference into a
document that is not open, or call to a macro on one, gives #REF! (`=D17/CASHBUDGET!$B$11`, `=AUSTRALIA!E14`).

The library also refuses a name that is empty or over 255 characters, which a file's name record cannot hold.

**Formula text.** Formulas are R1C1 whatever the workspace shows, so A1 text such as `A2` reads as a name. On its own,
or after `:`, such a name cannot be defined: Excel stops the import in its "Name-reference conflict" dialog, asking for
a new name (`A1`, `Other!A1:B2`, `SUM(Other!A1:A3)`; [Excel bugs and
quirks](ExcelBugs.md#importing-text-in-r1c1-style-stops-at-an-a1-reference-excel-100)), and the importer refuses the
formula. After a document's name it is a name in that document, which Excel does not check: `Other!A1` and
`Other!IV16384` are the names `A1` and `IV16384` in Other, `Other!a1` keeps its case and `Other!A16385` compiles, while
`Other!$B$2` and `Other!B$2` are refused (`S Sheet Ref 01`–`20`). `Other!R1C1` is the reference `Other!$A$1`. A bare
`!` names the active document, which only a macro sheet may: on a worksheet `!A1` and `!R1C1` are refused, on a macro
sheet they are the name `!A1` and the reference `!$A$1` (`S Bang Macro`; spec §15.4). Whole rows or columns are one
area only when both ends are absolute: `R1:R16384` is `$1:$16384`, but `R[-1]:R[1]` in row 21 is the rows `20:20` and
`22:22` joined by the range operator, `R[-20]:R[+16363]` is `1:1:16384:16384` and `C[-1]:C[1]` in column B is
`A:A:C:C` (`S Row Ranges`, as typed R1C1 text compiles: [Excel bugs and
quirks](ExcelBugs.md#getformulas-whole-row-text-does-not-compile-back-the-same-excel-100-103)).

**Errors.** Each record error brings up "Can't read record" with the line number and the cell or name, with OK, Cancel
(which abandons the Open) and Show All or Show Total; `ImportSylk` returns them as `ExcelImportError`s with the line,
cell and name. A record keeps its other fields' effects when one fails.

## 4. WKS

The WKS reader is `6f.00`, with `6f.01` reading the records, `6f.02` translating formulas and `6f.05` the format
byte. Excel 1.5's is `76.00`, which reads WK1 files too. The rules below come from that code and were checked against
Excel 1.00's import of its 11 WKS exports and of 25 probe files (the `W` files in `tests/Data/Imports`). What Excel
writes is in [WKS](Wks.md).

**Records.** A record is a type word, a length word and the data, both words little-endian. The first must be a BOF
of 2 to 274 bytes, and a length of 32,768 or more anywhere is refused, both with " WKS: invalid file format". A record
over 274 bytes, or shorter than its type's least length, is skipped without a word; a record running past the end
of the file ends the reading, as does EOF. The BOF's version word decides only how relative rows wrap: at 2,048 for
`0404` (1-2-3 release 1A), at 8,192 for any other. The records read are:

| Type | Record | Least length | Effect |
|---|---|---|---|
| `00` | BOF | 2 | Above |
| `01` | EOF | 0 | Ends the file |
| `02` | CALCMODE | 1 | Calculation automatic unless 0 |
| `06` | RANGE | 8 | Grows the table by the range's size, last row and column less first, which its cells reach anyway |
| `07` | WINDOW1 | 8 | The sheet's format (byte 4) and every column's width (word 6), below |
| `08` | COLW1 | 3 | A column's width (column word, width byte) |
| `0B` | NAME | 24 | A range name, below |
| `0C` | BLANK | 5 | A cell with only its format |
| `0D` | INTEGER | 7 | 0 to 32,767 as an integer, a negative value as a number |
| `0E` | NUMBER | 13 | A number: +∞ (Lotus's ERR) and a negative NaN #VALUE!, −∞ (NA) #N/A, a positive NaN no cell |
| `0F` | LABEL | 6 | Text, aligned by its prefix: `'` left, `^` centre, `"` right, `\` fill; any other byte is dropped and leaves the alignment General |
| `10` | FORMULA | 17 | Below |
| `19` | QRANGE | 24 | The input range (offset 0) defines `Database`, the criteria (offset 16) `Criteria` |
| `24` | PROTEC | 1 | Protection on unless 0 |
| `2F` | CALCCOUNT | 1 | Maximum iterations |
| `32` | WINDOW (Symphony) | 24 | The first is read as WINDOW1, from offset 20; after a second, COLW1 records are ignored |
| `33` | STRING | 6 | Text, replacing what the cell holds (a WK1 string formula's result: the cell keeps the text) |
| `38` | LOCKED (Symphony) | 1 | As PROTEC |
| `3C` | QUERY (Symphony) | 40 | As QRANGE, 16 bytes in |
| `47` | NNAME (Symphony) | 24 | As NAME |

Every other record is ignored. A label's text runs to the byte before the record's last, taken as its NUL without
looking; its length is kept in a byte, so a LABEL of six bytes, with no prefix, is 255 bytes of memory
([Excel's quirks](ExcelBugs.md#wks-records-read-memory-past-their-end-excel-100)).

**Addresses.** A cell record, name or query range gives a column word and a row word, refused (a "Can't read record"
error with no cell) for a column of 256 or more or a row of 16,384 or more.

**Formats.** Every cell record starts with Lotus's format byte. Bit 7 locks the cell (unlocked when clear), bits 6–4
are the type and bits 3–0 the decimals or a special format:

| Type | Number format |
|---|---|
| 0 Fixed | `0`, `0.0`, `0.00` … with that many decimals |
| 1 Scientific | `0E+00`, `0.0E+00` … |
| 2 Currency | `$#,##0 ;($#,##0)`, `$#,##0.0 ;($#,##0.0)` … |
| 3 Percent | `0%`, `0.0%` … |
| 4 Comma | `#,##0 ;(#,##0)`, `#,##0.0 ;(#,##0.0)` … |
| 5, 6 | None |
| 7 Special | Below |

| Special | Lotus | Number format |
|---|---|---|
| 0 | +/- | None |
| 1 | General | General |
| 2 | DD-MMM-YY | `d-mmm-yy` |
| 3 | DD-MMM | `d-mmm` |
| 4 | MMM-YY | `mmm-yy` |
| 5 | Text | General |
| 6 | Hidden | None, and the cell hidden |
| 7 | HH:MM:SS AM/PM | `h:mm:ss AM/PM` |
| 8 | HH:MM AM/PM | `h:mm AM/PM` |
| 9, 10 | International date | `m/d/yy` |
| 11 | International time | `h:mm:ss` |
| 12 | International short time | `h:mm` |
| 13–15 | (15 is Lotus's default) | None |

"None" leaves the cell's number format as a new cell has it: the sheet's, as WINDOW1 sets it, or General. A format
the document has no room for falls back to a built-in: 2 decimals for any but 0, scientific with 2, and comma as
currency. Dates keep Lotus's serial numbers, which count from 1900 where Excel's count from 1904, so a date shows four
years and a day later (`W Date Shift`). WINDOW1 formats the whole sheet as a format command would, locked whatever its
bit 7 and hidden for special 6, and sets all 256 columns' widths; COLW1 then sets single columns.

**Names.** A NAME is a name of up to 15 characters, ending in NUL, and an area. A name Excel would not accept as a
name (`bad name`, `1st`) or an area outside the sheet is a "Can't read record" error naming it. Formulas then write
a reference to exactly that area, whatever its `$`s, as the name; the last name defined for an area wins (`W
Names`).

**Settings.** A WKS file is always opened in the A1 style, with gridlines off, and with CALCMODE, CALCCOUNT and
PROTEC applied as a file's settings are (§1). Every formula is then worked out, whatever the calculation mode.

### WKS formulas

A FORMULA record holds the format byte, the address, the value Lotus worked out (8 bytes), and the formula's length
and bytes, in Lotus's reverse Polish order. `6f.02` translates it token by token:

| Lotus | Excel |
|---|---|
| `00` number | A number constant, an integer constant when whole from 0 to 65,535; ERR, NA and NaN fail the formula (`W Constants`) |
| `01` cell, `02` range | A reference (below), or a name |
| `03` end | Must end the formula with one operand left |
| `04` parentheses | `15` |
| `05` integer | An integer constant, or a number constant when negative |
| `08` −, `17` + (unary) | `13`, `12` |
| `09`–`13` | `+ - * / ^ = <> <= >= < >` |
| `14` #AND#, `15` #OR#, `16` #NOT# | AND and OR with 2 arguments, NOT |
| `20` @ERR | `#VALUE!` |
| Functions | The Excel function of the same name: @NA, @ABS, @INT, @SQRT, @LOG (LOG10), @LN, @PI, @SIN, @COS, @TAN, @ATAN2, @ATAN, @ASIN, @ACOS, @EXP, @MOD, @CHOOSE, @ISNA, @ISERR (ISERROR), @FALSE, @TRUE, @RAND, @DATE, @NOW, @PMT, @PV, @FV, @IF, @DAY, @MONTH, @YEAR, @ROUND, @SUM, @AVG (AVERAGE), @COUNT, @MIN, @MAX, @VLOOKUP, @NPV, @VAR, @STD (STDEV), @IRR, @HLOOKUP and the database functions |

Every other token fails the formula: string constants (`06`), `07`, `18`–`1E`, and Lotus's other functions.

A reference's words are a column and a row. A word with bit 15 set is an offset from the formula's cell: the column
wraps at 256, the row at 2,048 or 8,192 (`W Wrap 1A`), and the reference is relative. Any other word is taken as it
is, a column above 255 by its low byte (`W Ref Column 256` is `$A$1`) and a row's bits 14 and 15 as Excel's relative
flags (`W Ref Row 16384` is `A$1`). A range's corners are put in order.

Where Lotus's arguments differ from Excel's, the reader rearranges them: @PMT, @PV and @FV move their first argument
to the end, negated, @IRR swaps its two, and @CHOOSE's index, @VLOOKUP's and @HLOOKUP's offset and the database
functions' field get 1 added. A constant is worked out, a trailing negation or `- 1` is taken off, and anything else
gets the operator, `CHOOSE(($A$1+1),10,20,30)`. @SUM of one argument becomes the SUM attribute (spec §15.2), a
volatile function the volatile attribute in front, whose data byte is the formula's own third byte. A single
reference or name in an argument that takes references is made reference-class; one Excel adds 1 to stays
value-class, so `HLOOKUP(A1,$A$1:$J$3,B1)` reads text in B1 as a value, #VALUE!, where a typed one gives #REF!
([Calculation](Calculation.md)).

Excel adds the parentheses Lotus leaves implicit as it goes, on a stack of operands that point into the tokens it is
writing: where each operand starts, and the byte that made it. An operator compares itself with the byte that made
each of its operands, from the last: an operand whose byte binds less tightly gets a `15` after it, and the operator
is then taken to stand one byte past that `15`, so the operands before it are compared with whatever byte is there.
The bytes bind as Excel's precedence has them (comparisons 1, `&` 2, `+ -` 3, `* /` 4, `^` 5, `%` 7, unary 9), and
any other byte binds loosest as an operator and tightest as an operand. Rearranging a function's arguments moves the
tokens without updating every pointer, and the function is compared as if written where the output ended before the
rearranging. The parentheses that follow are not always where Lotus's order needs them: `(PV(...))^2` has one too
many, and `((A1+B1)*(C1+D1))^2` loses one, though the tokens still calculate it right
([Excel's quirks](ExcelBugs.md#a-wks-formula-shows-without-a-parenthesis-it-still-calculates-with-excel-100)). The
buffer keeps its bytes from one formula to the next, so the SUM attribute's data byte is whatever the last formula
left there. The importer keeps the same buffer and pointers, and so writes the same tokens, except that it does not
leave a parenthesis out: once a formula is translated, any operand that binds less tightly than its operator, or as
tightly on a binary operator's right, gets the parenthesis that makes the text read as the tokens calculate. None of
the 175 formulas in Excel's imports of its own exports needs one; Lotus writes its own parentheses (token `04`), so
only a formula without them can lose one.

The bookkeeping can read a byte left over from memory: Excel 1.03 put a parenthesis round the index of
`CHOOSE(A1,1,…,13)` in `WKS Mapping 02`, which 1.00, 1.04 and 1.5 do not.

A formula fails past 255 bytes, 20 operands waiting or functions nested 8 deep. A formula that fails is a "Can't read
record" error naming its cell, which keeps the value Lotus saved, or, for a positive NaN, only its format, after
which every cell made takes that format
([Excel's quirks](ExcelBugs.md#a-wks-formula-with-a-nan-value-formats-every-cell-made-after-it-excel-100)). A formula
longer than its record is an error constant whose code is left over from memory.

**Errors.** As for SYLK, each error is a "Can't read record" alert; `ImportWks` returns them as `ExcelImportError`s
whose line is the record's number, from 1.

### Excel 1.5

Excel 1.5's reader (`76.00`–`76.0f`, the same procedures renumbered) reads WK1 files with WKS's rules, except where
this section says. Each rule was checked against Excel 1.5's import of 24 probe files (`tests/Data/Imports`, the 1.5
saves in `tests/Samples/Excel 1.5/Imports`) and of the 1.00 inputs. Excel 1.03 and 1.04 read WKS files as 1.00 does.

**Records.** The record buffer is 503 bytes where 1.00's is 274, so longer records are read (`W Long Label`). A
PASSWORD record (`4B`) refuses the file: "Can't open password protected sheet." (`W Password`). The range records
1.00 skips define names, each only when its area reads (Lotus's "no range" has column `FFFF`):

| Type | Record | Names |
|---|---|---|
| `18` | TABLE | Kind 1 or 2: `_Table1_Out`, `_Table1_In1`, `_Table1_In2` (or `_Table2_…`) |
| `19` | QRANGE | `Database`, `Criteria` as in 1.00, and the output area as `_Database_Out` |
| `1A` | PRANGE | `Print_Area` |
| `1B` | SRANGE | `_Sort` |
| `1C` | FRANGE | `_Fill` |
| `1D` | KRANGE | `_Key1`, and `_Order1`, the byte after the area, as a number |
| `20` | HRANGE | `_Dist_Values`, `_Dist_Bin` |
| `23` | KRANGE2 | `_Key2`, `_Order2` |
| `3C` | QUERY | As QRANGE |
| `66` | PARSERANGES | `_Parse_In`, `_Parse_Out` |
| `67` | RRANGES | `_Regression_X`, `_Regression_Y`, `_Regression_Out` |
| `69` | MATRIXRANGES | `_MatInverse_In`, `_MatInverse_Out`, `_MatMult_A`, `_MatMult_B`, `_MatMult_AxB` |

Formulas never use these names in place of a reference, as they do NAME's (`W Range Records`).

**Names.** A NAME Excel will not take is mended rather than refused: every character but a letter, digit, `.`, `_` or
`\` becomes `_`, and a name that still fails is tried as its first 14 characters and `_`, then `_` and its first 14,
so `bad name` is `bad_name`, `%x` `_x`, `1st` `_1st` and `A1` `A1_` (`W Name Fixup`).

**Addresses.** No address is refused but a column of `FFFF`, which drops the record. An absolute column is its low
byte and an absolute row is wrapped at Lotus's last row (2,048 or 8,192), so a cell at row 8,193 of a WK1 file is in
row 1 (`W Row Wrap WK1`, `W Row Wrap WKS`). In a formula an absolute row's bits 14 and 15 are dropped, so `W Ref Row
16384` is `$A$1`, and an area ending on Lotus's last row and starting above it runs to row 16,384:
`@SUM(A1..A8192)` is `=SUM($A$1:$A$16384)` (`W Whole Column`). A relative reference with column `FFFF` is `#VALUE!`.

**STRING** gives its text only to a cell that is still empty: after a formula Excel translated the cell keeps the
formula; after one it refused, the text (`W String After Formula`, `W String After Refused`). A refused formula whose
value is a positive NaN gives its format to its own cell only, which grows the table, and later cells are not
formatted (`W NaN Refused`).

**Formulas.** A string constant (`06`) is a text constant, `&` (`18`) is `&`, an ERR or NA number is `#VALUE!` or
`#N/A` (a positive NaN still fails the formula) (`W String Formula 1.5`, `W Err Constant`). The function map grows from
53 to 92 entries, and some keep their names with another function (`W Changed Functions`, `W New Functions`):

| Lotus | Excel 1.00 | Excel 1.5 |
|---|---|---|
| @INT | INT | TRUNC |
| @LOG | LOG10 | LOG, one argument |
| @ISERR | ISERROR | ISERR |
| @COUNT | COUNT | COUNTA |
| @VAR, @STD | VAR, STDEV | VARP, STDEVP |
| @DCOUNT, @DVAR, @DSTD | DCOUNT, DVAR, DSTDEV | DCOUNTA, DVARP, DSTDEVP |

The new functions are @TIME, @HOUR, @MINUTE, @SECOND, @ISNUMBER (ISNONTEXT), @ISSTRING (ISTEXT), @LENGTH (LEN),
@VALUE, @STRING (FIXED, 2 arguments), @MID, @CHAR, @CODE, @FIND, @DATEVALUE, @TIMEVALUE, @CELLPOINTER (CELL, 1),
@INDEX, @COLS (COLUMNS), @ROWS, @REPEAT (REPT), @UPPER, @LOWER, @LEFT, @RIGHT, @REPLACE, @PROPER, @CELL, @TRIM,
@CLEAN, @S (T), @N, @EXACT, @@ (INDIRECT), @RATE, @TERM and @CTERM (NPER), @SLN, @SYD and @DDB; @CALL and the add-in
functions still fail. Where Excel's function takes a varying count, 1.5 forces Lotus's. @SUM, @AVG, @COUNT, @MIN,
@MAX, @VAR and @STD take any count Lotus gives, so `@SUM` of 20 arguments is `SUM` of 20 (`W Sum 20`, `W Count Zero`).
Arguments are rearranged as for 1.00's functions, and:

| Lotus | Excel |
|---|---|
| `@MID(s,start,n)`, `@REPLACE(s,start,n,new)` | `start+1` |
| `@FIND(sub,s,start)` | `FIND(sub,s,start+1)-1`, or without the `-1` when Lotus adds 1 after it |
| `@YEAR(d)` | `YEAR(d)-1900`, or without it when Lotus adds 1900 after it |
| `@EXACT(a,b)` | `ABS(EXACT(a,b))`, a number as Lotus's |
| `@INDEX(r,column,row)` | `INDEX(r,row+1,column+1)` |
| `@RATE(fv,pv,term)` | `RATE(term,,-pv,fv)` |
| `@TERM(pmt,rate,fv)` | `NPER(rate,-pmt,,fv)` |
| `@CTERM(rate,fv,pv)` | `NPER(rate,,-pv,fv)` |
| `a #AND# b`, `a #OR# b` | A single reference in either wrapped in ABS: `AND(ABS($A$1),ABS($B$1))` (`W And Refs`) |

A formula calling a function that can return a reference (IF, CHOOSE, INDEX and the like) is then written out as text
and compiled as a typed formula is, as an array formula's tokens are (`79.20`), so IF and CHOOSE get the compiler's
jumps (`W If Jumps`).

## 5. Multiplan

The Multiplan reader is `67.00`, with `67.01` reading the settings and column widths, `67.02`–`67.04` the cells,
`67.06`–`67.08` translating formulas, `67.0b` the copies from other documents and `67.0c` the names. Excel 1.5's is
`6e.00`–`6e.0c`, the same code: its function numbers add 14 where 1.00's add 16, which gives the same functions (spec
§2.2). No Multiplan file was at hand, so the rules below come from the code alone, and were checked against Excel
1.00's import of 44 files built from them (the `M` files in `tests/Data/Imports`): 38 it saved, 5 with a name it asked
to rename and 1 it refused; Excel 1.5's import of 11 of them is the same. They say what Excel makes of each byte, not
what Multiplan meant by it.

**File.** Words are big-endian. The file starts with 7 header words: Excel takes it when word 0 is `11AB` or word 2
is `13E8`, and otherwise refuses it with "File is not a saved worksheet" (`M Bad Magic`, `M Alt Magic`). Word 6 counts
4-byte entries after the header, skipped (`M Skip Entries`); the word after them is the offset of a 1,000-byte main
block, followed by a data block whose length the main block gives. Every offset is 16 bits. A file that ends early is
a "File error". The main block's words read are:

| Offset | Meaning |
|---|---|
| `000` | Rows of the cell offset table |
| `002` | Columns of the cell offset table |
| `084` | 63 words: the right edge of columns A to BK in pixels, counted from the left; each column's width is its edge less the one before, unchecked, and columns BL on keep a new sheet's widths |
| `3C6` | Protected unless 0; a protected sheet also hides gridlines and headings |
| `3C8` | The protection password's hash (spec §6.2), taken as it is |
| `3CC` | Commas: thousands separators in the formats below unless 0 |
| `3CE` | Display formulas, taken as it is |
| `3D2` | Calculation mode, taken as it is (0 manual, 1 automatic, −1 automatic except tables) |
| `3D6`, `3D8` | Data offsets of the row and column formats and of their end, which is where the cell offset table starts |
| `3DA`, `3DC` | Data offsets of the copies from other documents and of their end, which the documents' names are counted from |
| `3DE` | Where the cells' offsets count from |
| `3E2` | Where the shared values and formulas' offsets count from |
| `3E4` | Where the names' offsets count from; the names start 2 bytes on and run to the end of the data |
| `3E6` | Length of the data block |

The sheet is always opened in the R1C1 style with full precision, and the calculation mode taken as a file's settings
are (§1); iteration keeps Excel's own (`M Settings`, `M Calc Tables`).

**Row and column formats.** From `3D6` to `3D8`, 4-byte entries: a word whose bits 15–13 are the format, 12–9 the
decimals, 8–6 the alignment and 5 set for a row, clear for a column, then the row's or column's number. Each formats
its whole row or column as the format commands do, before any cell is read, so it reaches the cells read after it
through the margin (spec §6.1): a cell's own format then overrides it (`M Row Col Formats`).

**Cells.** From `3D8`, a word for each cell of the offset table, row by row: 0 for no cell, or the cell record's offset
from `3DE`. A record is:

| Offset | Size | Meaning |
|---|---|---|
| 0 | 1 | Formula length *f* |
| 1 | 1 | Bit 7: locked (clear for an unlocked cell); bits 6–4: format; bits 3–0: decimals |
| 2 | 1 | Bit 6: shared; bits 4–2: alignment; bits 1–0: the value's type (below); bits 7 and 5 not used |
| 3 | 1 | Value length *v* |
| 4 | *v* | Value |
| 4 + *v* | *f* | Formula, when *f* is 2 or more |

| Type | Value |
|---|---|
| 0 | A number: 8 bytes, bit 7 of the first the sign and its other bits an exponent from 64, then 14 decimal digits, so that 1.23 is `41 12 30 00 00 00 00 00` |
| 1 | Text of *v* characters |
| 2 | An error, its byte taken as Excel's error code |
| 3 | A logical, 1 TRUE and 0 FALSE (any byte but 0 shows TRUE) |

With *f* 0 the value is the cell: a whole number from 0 to 65,535 an integer cell, any other number a number cell
(−5 is −5), and empty text no cell (`M Constants`). With *f* 1 the cell is a formula whose one token is the value,
`=5` or `="abc"` (`M Const Formula`). With *f* 2 or more the formula is translated (below) and the value ignored;
a formula whose first byte is 0 gives no cell. A shared record (bit 6) holds instead of its value, or after it on an
even offset instead of its formula, a word: the offset from `3E2` of 2 bytes not read, a length byte and the value or
formula (`M Shared`).

| Format | Number format, commas off / on |
|---|---|
| 0, 6 | As it is |
| 1, 5 | `$0 ;($0)` / `$#,##0 ;($#,##0)`, with the decimals |
| 2 | `0E+00`, with the decimals |
| 3 | `0` / `#,##0`, with the decimals |
| 4 | General |
| 7 | `0%` / `#,##0%`, with the decimals |

| Alignment | Excel |
|---|---|
| 0, 5, 7 | As it is |
| 1 | Centre |
| 2 | General |
| 3 | Left |
| 4 | Right |
| 6 | Fill |

These follow the SYLK reader's format letters (`D C E F G $ * %`) and alignment letters (`D C G L R - X`, §3). A
format the document has no room for is made again with 2 decimals (none staying none), commas for currency only. The
format and alignment are written into the cell's place before its value, so a cell whose formula cannot be translated
keeps them; one left as a new cell has it, General and locked, is no cell, and the table ends at the last cell filled
(`M Refused`, `M Formats`, `M Commas`).

**Names.** From `3E4` + 2, each on an even offset: a word whose bits 15–11 are the name's length and 10–6 its number
of areas, the areas (4 bytes each: first and last row, then a word whose bits 15–10 are the first column and 9–4 the
last), as many bytes again not read, and the name. A name with no areas is undefined, and dropped unless a formula
uses it (#NAME?); one area defines `=$A$1` or `=$A$1:$A$3`, several their union (`M Names`). Names are made before
the cells. A name Excel will not take (`A1`, `R1C1`, `1abc`, `a b`) stops the import in the "Name-reference conflict"
dialog, asking for another, and Cancel fails the Open; the importer refuses the file (`M Name` files).

**Copies from other documents.** From `3DA` to `3DC`, after all the cells, each entry on an even offset: the length
*t* of its source, a byte set when the source is an area, the offset of the document's name (a length byte and the
name, from `3DC` + 8), the destination's first and last row, a word whose bits 15–10 are its first column and 9–4 its
last, 4 bytes not read, and the source: *t* characters naming it in the other document, or the area's first and last
row and first and last column. Excel enters `'doc'!source` (the name quoted only when it must be) in the destination's
one cell, or as an array formula over a larger one: `=Other!Total`, `{='Budget 2'!$A$1:$B$2}` over B2:C3 and
`=Third!$C$5` (`M External`). A copy Excel cannot make is a "Can't read record" error naming no cell.

### Multiplan formulas

A formula is a run of bytes in reverse Polish order that `67.07` translates one at a time into Excel's tokens, within
256 bytes. An odd byte names its token by its low 5 bits and is reference class when its bits 6–5 are `01`, value
class otherwise; an even byte is taken whole.

| Byte | Operands | Excel |
|---|---|---|
| 1, 15 | Row, column | An absolute cell |
| 19, 23 | Row, column | A relative cell: the row and the column's low 6 bits are offsets from the formula's cell, made negative by the column byte's bits 7 and 6 |
| 3, 5, 7, 25, 27, 29 | 2 bytes, not read | `#REF!` |
| 9, 11, 13 | | Intersection, union, range |
| 18 | Function | Starts a call |
| 17 | | Ends it |
| 21 | Word | The name at that offset from `3E4` |
| 28, 30, 52 | | Nothing |
| 54, 56 | | Nothing, but a parenthesis waits for the next unary operator |
| 58 | | Nothing; ends a run of references (below) |
| 60, 62 | | Closing and opening parenthesis |
| 80 | | `&` |
| 86 | Length, characters | Text |
| 96, 98, 100, 102, 112, 114 | | `<`, `<=`, `=`, `>=`, `>`, `<>` |
| 130, 132, 134, 136, 138 | | `+`, `-`, `*`, `/`, `^` |
| 140, 142 | | Unary `+` and `-` |
| 148 | 8 bytes | A number, as a cell's; an integer constant when whole from 0 to 65,535 |
| 152 | | `%` |

Every other byte fails the formula (`M Refused`). A row of 255 is a whole column and a column of 63 a whole row, and
both together `#REF!`; a column past 63 is taken as it is, so 200 is GS (the `M Rel` files). Relative offsets are not
checked, and wrap round the sheet: from F6, a column 6 to the left is IV, and a row 6 up is row 16384, whose 6 columns
Excel 1.00 had no memory for (§1). A range of two cells becomes one area with its corners in order, as typing `A1:B2`
does (`M Memory`).

Functions 0 to 39 are Excel's, 42 to 48 its 58 to 64 (PV, FV, NPER, PMT, RATE, MIRR, IRR); any other fails the
formula. A call is fixed when the function takes one number of arguments and otherwise variable with the arguments
counted, neither checked, so `=1 ABS(2)` and `=ABS()` enter (`M Calls`). A formula left with more than one operand
calculates the last; an operand it lacks is read from below the calculation's stack, left over from memory (`=ABS()`
gave 1.39E−308 in Excel 1.00 and 2.12E−314 in 1.5, `=?+1` 1).

Excel counts each call's and parenthesis's operands as it goes, and closes a parenthesis that holds one with `15`. A
closing parenthesis with none open closes the formula's own level: 1, close, 2, + is `=(1)+2` (`M Parentheses`). A
formula fails with a call nested 9 deep, 20 parentheses open or more than 256 bytes once translated.

A run of reference-class tokens that holds a union, an intersection or a range not made an area gets the memory token
Excel's compiler puts in front of it (spec §15.2), `29` when the run holds a name; Excel then works the formula out
again, and saves `26` in its place (`M Memory`). A volatile function (INDEX, RAND) puts the volatile attribute in
front, whose data byte is the formula's own third byte, as WKS's does (§4).

**Errors.** As for SYLK, each error is a "Can't read record" alert, naming the cell (in the R1C1 style) or, for a copy,
no cell; `ImportMultiplan` returns them as `ExcelImportError`s whose line is 0.

## 6. Translated releases

The French 1.01 opens the same files the same way (its 260 imports in tests/Samples/Excel 1.01/Imports), but in its own
words where the file is text a user would have typed, and in English where the file's format fixes them:

* **Text files** are read as typed entry is, in French (calculation spec, "Translated releases"): `=SOMME(A1:B1)` is a
  sum and `=SUM(A1:B1)` a call to an undefined name `SUM`, #NOM?.
* **SYLK, WKS and Multiplan** formulas are English whatever the release: SYLK's text is English R1C1 (`R1C1`, `SUM`,
  `TRUE`), and the WKS and Multiplan readers build their formulas from codes. A format's text is read in English and
  matched against the release's own built-in formats, so a SYLK file's `$#,##0 ;($#,##0)`, which is not one of the
  French built-ins, is added as a format of the document's own.
* **Every imported sheet** gets the release's built-in names (`Base_de_données`, `Critères`, …), as a new sheet does.
* **Currency formats** the readers build (SYLK's `F$`, WKS's currency type, Multiplan's `$`) follow the System's
  settings from 1.01 (calculation spec, "The System's settings"; `Intl Currency`): the symbol before the number or
  after it with the space it is written with, a zero before the decimal point or none, and a negative amount in
  parentheses (`$#,##0.00 ;($#,##0.00)`) or after a minus sign, in one section (`0.00 F` shown `-1234,50 F`). Excel
  builds the text in the System's characters and compiles it, which goes wrong in 1.5 when a space comes before the
  symbol ([Excel bugs](ExcelBugs.md)); the library keeps 1.01's format.
* **Settings.** From 1.01 Open reads a SYLK file in English settings. Before reading, it loads Excel's own `INTL` 256
  (a point before decimals, a comma between thousands) and the format characters of `STR` 485 in place of the
  System's, keeping only the System's currency symbol and its layout (`72.13` in 1.01, `71.13` in 1.03; `72.12` in
  1.00 loads no settings), and puts the System's back when it has finished (`71.15` in 1.03). So a `K` number is read
  with a point on any System: `K1234.5` is 1234.5 on a System with a decimal comma in 1.01, 1.03 and 1.04
  (`Intl Currency`). The number reader (`11.0d` in 1.00, `0f.0e` in 1.03) takes the decimal point from the settings
  in force, so a copy of Excel 1.03 whose `INTL` 256 was changed to a decimal comma refuses every `K` holding a point
  with "Can't read record" and keeps only the cell's format (`Intl Currency Comma Settings`).

`ExcelImportOptions.Language` gives the language and its System (`ExcelLanguage.WithSystem`); by default the release's
own on an American System, `ExcelLanguage.For(Version)`. Typed text in a text file reads with the System's settings.

## Open questions

None.
