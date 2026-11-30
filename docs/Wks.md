# How Excel 1.x exports WKS

Excel's Save As with the WKS type, and `SAVE.AS(name, 4)`, writes a sheet in Lotus 1-2-3's worksheet format
(release 1A, `.WKS`). This describes what Excel 1.00 writes. It comes from the writer's code (segment `74` in
1.00, reached from Save As's dispatch `47.05` through `72.01`) and from Excel's exports of the `File Commands`
and `WKS Mapping` sheets: a sheet of values, formats and formulas (`tests/Data/Excel Exports/Save As WKS`), every
1.00 function and operator in the formula list `tests/Data/formulas-1.0.txt`, and a sheet of every built-in number
format, alignment, error, an unlocked cell and column widths. It uses the spec's conventions and cites code as
[SYLK](Sylk.md) does. The library does not write WKS yet; `ExcelMacroRunner` does not carry out `SAVE.AS(name, 4)`.

## Records

A WKS file is a sequence of records: a little-endian word type, a little-endian word length, then that many bytes.
Words inside records are little-endian too, the reverse of Excel's own files. Excel writes, in this order (`74.00`):

| Type | Record | Length | Written |
|-----:|--------|-------:|---------|
| `0x0000` | BOF | 2 | Always: `04 04`, release 1A |
| `0x0006` | RANGE | 8 | The active range: first column and row 0, 0; last column word `0x274` − 1 and row word `0x014` − 1 (the grid without its margin, spec §6.1); 0, 0, −1, −1 for an empty sheet |
| `0x0002` | CALCMODE | 1 | `FF` unless calculation is manual (state word `0x002` = 0), then `00` |
| `0x0019` | QRANGE | 25 | Only when the sheet defines `Database`: the query ranges, from `Database` and `Criteria` **(inferred** from the code; no sample has one) |
| `0x0024` | PROTEC | 1 | The document's protection flag (state word `0x01E`) |
| `0x0007` | WINDOW1 | 31 | Below (`74.01`) |
| `0x0008` | COLW1 | 3 | One for each column whose width in characters is not 10 (`74.01`) |
| `0x000B` | NAME | 24 | One for each defined name (`74.02`, below) |
| | cells | | Row by row, left to right (`74.03`), below |
| `0x0001` | EOF | 0 | Always |

**WINDOW1** is the same in every sample but for one byte: cursor column and row 0, 0 (words); the default cell
format, from the cell at the grid's margin corner as SYLK takes its defaults (General, `F1`, when the grid has no
margin), through the format byte below; `00`; the default column width 10; 7 columns and 20 rows shown; six zero
words; then `04 00 04 00 48 00 00`.

**COLW1** holds the column (word) and its width in characters (byte), the same width SYLK gives a column: 0 for a
hidden column, otherwise (pixels + half the width of `0` − 5) ÷ the width of `0`, rounded down (spec §6, `0x042`,
`0x254`): 120 pixels is 16, 200 is 28 and 40 is 5 in Geneva 10.

**NAME** holds the name in 16 bytes, padded with zeros, then its range as first column, first row, last column,
last row. A name longer than 15 characters, or one that is not a single absolute area (a constant, a formula, a
relative reference), stops the export: the writer reports it (`72.0d`) and `SAVE.AS` gives 0, writing nothing
(the formula list's first sheet, whose names include constants, `WKS Mapping`).

## Cells

Every cell record starts with a format byte, the column and the row (words), then its value:

| Type | Record | Value | Written for |
|-----:|--------|-------|-------------|
| `0x000D` | INTEGER | Signed word | An integer cell (spec §9, type 1), and a number that is a whole number from −32768 to 32767 **(inferred**: −2 is an INTEGER, 1.5 a NUMBER) |
| `0x000E` | NUMBER | Double, little-endian | Any other number; an error (below) |
| `0x000F` | LABEL | Prefix character, text, `00` | Text; at most 240 characters, the rest cut (a 250-character cell gave 240) |
| `0x0010` | FORMULA | Double, then a word length and the formula's bytes | A formula Lotus can express (below) |

A cell with nothing in it is not written, whatever its format.

**Format byte.** Bit 7 is set when the cell is locked (spec §9): an unlocked cell's General is `71`, a locked one's
`F1`. Bits 6–4 are the format type and bits 3–0 the decimals or the special format:

| Excel format | Byte | Lotus |
|--------------|-----:|-------|
| `General` | `F1` | Special 1, general |
| `0`, `#,##0` | `80` | Fixed, 0 decimals |
| `0.00`, `#,##0.00` | `82` | Fixed, 2 decimals |
| `$#,##0 ;($#,##0)` | `A0` | Currency, 0 decimals |
| `$#,##0.00 ;($#,##0.00)` | `A2` | Currency, 2 decimals |
| `0%` | `B0` | Percent, 0 decimals |
| `0.00%` | `B2` | Percent, 2 decimals |
| `0.00E+00` | `92` | Scientific, 2 decimals |
| `m/d/yy`, `m/d/yy h:mm` | `F9` | Special 9, MM/DD/YY |
| `d-mmm-yy` | `F2` | Special 2, DD-MMM-YY |
| `d-mmm` | `F3` | Special 3, DD-MMM |
| `mmm-yy` | `F4` | Special 4, MMM-YY |
| `h:mm AM/PM` | `F8` | Special 8, HH:MM AM/PM |
| `h:mm:ss AM/PM` | `F7` | Special 7, HH:MM:SS AM/PM |
| `h:mm` | `FC` | Special 12, HH:MM |
| `h:mm:ss` | `FB` | Special 11, HH:MM:SS |
| A document's own format | | By what it holds: `0.000` is `83` and `#,##0.0` `81` (fixed, its decimals), `0.0%` `B1` (percent) **(inferred** from three) |

The thousands separator is dropped: Excel never writes Lotus's comma type. A date or time keeps Excel's serial
number, counted from 1904 (`1/2/84` is 29221), which Lotus, counting from 1900, reads as another date.

**Label prefix.** A label starts with its alignment (spec §9): `'` for General and left, `^` centre, `"` right,
`\` fill. A number's alignment is not written.

**Logical values and errors.** TRUE and FALSE are written as the formulas `@TRUE` and `@FALSE` (value 1 or 0).
`#N/A` is a NUMBER of −∞ (`FFF0000000000000`), Lotus's NA; every other error a NUMBER of +∞ (`7FF0000000000000`),
its ERR. A formula whose value is an error keeps the formula and the same value.

## Formulas

A formula Lotus can express is translated (`74.04`, `74.07`) into Lotus's reverse-Polish bytes, ending with
`03`. Any other is written as its value, a NUMBER or LABEL as for a constant: text operations (`&`, LEN, MID,
TEXT), INDEX, ROWS, COLUMNS, AREAS, TRANSPOSE and the other array functions, array constants and array formulas,
names that are not references, external references, an empty argument (`IF(A1,,2)`), a formula whose value is text
(`="a"&"b"` is the label `'ab`), and every macro function and command. Of the formula list's 482 formulas, 94 were
translated.

**Operands.**

| Bytes | Operand |
|-------|---------|
| `00` + 8 bytes | A number constant, as a double |
| `05` + word | A whole number constant from −32768 to 32767: `-1` is `05 FFFF`, a leading minus folded in |
| `01` + column word + row word | A cell reference |
| `02` + four words | A range: first column, first row, last column, last row |
| `04` | Parentheses around the operand before it, as Excel kept them (spec §15) |

A reference word holds the column or row itself when absolute, or with bit 15 set the offset from the formula's
cell in bits 13–0 (14-bit two's complement) when relative: `A1` seen from `E1` is column `BFFF` (−1), row `8000`
(0); `$D$1` is column `0003`, row `0000`. A name that is a reference becomes that reference.

**Operators.** `08` negation, `09` +, `0A` −, `0B` ×, `0C` ÷, `0D` ^, `0E` =, `12` <, `13` >, `16` @NOT. `x%` is
`x / 100` (`05 6400 0C`). `<>`, `<=` and `>=` are presumably `0F`, `10` and `11` as in Lotus **(unknown**: none in
the list).

**Functions.** Lotus gives each function one byte; one with a variable number of arguments is followed by the
count. Translated, in the formula list:

| Excel | Lotus | Bytes | Notes |
|-------|-------|------:|-------|
| `ABS`, `INT`, `SQRT` | @ABS, @INT, @SQRT | `21`, `22`, `23` | |
| `LOG10`, `LN`, `EXP` | @LOG, @LN, @EXP | `24`, `25`, `2E` | |
| `PI` | @PI | `26` | |
| `SIN`, `COS`, `TAN`, `ATAN`, `ATAN2`, `ASIN`, `ACOS` | @SIN … @ACOS | `27`–`2D` | `ATAN2`'s arguments in the same order |
| `MOD` | @MOD | `2F` | |
| `CHOOSE(i, …)` | @CHOOSE | `30` + count | The index less 1 (`i 1 −`), as Lotus counts from 0 |
| `ISERROR` | @ISERR | `32` | |
| `FALSE`, `TRUE` | @FALSE, @TRUE | `33`, `34` | |
| `RAND` | @RAND | `35` | |
| `DATE` | @DATE | `36` | |
| `NOW` | @TODAY | `37` | |
| `PMT(rate, nper, pv)` | @PMT | `38` | Reordered and negated: `PMT(2,Total,0.5)` is `0.5 − 2 Total @PMT` **(inferred** order) |
| `PV(rate, nper, pmt)` | @PV(pmt, int, term) | `39` | `−pmt, rate, nper`: `PV(B$3,$C4,A1)` is `A1 − B$3 $C4 @PV` |
| `FV` | @FV | `3A` | Reordered **(unknown** exactly: `FV($C4,A1,2)` gave `-1 $C4 A1 @FV`) |
| `IF(c, a, b)` | @IF | `3B` | With no `b`, `@FALSE` |
| `DAY`, `MONTH`, `YEAR` | @DAY, @MONTH, @YEAR | `3C`–`3E` | |
| `ROUND` | @ROUND | `3F` | |
| `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX` | @SUM, @AVG, @COUNT, @MIN, @MAX | `50`–`54` + count | |
| `NPV(rate, values)` | @NPV | `56` | |
| `VAR`, `STDEV` | @VAR, @STD | `57`, `58` + count | |
| `IRR(values, guess)` | @IRR(guess, range) | `59` | The guess first, +∞ when left out |
| `HLOOKUP` | @HLOOKUP | `5A` | |
| `DCOUNT`, `DMIN`, `DMAX`, `DVAR` | @DCOUNT, @DMIN, @DMAX, @DVAR | `5D`–`60` | The database, the field less 1, the criteria **(inferred** order from four) |
| `ROW()`, `COLUMN()` | — | `05` + word | The formula's own row or column number, as a constant |
| `NA()` | @NA | `1F` | |

Not translated, so written as values: `AND`, `OR`, `VLOOKUP` with text, `DSUM`, `DAVERAGE`, `DSTDEV`, `NPER`,
`RATE`, `MIRR`, `MATCH`, `TIME`, `WEEKDAY`, `HOUR`, `MINUTE`, `SECOND`, `LEN`, `VALUE`, `TEXT`, `SEARCH`, `MID`,
`TYPE`, `ISREF`, and the others named above. A function translated in one formula may not be in another: an
argument Lotus cannot take (text, an array) makes the whole formula a value.

## Open questions

* The full token and function tables of `74.04` and `74.07`, which would settle FV's, PMT's and the database
  functions' argument orders, the comparisons `<>`, `<=` and `>=`, and the functions the list did not reach in a
  translatable form (`ISNA`, `LOOKUP`, `VLOOKUP` with numbers, `SIGN`, `DSUM` with a number field).
* How a document's own number format maps when it is not fixed, percent or currency (a date, text, several
  sections).
* QRANGE's layout, which no sample shows.
* Whether the window's cursor and size are ever anything but the constants above.
