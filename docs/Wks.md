# How Excel 1.x exports WKS

Excel's Save As with the WKS type, and `SAVE.AS(name, 4)`, writes a sheet in Lotus 1-2-3's worksheet format
(release 1A, `.WKS`). This describes what Excel 1.00 writes, byte for byte; `ExcelDocument.ExportWks` follows it, and
`ExcelMacroRunner` carries out `SAVE.AS(name, 4)` with it. It comes from the writer's code (segment `74` in 1.00,
reached from Save As's dispatch `47.05` through `72.01`, with the formula helpers `72.08`–`72.1f`) and from Excel's
exports in `tests/Data/Excel Exports`: `Save As WKS` (the `File Commands` sheet `Save As Source`), `WKS Mapping 02`–`06`
(every 1.00 function and operator in the formula list `tests/Data/formulas-1.0.txt`; Excel 1.00 cannot open its first part, whose `=IV16384` needs a 25 MB cell table, spec §6.1) and `WKS Formats` (every
built-in number format, alignment and error, unlocked cells and column widths). The library writes the same bytes as
all seven, but for the one Excel bug below. It uses the spec's conventions and cites code as [SYLK](Sylk.md) does.
Excel 1.01, 1.03 and 1.04 write the same; what Excel 1.5 changes is in [Excel 1.5](#excel-15), and
`ExportWks(output, ExcelVersion.Excel150)` follows it.

## Records

A WKS file is a sequence of records: a little-endian word type, a little-endian word length, then that many bytes.
Words inside records are little-endian too, the reverse of Excel's own files. Excel writes, in this order (`74.00`):

| Type | Record | Length | Written |
|-----:|--------|-------:|---------|
| `0x0000` | BOF | 2 | Always: `04 04`, release 1A |
| `0x0006` | RANGE | 8 | The active range: first column and row 0, 0; last column word `0x274` − 1 and row word `0x014` − 1 (the grid without its margin, spec §6.1); 0, 0, −1, −1 for an empty sheet |
| `0x0002` | CALCMODE | 1 | `FF` unless calculation is manual (state word `0x002` = 0), then `00` |
| `0x0019` | QRANGE | 25 | Only when `Database` is a single absolute area (below): the database, four −1 words for the output range, `Criteria` (or four −1 words when it is not a single absolute area), then `00` (`74.0f`, `74.10`; no sample has one) |
| `0x0024` | PROTEC | 1 | The low byte of the document's protection word (state word `0x01E`): 1 when protected |
| `0x0007` | WINDOW1 | 31 | Below (`74.01`) |
| `0x0008` | COLW1 | 3 | One for each of the 256 columns whose width in characters is not 10 (`74.01`) |
| `0x000B` | NAME | 24 | One for each name Lotus can hold (`74.02`, below) |
| | cells | | Row by row, left to right, over the grid without its margin (`74.03`), below |
| `0x0001` | EOF | 0 | Always |

**WINDOW1**: cursor column and row 0, 0 (words); the default cell format, through the format byte below, from the
cell at the grid's margin corner, which holds the sheet's format (spec §6.1), or General and locked (`F1`) when the
grid has no margin; `00`; the default column width 10; 7 columns and 20 rows shown; six zero words; then
`04 00 04 00 48 00 00`.

**COLW1** holds the column (word) and its width in characters (byte), the same width SYLK gives a column: 0 for a
hidden column, otherwise (pixels + half the width of `0` − 5) ÷ the width of `0`, rounded down (spec §6, `0x042`,
`0x254`): 120 pixels is 16, 200 is 28 and 40 is 5 in Geneva 10.

**NAME** holds the name in 16 bytes, padded with zeros, then its area as first column, first row, last column, last
row. Lotus's names are areas, so a name is written only when its definition is one cell or area token (`2C` or `2D`,
spec §11) with no relative part, and its name is at most 15 characters. A name with no definition is passed over;
any other is left out with a warning (below). The same test decides whether `Database` and `Criteria` make a QRANGE.

**The record buffer.** Excel puts every record together in one buffer of 274 bytes before writing it, so bytes a
record leaves unwritten keep what an earlier record put there. Only one record shows it: a formula written as its
value (below).

## Cells

Every cell record starts with a format byte, the column and the row (words), then its value:

| Type | Record | Value | Written for |
|-----:|--------|-------|-------------|
| `0x000C` | BLANK | None | A cell with no value whose format byte is not the default in WINDOW1, including a position with no cell when the margin corner gives the sheet another format |
| `0x000D` | INTEGER | Signed word | An integer cell (spec §9, type 1) up to 32767, and a number that is a whole number from −32768 to 32767 (`74.14`) |
| `0x000E` | NUMBER | Double, little-endian | Any other number; an error (below); a formula Lotus cannot express |
| `0x000F` | LABEL | Prefix character, text, `00` | Text; at most 240 characters, the rest cut with a warning |
| `0x0010` | FORMULA | Double, then a word length and the formula's bytes | A formula Lotus can express (below); TRUE and FALSE |

**Format byte** (`74.12`). Bit 7 is set when the cell is locked (spec §9): an unlocked cell's General is `71`, a
locked one's `F1`. Bits 6–4 are the format type and bits 3–0 the decimals or the special format. The built-in date
and time formats have Lotus formats of their own; any other format is classified as SYLK classifies it
(`72.20`, [SYLK](Sylk.md)), with at most 15 decimals:

| Excel format | Byte | Lotus |
|--------------|-----:|-------|
| `General`, and any format SYLK calls General | `F1` | Special 1, general |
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
| A document's own format | | Fixed, currency, percent or scientific with its decimals: `0.000` is `83`, `#,##0.0` `81`, `0.0%` `B1` |

The special formats go by the format's index, so they are the built-in formats 10 to 18 (spec §8). The thousands
separator is dropped: Excel never writes Lotus's comma type. A date or time keeps Excel's serial number, counted
from 1904 (`1/2/84` is 29221), which Lotus, counting from 1900, reads as another date.

**Label prefix.** A label starts with its alignment (spec §9): `'` for General and left, `^` centre, `"` right,
`\` fill. A number's alignment is not written.

**Logical values and errors.** TRUE and FALSE are written as the formulas `@TRUE` and `@FALSE` (value 1 or 0).
`#N/A` is a NUMBER of −∞ (`FFF0000000000000`), Lotus's NA; every other error a NUMBER of +∞ (`7FF0000000000000`),
its ERR. A formula keeps the same value: a number, 1 or 0 for TRUE and FALSE, or the error's infinity.

**Formulas Lotus cannot express.** A formula whose value is text is written as a LABEL of its value
(`="a"&"b"` is `'ab`). Any other formula the translator refuses is written as a NUMBER of its value, in a record 15
bytes long: the value is followed by the two bytes where the formula's length would have gone, left over from the
last record that reached them (usually the label beside it). Both warn.

**Warnings** (`72.0d`). Excel shows one alert the first time something cannot be written as it is: a formula
written as a value, a label cut, a name left out. Its default button goes on, and `SAVE.AS` in a macro gives TRUE
(every WKS Mapping part, WKS Formats). `ExportWks` returns false in the same cases.

## Formulas

A formula is translated (`74.04`, `74.07`, `72.1e`) into Lotus's reverse-Polish bytes, ending with `03`. Excel's
tokens become Lotus's one by one, with the changes below; any other token refuses the formula: text, the `&`, range,
union and intersection operators, an empty argument (`IF(A1,,2)`), array constants and array formulas, tables,
external references, and functions Lotus does not have. Excel also refuses a formula once its bytes reach 246, or
once 40 operands are waiting. Of the formula list's 482 formulas, 94 were translated.

**Operands.**

| Bytes | Operand |
|-------|---------|
| `00` + 8 bytes | A number constant, as a double |
| `05` + word | A whole number constant from −32768 to 32767 (Excel stores `-2` as the constant −2, so `-2^2` is `05 FEFF 05 0200 0D`) |
| `01` + column word + row word | A cell reference, and an area of one cell |
| `02` + four words | An area: first column, first row, last column, last row |
| `1F`, `20` | `#N/A` and any other error constant: @NA, @ERR; a deleted reference (`2A`, `2B`) is @ERR |
| `33`, `34` | FALSE, TRUE |

A reference word holds the column or row itself when absolute, or with bit 15 set the offset from the formula's
cell in bits 13–0 (14-bit two's complement) when relative: `A1` seen from `E1` is column `BFFF` (−1), row `8000`
(0); `$D$1` is column `0003`, row `0000`. An area taken as a value (an implicit intersection, spec §15.2) refuses
the formula.

**Names.** A name stands for its definition, translated in place (`74.05`): `Total`, defined as `$B$2`, is
`01 0100 0100`. A name refers to its definition's cells relative to the formula's cell. A name with no definition,
one that refers to itself, or one used for a value whose definition ends with an area of several cells refuses the
formula.

**Operators.**

| Excel | Lotus |
|-------|------:|
| `+`, `-`, `*`, `/`, `^` | `09`, `0A`, `0B`, `0C`, `0D` |
| `=`, `<>`, `<=`, `>=`, `<`, `>` | `0E`, `0F`, `10`, `11`, `12`, `13` |
| Negation, unary `+` | `08`, `17` |
| Parentheses | `04`, after the operand |
| `x%` | `x 100 /`: `05 6400 0C` after the operand |

**Parentheses.** Lotus formulas keep parentheses as a code after their operand, and Excel adds them where Lotus's
precedence would read the formula differently: after an operand that binds less tightly than the operator or
function taking it (`72.17`). Lotus binds ^ tightest (7), then negation and unary + (6), `*` and `/` (5), `+` and `-`
(4), comparisons (3), #NOT# (2), #AND# and #OR# (1). Excel does not keep how tightly an operand binds but reads it
from a byte of the formula (`72.19`): an operator or function binds by the byte where its token began, and an operand
by the byte where the token that made it began, which is its own first byte for a constant or reference and the
operator's or function's code otherwise. A code outside `08`–`17` binds loosest as an operator and tightest as an
operand, so a function takes its arguments as they are and binds tightest, and `=-A1^2`, where Excel negates first,
is `01 … 08 04 05 0200 0D`.

Where those bytes are not the ones meant, the parentheses follow the bytes all the same (`WKS Precedence`,
`WKS Precedence 2`, `WKS Precedence 3`):

* An operand given parentheses moves the byte the result binds by to the one after the last parenthesis put in,
  the start of the operand above it: `=AND(A1,A2,B1+B2)^2` has none before ^, its #AND# binding by B1's `01`.
* The top operand's parenthesis goes at the place its operator binds by, which is not the end of the arguments once
  a function's arguments have grown or shrunk: `=FV(A1=1,B1+2,-A3)` has a `04` after @FV's `3A`.
* A function whose arguments grew (a `08` or `05 0100 0A` added, @FALSE or IRR's guess written) binds by a byte inside
  them. In `=PV(A1,B1+B2,C1)^2` the negated `C1` goes first and @PV binds by `B1+B2`'s `09`, as + does, so it takes
  parentheses before ^; `=CHOOSE(A1,B1=1,$J$1)` binds by `$J$1`'s column byte, `09`, and puts `B1=1` in
  parentheses.
* A function whose arguments shrank (a negation or `+ 1` taken off) binds by the byte past the formula's end, left
  over from the formula translated before it, and the operand that lost its negation or `+ 1` binds as a comparison:
  Excel reads the byte at address 0 of its memory. After `=A1*A2*A3`, whose `0B` is where `=FV(A1,A2,-A3)` ends,
  that formula puts `A3` in parentheses.
* #AND# and #OR# of four arguments or more: Excel puts each operator before the next argument but one, at the start
  it held for that argument before the last combination moved the arguments down. From the fourth argument that
  start is the next argument's, or one that does not count the operators put in since:
  `AND(A1,A2,A3,A4,B1=-B2)` is `A1 A2 14 A3 A4 14 14 … 14`, and `AND(A1,A2,A3,B1=-B2)` puts its `04` before the
  second `14`.

**Functions.** Lotus gives each function one byte; one Excel calls with a variable number of arguments is followed
by the count, unless Lotus fixes it (IF, IRR, NPV, PV, FV, PMT, AND, OR). The full table (`74.07`, Excel's
function-to-Lotus table):

| Excel | Lotus | Byte | Translation |
|-------|-------|-----:|-------------|
| `NA` | @NA | `1F` | |
| `ABS`, `INT`, `SQRT` | @ABS, @INT, @SQRT | `21`–`23` | |
| `LOG10`, `LN`, `PI` | @LOG, @LN, @PI | `24`–`26` | |
| `SIN`, `COS`, `TAN` | @SIN, @COS, @TAN | `27`–`29` | |
| `ATAN2`, `ATAN`, `ASIN`, `ACOS` | @ATAN2, @ATAN, @ASIN, @ACOS | `2A`–`2D` | |
| `EXP`, `MOD` | @EXP, @MOD | `2E`, `2F` | |
| `CHOOSE(i, …)` | @CHOOSE | `30` + count | The index less 1, as Lotus counts from 0 |
| `ISNA`, `ISERROR` | @ISNA, @ISERR | `31`, `32` | |
| `FALSE`, `TRUE` | @FALSE, @TRUE | `33`, `34` | |
| `RAND`, `DATE`, `NOW` | @RAND, @DATE, @TODAY | `35`–`37` | |
| `PMT(rate, nper, pv)` | @PMT(principal, interest, term) | `38` | Only with three arguments: `−pv, rate, nper` |
| `PV(rate, nper, pmt)` | @PV(payment, interest, term) | `39` | Only with three arguments: `−pmt, rate, nper` |
| `FV(rate, nper, pmt)` | @FV(payment, interest, term) | `3A` | Only with three arguments: `−pmt, rate, nper` |
| `IF(c, a, b)` | @IF | `3B` | With no `b`, `@FALSE` |
| `DAY`, `MONTH`, `YEAR` | @DAY, @MONTH, @YEAR | `3C`–`3E` | |
| `ROUND` | @ROUND | `3F` | |
| `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX` | @SUM, @AVG, @COUNT, @MIN, @MAX | `50`–`54` + count | |
| `VLOOKUP(x, table, n)` | @VLOOKUP | `55` | The table a reference; `n` less 1 |
| `NPV(rate, values)` | @NPV | `56` | Only with two arguments, `values` a reference |
| `VAR`, `STDEV` | @VAR, @STD | `57`, `58` + count | |
| `IRR(values, guess)` | @IRR(guess, range) | `59` | The guess first, +∞ when left out (0.1 in 1.5) |
| `HLOOKUP(x, table, n)` | @HLOOKUP | `5A` | The table a reference; `n` less 1 |
| `DSUM`, `DAVERAGE`, `DCOUNT`, `DMIN`, `DMAX`, `DVAR`, `DSTDEV` | @DSUM … @DSTD | `5B`–`61` | The field less 1 |
| `AND(a, b, …)`, `OR(a, b, …)` | #AND#, #OR# | `14`, `15` | At least two arguments and no range: `a b 14 c 14` |
| `NOT` | #NOT# | `16` | |
| `ROW()`, `COLUMN()` | — | `05` + word | Only with no argument: the formula's own row or column number, as a constant |

Every other function refuses the formula, as does a function given an argument Lotus cannot take.

**Negating and taking 1** (`72.1a`). The negated payment and the index or field less 1 are folded where they can be:
a constant is changed in place (`CHOOSE(3,…)` has `05 0200`; it becomes a double past −32768 to 32767), a negation
is taken off (`PV(r,n,-A1)` has `A1` alone), and `x+1` loses its `+ 1`; anything else gets `08`, or `05 0100 0A`,
after it. Excel looks for the negation or `+` at the byte the operand binds by, so `CHOOSE(NOT(A1)+1,2,3)`, whose
#NOT# took parentheses, keeps its `+ 1` and has `05 0100 0A` after it. Excel 1.00 folds a constant wrongly: a
negated or reduced constant that is negative or above 127 comes out wrong (`FV($C4,A1,2)` has −1 for −2), −32768
negated or less 1 is written as the bytes of +∞ without a code before them, and a negated or reduced `NA()` corrupts
the formula ([Excel's bugs](ExcelBugs.md)). The library writes the right value, and `1F 08` or `1F 05 0100 0A` for
`NA()`.

## Excel 1.5

Excel 1.5 rewrites the writer (segment `7b`, with the formula helpers in `79`): WINDOW1 in `7b.03` (`74.01` in 1.00,
`73.01` in 1.03, `75.01` in 1.04), the translator in `7b.06` (`74.04` in 1.00), the function table in `7b.09`
(`74.07`), the function arguments in `79.20` (`72.1e`) and folding in `79.1c` (`72.1a`). 1.04 keeps 1.00's. It was
read from that code and from Excel 1.5's exports of the same sheets (`Save As WKS 1.5`, `WKS Mapping 02 1.5`–`06 1.5`,
`WKS Precedence 1.5`–`3 1.5`, `WKS Formats 1.5`) and of a sheet of what 1.5 adds (`WKS Mapping 1.5`, list in
`tests/Data/wks-mapping-15.txt`); the library writes all eleven byte for byte.

* **WINDOW1's cursor** is the active cell of the front window, where 1.00 to 1.04 always write A1.
* **A formula written as its value** is a NUMBER of 13 bytes, without the two left-over bytes.
* **An empty argument** is written as the constant 0 (`05 0000`), where 1.00 refuses the formula.
* **IRR** with no guess gets 0.1, where 1.00 writes +∞.
* **Folding** a negation or taking 1 changes a number constant to its right value, and to `05` and a word when that
  is a whole number from −32768 to 32767: 1.00's three folding bugs are gone. Anything else gets `08` or
  `05 0100 0A` as before.
* **YEAR** gets `05 6C07 09` (+ 1900) after @YEAR, since Lotus counts years from 1900, unless the formula already
  takes 1900 off right after it (`YEAR(A1)-1900`, `1E 076C 04` in Excel's tokens), when both are dropped.
* **AND and OR** of four arguments or more: 1.5 works out each operator's place again from the top of the stack,
  where 1.00 adds to a place it no longer updates. Where the parentheses go is unchanged.
* **1.5's own functions** that Lotus has are written as Lotus's: COUNTA as @COUNT, STDEVP as @STD, VARP as @VAR,
  TRUNC of one argument as @INT, DCOUNTA, DSTDEVP and DVARP as @DCOUNT, @DSTD and @DVAR (the field less 1), ISERR as
  @ISERR, and LOG of one argument as @LOG. LOG of two arguments, ISNONTEXT, ISNUMBER and SEARCH refuse the formula,
  as do text and `&`, which 1.5 writes only in WK1.

## Open questions

None.
