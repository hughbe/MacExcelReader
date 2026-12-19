# Excel 1.x bugs and quirks

Behaviour of Excel itself found while writing and testing files: crashes, silent data loss and output that
looks wrong but isn't. Each entry says which Excel showed it and how. The format is in the
[specification](Spec.md); [Testing in a real Excel](Testing.md) describes how files are checked in a real
Excel under Mini vMac.

## Files that break the cell-table margin (Excel 1.03)

Seen in Excel 1.03 under Mini vMac, November 2026.

Excel uses only rows `0 … word[0x014] − 1` and columns `0 … word[0x274] − 1` of the cell table (§6.1). In the
last-index form, which every file Excel 1.03 writes uses, that leaves the table's last row and column as a
margin. Excel's own files never have values there, but Open does not check. A file with values in the margin
makes Excel 1.03:

| Symptom | Example |
|---|---|
| **Hangs** while drawing the window, with the watch cursor showing until the emulator is killed | Any table with one row (word `0x014` = 0) |
| Leaves values in the last row and column undrawn. They are still there: selecting the cell shows them in the formula bar. | Text in A13 of a 13-row table |
| Loads the cells of the last column of a row over one another. One cell ends up with the last one's record and the others are lost when the file is saved. | D1:F1 of a 6-column table all become F1's formula |
| Drops rows from the end of the sheet. The rows are gone when the file is saved. | A 115-row macro sheet re-saved with 89 rows |
| Leaves defined command macros out of Macro > Run | The same 115-row sheet |

The library always leaves the margin blank when it writes the last-index form.

Excel 3.0 also hung while converting a 578-formula sheet the library wrote before this fix, with values in the
margin. Excel 3.0 needs System 6, which none of the harness's disks has, so the sheet has not been run in it since.

## Opening a large macro sheet runs out of memory (Excel 1.03)

Seen in Excel 1.03 under Mini vMac. A macro sheet with all 578 formulas of `tests/Data/formulas-1.0.txt`
stopped at 92% of Open with "Out of memory". Sheets of about 100 formulas (around 13 KB) open fine. The limit
depends on the memory given to Excel, so this is a practical limit rather than a format rule. `sheet --split`
exists for it.

## OPEN stops a macro to ask about links (Excel 1.03)

Seen in Excel 1.03. A macro that opens a file linked to other documents, such as `CLOCK.CH`, stops at "Update
references to non-resident sheets?" until someone answers. While the dialog is up, the macro's next commands
can act on the wrong window. Pass 0 as OPEN's second argument (`=OPEN("Disk:File",0)`) to skip the question.

## Macro FORMULA takes only R1C1 text (Excel 1.00, 1.03)

Seen in Excel 1.00 and 1.03, whatever `A1.R1C1` has set. The macro command `FORMULA("=A1+1")` returns `#VALUE!` and enters nothing;
`FORMULA("=R1C1+1")` works. In R1C1 mode `A1` is not a reference at all, so `=Other!A1` became a reference to
an external *name* `A1`. Text from GET.FORMULA, which is R1C1, can be passed straight back.

## Calculation mode and reference style are global

Seen in Excel 1.03. CALCULATION and A1.R1C1 change a setting for the whole program, not for the active sheet:
every sheet saved afterwards carries the new value in its state block (§6, 0x002 and 0x006), and formulas
typed afterwards are read in the new reference style.

## Out of memory makes OPEN fail quietly (Excel 1.03)

Seen in Excel 1.03. With a large macro sheet open (a 345-row Driver after recompiling 100 formulas), the macro
command OPEN returned `#VALUE!` for a small file, and opening it by hand reported "Out of memory". A macro
that does not check OPEN's result carries on with the wrong window active.

## SYLK export leaves a position out after the grid size (Excel 1.00)

Excel 1.00's SYLK writer writes the grid size, `B;Y<rows>;X<columns>`, through the same code that places cells,
so the first cell record leaves out a `Y` or `X` that equals the grid size: in a sheet one column wide, the first
cell has no `X` (`Format Compiler`). A reader that does not treat `B` as setting the position puts that cell in
the wrong column.

## SYLK export misreads a name's relative row (Excel 1.00)

In a name definition a relative row is a 14-bit offset (spec §11). Excel 1.00's R1C1 writer takes the sign from
the relative-column flag instead of from the offset, so a name defined with a relative row and column three rows
up is written `R[+16381]C[-2]` rather than `R[-3]C[-2]`, while one with an absolute column is right (`R[-1]C2`;
`Relative Names` sample).

## WKS export folds negated constants wrongly (Excel 1.00)

When the WKS export negates an argument or takes 1 from it ([WKS](Wks.md)), it changes a whole-number constant in
place (`72.1a` in 1.00). It swaps the constant's bytes to Lotus's order with a sign-extending shift, so the high
byte of a result that is negative or above 127 comes out `FF`: `FV($C4,A1,2)` should have −2 (`FEFF`) and has −1
(`FFFF`) (`WKS Mapping 03`). A result outside a word, which only −32768 gives, should become a double; Excel writes
the eight bytes of +∞ from the constant's first byte, with no code before them, so Lotus reads `00` and a double made
of the other seven and the byte after: `PV(A1,B1+B2,-32768)` (`WKS Precedence`).

The same code takes a negated or reduced `NA()` for a number. It reads the eight bytes after the @NA's `1F` as one,
negates it or takes 1 from it, and writes the bytes of +∞ over the `1F` and the seven bytes after it; where the
result is a whole number in a word it writes `05` and the number instead and moves the bytes after the @NA six back,
before the formula's start. Either way the formula is corrupt: `PV(A1,A2,NA())`, `CHOOSE(NA(),1,2)` and
`VLOOKUP(A1,$A$1:$B$3,NA())` (`WKS Precedence 2`). The library writes the right value, and `1F 08` or
`1F 05 0100 0A` for `NA()`.

## SIGN(-0) and INT(-0) are −1 (Excel 1.00 to 1.5)

Excel folds a minus sign into a number constant, so `=SIGN(-0)` stores negative zero (`1F 80 00 00 00 00 00 00 00`),
and SIGN of negative zero is −1 rather than 0 (`Calc 1` sample; docs/Calculation.md). GET.FORMULA gives the formula
as `=SIGN(-0)`. `INT(-0)` is −1 too, and the zero shows its sign wherever it becomes text: `=-0&"x"` is `-0x`, and
`=(-0)=0` FALSE (`Fuzz Questions 2`, `3`). MATCH takes its type's sign with the same test, so a type of −0 acts as −1:
over E1:E3 holding 1, 2 and 3, `MATCH(2,E1:E3,-0)` is #N/A, as `MATCH(2,E1:E3,-1)` is, and `MATCH(2.5,{3,2,1},-0)` is
1 where a type of 0 gives #N/A. A cell holding −0 and `SUM(-0)` act the same way, while `-0-0` is +0 and gives 2, in
1.00, 1.03 and 1.5 (`Match Negative Zero`). The #N/A of `MATCH(2,E1:E3,-0)` in the fourth fuzz round (`Calc Fuzz S12
02`) has this cause.

## A negative number in a narrow column can show as 0 (Excel 1.00)

General writes the minus sign before it knows whether any digits will fit. When the number rounds to nothing in
the room the column has, Excel writes `0` over the sign: −123 shows as `0` in a 12- or 15-pixel column (Geneva
10), where 123 shows as nothing and −7 as `#`, and −0.4 shows as `0` in a 19-pixel column. A positive number
never shows as a 0 it is not ([Display](Display.md); `display-1.00.txt`).

## A bold TRUE, FALSE or error makes later numbers show fewer digits (Excel 1.00)

Excel lays a bold value out with the bold font's digit width, which General divides the room by, and puts the
plain width back afterwards only for numbers. After a bold TRUE, FALSE or error, every General number drawn later
in the same redraw of the window is fitted as if it were bold: in a 34-pixel Geneva 10 column 0.486 shows as
`0.5` instead of `0.49`, and −1626.9319535358 in an 87-pixel one as `-1626.932` instead of `-1626.93195`. The
next redraw starts with the plain width again, so the same cell can show differently depending on what was
drawn before it ([Display](Display.md); `Render Random` samples). The French Excel 1.01 fixed it, and 1.03 on:
they put the plain width back after a boolean or error as well.

## A file cut short before its print section crashes Excel 1.03

An empty worksheet missing only its last 3 bytes (section 7's page-break counts and print flag) stops Excel 1.03
with "Sorry, a system error occurred. coprocessor not installed". Excel 1.00 and 1.5 refuse the same file with
an error, as all three do for files cut shorter (spec §17.2; docs/Testing.md).

## Words in a typed time count as numbers (Excel 1.01 to 1.04)

Excel 1.01 and later read a typed date or time as tokens and keep a month's name or AM or PM as a number in the same
list as the numbers: a month's is its number negated, AM's −22 and PM's −21. A text with more of these words than
the date and time can use reads one where a number belongs (docs/Calculation.md, `Typed Date Code`, `Typed Time
Range`):

* In 1.01 and 1.03 `1:30 AM PM` takes `PM` as the time's AM or PM and `AM` as its seconds, read as 65,514, so it is
  1.32 (1 day, 7:41:54); `12 AM PM` takes `AM` as the minutes, −22, so it is 11:38.
* In 1.03 `Jan Feb` is January's day −2, 29 December of the year before.
* Spaces after a separator make a token with no value, so the values after it fall a place behind their separators.

Excel 1.04 takes only one month's name and one AM or PM, and 1.5 also refuses a time's parts out of range, which
leaves only the misplaced values after spaces.

## Some DATE arguments give nonsense (Excel 1.00 to 1.5)

`DATE(1904,1,0)` gives 15824.73037037 and `DATE(2040,12,31)` 328.73037037037, neither a date at all; the day
before 1 January 1904 should be #NUM! and the last day of 2040 is 50039. The Macintosh ROM's Date2Secs counts the
days in a 16-bit word, so day 0 is 65,535 days on, and the seconds in 32 bits, which 2040's last days pass; Excel
counts a day past 28 on from the 1st, so 31 December 2040 is 1 December plus 30 days (docs/Calculation.md). `DATE(1984,0,1)` gives 29701 (26 April
1985) rather than 1 December 1983, and `DATE(1984,1,-1)` gives 1 January 1984 (`Calc 2` sample). Excel 1.03 refuses a date in 2040 after
6 February, the last day the ROM counts, by the month and day given, so `DATE(2040,12,31)` is #NUM! there; the rest
stay, `DATE(1904,1,0)` and `DATE(2040,1,40)` (49713, past 6 February) included, through 1.5 (`Date Limits`).

## ACTIVATE needs the window title (Excel 1.00)

Excel 1.00 titles a window with its volume when the document is not on the startup disk (`Ws:F 01 saved`), so
`ACTIVATE("F 01 saved")` fails. The same title is written as the document name in workspace files (Appendix
B). It is the document's name for links too: a call to a function macro on `'FM saved'` gives #REF! while the macro
sheet is open as `Test:FM saved`, and works as `'Test:FM saved'!Sq(3)`, though a plain reference such as
`'FM saved'!$D$1` still reads the file from the disk (`Function Macros`). Excel 1.03 and 1.5 leave the volume out.

## GET.FORMULA's whole-row text does not compile back the same (Excel 1.00, 1.03)

Seen in Excel 1.03. `=A1:IV16384` comes back from GET.FORMULA as `=R[-20]:R[16363]`, and entering that text
gives a different formula: a range of two whole-row areas wrapped in a memory area (`46 … 25 … 25 … 11`).
Excel 1.00 does the same for any whole rows or columns with a relative end: `C[-5]:C[-4]` (A:B from F5),
`C2:C[-4]` and `R[-9]:R[-7]` each compile to two areas joined by `:`, and only `C1:C2`, absolute at both ends,
to one area. GET.FORMULA shows `$B:B`, whose ends are the same column, as one column (`C2`), which compiles
back as `$B:$B`, and `E:$E` in B8 as `C[3]` (`Typed Columns`). Typed A1 text has none of this: `=D:E`, `=$D:E` and `=E:$E` are
each one area (spec §15.4). So `excel-test --recompile`, which enters GET.FORMULA's text, does not show how Excel
compiles typed A1 text for these; typing them does (`sheet --type`, docs/Testing.md). SYLK import compiles its R1C1
formulas the same way (`S Row Ranges`: `R[-1]:R[1]` in row 21 is `20:20:22:22`, `R1:R16384` one area), and so does
the library wherever it reads R1C1 text: SYLK, FORMULA and the other macro commands.

## Some refused ranges crash the compiler (Excel 1.00)

Seen in Excel 1.00 under MAME, entering formulas with the macro command FORMULA. Excel refuses a non-reference
operand of `:` or intersection (spec §15.4) with a syntax error, but these crash it with a system error
(ID = 02) instead:

* a function call that cannot return a reference, then `:` or a space, then a union in parentheses whose last
  reference has a relative row or column: `=SUM(R1C1):(R1C1,R[-2]C[-3])`, `=SUM(R1C1) (R1C1,R[-2]C[-3])`,
  `=AND(R1C1,R1C2):(R1C1:R2C2,R[-2]C[-3])`. With that reference absolute (`=SUM(R1C1):(R1C1,R3C3)`), a
  relative one earlier in the union (`(R1C1,R[-2]C[-3],R1C1)`), or no union (`=SUM(R1C1):(R[-2]C[-3])`),
  Excel gives the syntax error;
* a minus sign on the right of `:`: `=R1C1:-R2C2`.

## A padded thousands format loses its exponent (Excel 1.00)

Seen in Excel 1.00. The format compiler (`07.09`) pads a thousands format with fewer than four integer positions
by inserting a `#` run before the first integer run when that run is `0`, and then writes the exponent's digit
count where its byte was before the insertion: on the character of the `E` literal (spec §7). So `0,00E-00`
shows a control character where the `E` should be, and the exponent takes a count left over from memory, which
need not be the same when TEXT compiles the format again: 1E10 shows as `1,000` and the exponent's digits.

TEXT (`43.00`) compiles its format into a buffer in its own stack frame, so the count is whatever byte an earlier
TEXT call left at that place, as long as nothing else used that stack between them. Taking it so explains all five
such results in the `TEXT Formats` samples: `0,00.00E+00+` shows 0 as `0,000.00+00+` with a count of 1 left by the
row before, and `0,0"N"0E-000` shows 36161.5 as `3,61N6000` with a 4, so the exponent's 1 never shows. The library
takes the count as 0, so these formats show the exponent as if it had no placeholders.

## A format with two exponents crashes TEXT (Excel 1.00)

Seen in Excel 1.00 under MAME, with 280 random formats one to a sheet. FORMAT.NUMBER refuses a format with two
exponents in a section, as the library does, and so does TEXT when they are in the first section: it gives
`#VALUE!` (`TEXT Two Exponents`, `0E+00 0:0E+00 0`, and 13 others). With them in a later section, TEXT stops Excel
with a system error (ID = 02), whichever section the value uses: `TEXT(100,";####0.0E+0"" kg""0.00E+00;…")`
crashes, though 100 takes the empty first section. All seven such formats crashed, and no other format did.

## MATCH of type 0 gives the wrong place after other types (Excel 1.00)

`MATCH(value, vector, 0)` passes over values of other types and empty cells, as every lookup does, but gives one
more than the place of the last value of the looked-up type before the one it found, the place a type 1 search would
have kept, rather than the found value's own: `MATCH("x",{1,2,"x"},0)` is 1, `MATCH(3,{1,"a",3},0)` 2 and, with 5,
−2.5, `abc`, TRUE, 12, 0, `1/2/84` and FALSE in D1:D8, `MATCH(FALSE,D1:D8,0)` 5. With nothing of another type
before it the place is right. Excel 1.01 and later give 3, 3 and 8 (`Calc Types` and `Text Formats Plain` samples;
docs/Calculation.md).

## MATCH of empty text depends on memory (Excel 1.00 to 1.5)

`MATCH(text, vector, 0)` matches text with the criteria's wildcard matcher (`4c.1f` in 1.00, `53.1f` in 1.5), which
splits the pattern into pieces at each `*` and notes whether the piece it is on began with one. Once the pattern is
used up, text left unmatched fails unless that note is set. An empty pattern has no piece, so the note is never set
and the matcher reads the word left over in its frame by whatever last ran at that depth. Empty text therefore always
matches empty text, but matches other text only when that word is not 0. Mostly it is not: `MATCH("",{"a","b"},0)` is 1
in every release. In Excel 1.5 a MATCH of other text whose last piece does not begin with `*` leaves it 0, so
`MATCH("",{"x";""},0)` after `MATCH("ab",{"a","ab"},0)` is 2. It stays 2 after LOOKUP, MATCH of type 1 or −1, SEARCH,
EXACT or `=`, and is 1 again after HLOOKUP, VLOOKUP or DCOUNT, which leave the word set. In Excel 1.00 the same
formulas gave 1 throughout. The library takes empty text as equal to any text (`Match Empty` samples of 1.00 and 1.5;
docs/Calculation.md, "Lookups").

## LOOKUP reads a result array it should not (Excel 1.00 to 1.5)

`LOOKUP(value, lookup, result)` with an array as the result gives the place found only when the result lies the same
way as an array lookup vector and is long enough. After a lookup vector that is a reference, down a result of one
row, or past the result's end, it reads from what is left over in memory: `LOOKUP(2,{1;2;3},{10,20,30})` was #VALUE!
on a sheet of its own and 20 on a sheet of other lookups, `LOOKUP(2,E1:E3,{10;20;30})` #VALUE! and 30,
`LOOKUP(1,{1},{5,6})` empty text and 1, `LOOKUP(1,{1;2},{5})` #VALUE! and 1, `LOOKUP(3,{1,2,3},{10,20})` 1 and
`LOOKUP(2,{1,2,3},{10;20;30})` 5.5E−302; `LOOKUP(D1,E1:E3,{10,20,30})` gave text made of bytes from memory. Across a
result of one column the first place gives the second element (`LOOKUP(1,{1,2},{5;6;7})` is 6) and later ones read
past its end. Sheets of a hundred lookups with some of these among them stopped Excel 1.00 and 1.03 with a system
error (ID = 02) as they recalculated, though each formula alone did not, and sheets of six saved with every cell lost
(docs/Calculation.md, "Lookups"; the `Lookups` samples of 1.00, 1.03, 1.04 and 1.5). In the calculator sweep
`LOOKUP(2,E1:E3,{1;2;3})` and `LOOKUP(2,E1:E3,{5})` were 0 (`Calc Sweep 25`).

## MATCH takes its type from memory when it is not a number (Excel 1.00 to 1.5)

`MATCH(value, array, type)` reads its type through the routine that takes a number from a value or a single cell
(`15.0c` in 1.00). Given a reference or array that does not hold a number, that routine reports #REF! but MATCH
does not stop: it goes on with whatever type is left in memory. In Excel 1.00's calculator sweep every such type, a
text cell, a range or an array of text, acted as 1; in Excel 1.5 `MATCH(2,E1:E3,{"a",TRUE,3})` over 1, 2, 3 was
#N/A, as for a type of −1 (`Calc Sweep`, docs/Calculation.md, "Lookups").

## LOGEST leaves the overflow flag for the next formula (Excel 1.00)

`LOGEST` takes ln of each y as it reads it. Where a y at or below 0 comes before one that is not a number,
`LOGEST(D1:D8)` over 5, −2.5, `abc`, … , ln raises the interpreter's overflow flag and `LOGEST` then stops with
#VALUE! without clearing it. The flag outlives the formula: the next formula's first operator or function that checks
it gives #NUM! and clears it, so `=1+1` after it is #NUM! and `HLOOKUP(NOT(FALSE),P1:R2,#DIV/0!)` #NUM! rather than
#DIV/0!, while a formula with no such check is unharmed (`Leftover Flag`, `Calc Fuzz S9 06`). The library works each
formula out on its own and gives 2.

## A lookup's column wraps past the sheet (Excel 1.00 to 1.5)

`VLOOKUP`, `HLOOKUP`, `INDEX` and the database functions work out the row or column they read as a 16-bit word, the
table's first plus the place, and compare it only with the table's last. A place large enough wraps the word
negative, which passes, and the cell it names is none, so the result is 0 rather than #REF!:
`VLOOKUP(3,K2:L5,32767)`, `VLOOKUP(3,K2:L5,-1E+300)` (−32768 less 1 wraps to 32767), `INDEX(D1:E3,2,32767)` and
`DSUM(J1:L5,32767,N1:N2)` are all 0 (`Calc Sweep`, docs/Calculation.md, "Arguments").

## Display quirks of GET.FORMULA (Excel 1.03, 1.5)

Seen in Excel 1.03; the whole-row and array-formula ones also in Excel 1.5. These look like mismatches but the formula is right:

* GET.FORMULA returns R1C1 text even when the sheet shows A1 references: `=A1%` in B4 is `=R[-3]C[-1]%`.
* A range of whole rows is shortened: `=A1:IV16384` becomes `=R[-20]:R[16363]`, and `=$A$1:$IV$16384` becomes
  `=R1:R16384`.
* External documents get a leading colon inside the quotes: `=Budget!Rate*2` becomes `=':Budget'!Rate*2`.
* Array formulas come back without braces, and every cell of the range gets the anchor's text, its offsets
  counted from the anchor: `{=A1:A2*2}` in B60:B61 is `=R[-59]C[-1]:R[-58]C[-1]*2` in both cells.
* Small numbers are written out in full: `1.5E-10` becomes `0.00000000015`.

## Loaded formulas keep their stored values (Excel 1.03)

Seen in Excel 1.03 under Mini vMac. A sheet written with every formula's result set to 0 and state word
`0x018` at 0 still showed 0 for `=1/0` and `=SQRT(-1)` after CALCULATE.NOW, in automatic calculation. Excel
recalculates a loaded formula only when something it depends on changes, when it opens a file whose state
word `0x018` is 1 or 2 (§6), or when the formula's own record has a non-zero link at offset 8 other than `FF FE`,
which puts it on the list of formulas waiting to be recalculated (§12.3; `Dirty` experiment in Excel 1.00). A
writer that cannot work out the results should set the state word, or `FF FF` at offset 8 of each formula.

## TABLE with one argument takes a second input it was not given (Excel 1.00 to 1.5)

Seen in Excel 1.00 and 1.03, and read from Excel 1.00's code (`4b.05`); Excel 1.5's (`52.05`) is the same. The
macro command TABLE copies its arguments into a buffer on the stack without clearing it, and treats each slot whose
row is not the "missing" marker `0x4000` as an input. With one argument, `=TABLE(!Y7)`, the second slot keeps
whatever an earlier procedure left there, so the table gets a column input it was not given, or none at all: P1
every time in Excel 1.03's tests; in Excel 1.00 no table as the first TABLE of a run, and W479 after
`TABLE(!$Y$7,!$X$5)` (`Table One Argument First`, `Table One Argument After`). Write `=TABLE(!Y7,)` for a table
with only a row input. `ExcelMacroRunner` does not carry it out.

In Excel 1.5 run from a macro, `TABLE(!D1)` and `TABLE()` with D1:E2 selected stop Excel with "Sorry, a system error
occurred", ID 02, an address error (`Macro Sweep` sheet 35, December 2026: each alone on a sheet stops it, and the
sheet's 57 calls with two arguments run). Excel 1.00 gives TRUE for `TABLE()`, so the runner does too.

## Old fixed-argument tokens in Excel 1.5 (deliberate)

Not a bug, but it looks like one. It was read from Excel 1.5's Save code, and the samples bear it out. Excel
1.5 gave FORMULA, ACTIVATE, CLOSE, VSCROLL, HSCROLL, FORMULA.ARRAY and FORMULA.FILL an optional argument. Its
Save still writes a call with only the old minimum number of arguments in the fixed-count form (`0x21`), so
older releases can read it. A pre-release 1.5 build in the samples lacks this and writes `FORMULA(A1)` as `42
01 39`. See §2.3 and §15.4 of the specification.

## Names out of order break typed formulas (Excel 1.00)

Seen in Excel 1.00 under Mini vMac, November 2026 (`Names Unsorted`).

Excel looks a typed name up by searching its alphabetical name table (§11) and does not check that a file's names
are in order. With `Zeta` and `Alpha` written after the built-in names, `=Alpha*10` gave `#NAME?` and added a
second, undefined `Alpha` to the table, while formulas already holding `Alpha`'s index kept working. The library
sorts the names, and renumbers the formulas, whenever it saves names that changed.

## Large and small constants become text (Excel 1.00)

Seen in Excel 1.00 under Mini vMac, November 2026 (`Constant Range`, `Constant Edges`).

Excel takes a number constant only from 1E-307 to below 1E+306 (§15.4), well inside a double's range. A formula
with a constant outside it is refused without a message when entered with FORMULA, and the constant typed on its
own (`1E306`, `1E-308`) becomes text.

## NaN shows as a large negative number (Excel 1.00)

Seen in Excel 1.00 under Mini vMac, November 2026 (`NaN Cells`, `NaN Wide`).

Excel never makes a NaN, but a file can hold one. Its decimal conversion reads the exponent as a number, so a
NaN shows as `-2.6965397022935E+308` whatever its sign, and infinity as `1.7976931348623E+308` (§12.1).

## Format indices past the document's formats can crash Excel (Excel 1.00)

Seen in Excel 1.00 in MAME, November 2026 (`excel-test run`).

Open does not check a cell's number-format index against the document's formats (spec §7), and nor does the cell
formatter (`19.0e` in 1.00): it takes the compiled format 10 bytes per index past the start of the current format
table and interprets whatever it finds there. A cell whose index is past the table is drawn blank (`Format Missing`,
one cell at 21 with two user formats; `Format Missing 63`), but some sheets with two or more such cells crash Excel
with system error 10 while it draws the window: two cells at 30 and 40 do, two at 21 and 22 do not, and nor does one
at 63. Which indices crash depends on the bytes that lie past the table in memory, which the file does not decide. Excel's own files never have such indices; a file renumbered from another
count of built-in formats can (spec §7).

## A criteria name from a formula can be read by its old result (Excel 1.00)

Seen in Excel 1.00. A database function takes a criteria name from a formula only when the result the formula
already holds is text: `4c.11` checks the stored result's type before it recalculates the formula (`05.16`). Excel
recalculates a sheet row by row, so a function above a criteria name `="Qty"` that last held 0 finds no field of that
name. It then takes the column as computed criteria, and `>5` under it matches nothing (`Database 03`, B98 and B99).
Placed below the name, the function finds it (`Database Headers`). The library always reads the name's new result.

## PPMT takes an earlier payment (Excel 1.5)

Seen in Excel 1.5 under MAME, November 2026 (`Functions 1.5 Math`).

PPMT (`2f.1c` in 1.5) is the payment less IPMT, and reads the payment from a global that IPMT (`2f.1b`) fills when it
works out PMT. In the first period with payments at the start, IPMT returns 0 before working the payment out, so PPMT
takes whatever payment an earlier formula left there: `=PPMT(0.1,1,3,1000,0,1)` gave −432.33, the payment of the
`PPMT(0.1,3,3,1000,100)` worked out just before it, not −365.56. The calculator gives the payment.

## GET.WINDOW counts columns with the wrong sheet's widths (Excel 1.5)

Seen in Excel 1.5 under MAME, November 2026 (`Macro Get`).

GET.WINDOW(15), the last column a window shows (`4e.01` in 1.5), adds up column widths from a global table that
holds the widths of the document being calculated: the macro sheet whose formula asks, not the window's sheet. With
column E of the worksheet 150 pixels wide and the macro sheet's columns all 75, a 493-pixel window showing A to E
whole gave 6, the answer for the macro sheet's widths. The runner uses the window's own sheet and gives 5.


## A cut moves a reference's corners apart (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Array Editing` P13, I15).

Cutting and pasting moves each corner of a reference that lies in the cut cells and leaves the other where it was,
then takes the box around the two, so a reference that reaches outside the cut cells grows to cover cells it never
did: `=SUM(A3:A5)` with A4:A6 cut to H7 is `=SUM(A3:H8)`, and `A4:A6` with A3:A5 cut to H7 is `A6:H8`. In P13 that
put F5's `=SUM(A3:H8)` inside its own area. The runner does the same.

## Refused pastes and fills still give TRUE (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Array Editing` A12, A16, R10, R12).

When `PASTE` of copied cells, `PASTE.SPECIAL`, `FILL.DOWN`, `FILL.RIGHT` or `DATA.SERIES` would change part of an
array formula or table, Excel shows its alert and does nothing, but the command gives TRUE, as if it had worked
(`PASTE`'s loop, `3e.04` in 1.00, returns the result it set before pasting). A macro cannot tell. `CUT` and `PASTE`, `INSERT`,
`EDIT.DELETE`, `CLEAR`, `FORMULA`, `SORT` and `TABLE` give #VALUE! for the same refusal.

## SORT leaves a moved array formula's values (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Array Editing` R04).

SORT recalculates the formulas it moves, but not an array formula moving with its line: `{=A3:A5*2}` moved from
column C to column A by sorting columns is `{=#REF!*2}` and still shows 2, 4 and 6, while the formulas depending
on its new cells are recalculated with those values. The runner does the same.

## SPLIT refused for negative rows still moves the right panes (Excel 1.5)

Seen in Excel 1.5 under MAME, December 2026 (`Split Panes` SP05).

`SPLIT(columns, rows)` works out the columns first and, in a window not split down, sets the column the right panes
start at, then gives #VALUE! for a negative row count (`0f.47` in 1.5) without splitting: `SPLIT(2,-1)` on an
unsplit window leaves it unsplit but its right panes starting at column C, where a later split down shows them from.
The runner does the same.

## SPLIT works out the rows' pixels in 16 bits (Excel 1.5)

Seen in Excel 1.5 under MAME, December 2026 (`Macro Sweep`), and read from its code (`0f.44`). SPLIT multiplies the
rows by the row height, cuts the product's size to a whole number, gives it the product's sign and keeps only the low
word, refusing a size past what a word holds. So `SPLIT(1,32767)` gives #VALUE!, while `SPLIT(1,-1E+300)`, whose
size wraps round to a small number, splits a pixel down rather than giving #VALUE! as other negative counts do. The
runner does the same.

## GET.WINDOW with an empty name reads the last name again (Excel 1.5)

Seen in Excel 1.5 under MAME, December 2026 (`Get Window Names`). `GET.WINDOW(type, name)` keeps the name it was last
given, from call to call, and a call with the name left empty, `GET.WINDOW(3,)`, reads it again rather than the
active window: after `GET.WINDOW(3,"Worksheet2")` it reports Worksheet2, after a name that is no open window 0, and
before any call named one 0. A name that is no open window gives 0 whatever the type, a title and logical values too.
The runner does the same.

## INSERT on hidden columns gives a value left over from memory (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Macro Fuzz`, then `Insert Hidden` and `Insert Rows Hidden` in `Macro
Probes`). INSERT shifting cells right moves them by the selected columns that are not hidden, counting each column of
width 0 out (`4d.02` in 1.00). When every selected column is hidden the count is 0, and the command returns without
pushing a result, so the macro gets whatever was left on Excel's stack: `COLUMN.WIDTH(0)` then `INSERT(1)` over D1:E2
gave error code 18, which no Excel error value uses, and changed nothing. Excel 1.5 returns FALSE there (`54.02`). The
runner gives FALSE in both, and lists the 1.00 cells as known differences.

## Text import puts cells past the sheet's edge (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Wide` and `Tall` in the `Imports` samples). The text reader (`6e.02`)
moves to the next column for every tab and the next row for every line end without checking either against the
sheet's last, so a line of 300 fields fills columns 1 to 300 and a file of 16,390 lines rows 1 to 16,390. Excel saves
the cells past column IV and row 16,384 in the file, in a table larger than the sheet, and reads them back, though
no window can show them. The importer keeps them too.

## A text file calling TABLE is not calculated (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Table Abort 1`–`3` and the `TT` and `TV` probes in the `Imports`
samples, and Excel's own export `Text Tables`). A text file's formulas are compiled as typed, so `=TABLE(,X1)` becomes
a call to TABLE in an ordinary cell, which typing could not enter. When any formula of the file calls it, Excel
works out none of them after reading: every formula keeps 0, those before the TABLE cell too, as in
`3⇥=A1*2↵=TABLE(,A1)`, where `=A1*2` is saved as 0. A file of the same formulas without TABLE is calculated.

## Importing text in R1C1 style stops at an A1 reference (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026. With the workspace in R1C1 style, a text file with `=A1+1` in a field
brings up the Define Name dialog and the alert "Illegal name" partway through the import, as if the text had been
typed into Define Name: `A1` is not a name Excel can define in R1C1 style. In A1 style the same field is a formula.
SYLK formulas are always read in R1C1 style, so a SYLK file with `C;Y2;X1;K0;EA2` stops the same way, whatever the
workspace shows (`S Formula Forms` in tests/Data/Imports, which Excel never finished opening).

## O;E after a table crashes SYLK import (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`S O After Table` in tests/Data/Imports). A SYLK file that builds a
table (`C;…;T…`) and then gives `O;E`, which makes the import a macro sheet, stops Excel with a system error (ID
02) instead of refusing the `O` record. A macro sheet cannot hold a table, and nothing checks for one already made.
The importer refuses `O;E` once the sheet holds an array or table.

## A SYLK formula naming a name defined later points at another name (Excel 1.00)

Seen in Excel 1.00, 1.03, 1.04 and 1.5 under MAME, December 2026 (`S Names` and `SN 1`–`SN 8` in the `Imports`
samples). A formula that uses a name before the `NN` record defining it makes Excel add the name, undefined, as typing
it would. The `NN` record then gives the name a new, larger record that holds its definition (`14.08` in 1.00,
`15.09` in 1.5): Excel moves the old record's list of formulas to the new one, points each formula on the list at the
new record (`14.0c` in 1.00, `15.0d` in 1.5) and frees the old record. During an import no formula is on a list yet
(above), so the formula keeps pointing at the freed record and no longer finds the name: it is #NAME?. After the
import the window's selection, eight bytes, takes the second half of that record, and the first half goes back to
free memory as a block of 8 bytes whose size lies in the word where a name record keeps its number. Save writes that
word into the formula (`47.0c` in 1.00), so its token holds the eighth name, whatever that is by the time the sheet is
saved. `C;Y2;X1;K0;ETwo*2` then `NN;NTwo;E2` came out
as `=Recorder*2` in Excel 1.00's `S Names`, `=Print_Titles*2` in 1.03's and 1.04's, `=NAME8*2` (a name past the end of
the table) when fewer than eight names follow, and `=Two*2`, still #NAME?, when Two is the eighth. A formula typed
after the `NN` record finds the name. Names used before their definition by another `NN` record are not affected
(`NN;NLater;ELaterTarget+1` then `NN;NLaterTarget;E5` works). Excel 1.5 imports and saves these files the same way
(`=NAME8*2` in `SN Min`), then stops responding when they are closed: closing walks the freed record's list, which the
selection has overwritten, as for `Name Lost Syntax` above. With the `NN` record first, Excel 1.5 closes the file
(`SN Min Def First`). Excel's
own exports write every `NN` record before the cells. The importer keeps the formula on its name, and the test lists
the cell as a known difference.

Excel 2.2 opens a sheet that holds `=NAME8*2` (`SN 3 1bad.slk saved`) but stops while saving it as BIFF2, before
the save reaches the disk; with that cell cleared it saves the sheet (docs/Testing.md).

## A WKS formula shows without a parenthesis it still calculates with (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`W Lost Parentheses` in tests/Data/Imports). Excel's WKS reader adds
the parentheses Lotus's formulas leave implicit by comparing each operator with the byte that made each of its
operands, through pointers into the tokens it is building ([Import](Import.md#wks-formulas)). Adding one parenthesis
moves the pointer for the next operand into the middle of a token, so a second one can be left out: Lotus's
`((A1+B1)*(C1+D1))^2` comes in as `=($A$1+$B$1)*($C$1+$D$1)^2`. The tokens are in the right order, so the cell still
shows 441, but the formula reads as 147 and gives 147 once edited. Rearranging a function's arguments leaves the
pointers stale too, which adds parentheses that do no harm (`=(PMT(A1,A2,A3))^2`, `CHOOSE(($A$1+1),10,20,30)`). The
importer keeps the same pointers, and so Excel's extra parentheses, but puts back any parenthesis the tokens need, so
the formula reads as it calculates: `=(($A$1+$B$1)*($C$1+$D$1))^2`. The test lists the cell as a known difference.

## A WKS formula with a NaN value formats every cell made after it (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`W Positive NaN`, `W C1 Sequence` in tests/Data/Imports). A FORMULA
record Excel cannot translate keeps the value Lotus saved with it, but a positive NaN gives no value: the cell is
made with only its format. From then on, every cell Excel makes takes that number format, unlocked: the cells the
table grows into, and the cells of records whose format byte is Lotus's default (`0xFF`), which keep the format a
new cell has. Cells made before keep theirs. The format outlasts the file: every WKS file imported afterwards in the
same session starts with it (`C2 Next File`, `C4 After Window`, `C6 After Fixed Window` came out in `0.00`
throughout), and a WINDOW1 record's sheet format does not end it. The importer gives the cells made after such a
record its format; it cannot know what an earlier import in Excel left.

## WKS records read memory past their end (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`W Formula Overrun`, `W Label Prefixes` in tests/Data/Imports). A
FORMULA record whose formula is longer than the record holds gives an error constant whose code is left over from
memory (`#ERR2` in the probe, a code that is no error), not the value Lotus saved. A LABEL record of six bytes, with
no prefix and no text, is read as text of 255 bytes, the length one less than the 0 it found, so the cell holds 255
bytes left over from memory. The importer keeps Lotus's value for the first and gives empty text for the second; the
tests list both cells as known differences.

## PAGE.SETUP's gridlines argument also sets the printer message (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Print Commands` PS01, PS08, PS11, PS15).

`PAGE.SETUP(header, footer, left, right, top, bottom, headings, gridlines)` takes its eighth argument for the Print
Gridlines box and also stores it, as the text `TRUE` or `FALSE` (`VRAI` or `FAUX` in the French 1.01,
`Page Setup Gridlines On` and `Off`), as the printer message, the set-up string Excel
sends a TTY printer (spec §14): `PAGE.SETUP(,,,,,,1,0)` turns gridlines off and saves the message `FALSE`. With the
eighth argument left out the message stays as it was. With a TTY printer chosen the eighth argument is the printer
message itself (`51.05` in 1.00, `TTY Setup`; docs/Calculation.md): with a Macintosh printer Excel takes the same
argument for the gridlines and still stores its text as the message. The runner does the same.

## A printer message's line or page ending swallows the next code (Excel 1.00 to 1.5)

Seen in Excel 1.00, 1.03 and 1.5 under MAME, December 2026 (`TTY Setup`).

In a TTY printer message, `&l` or `&p` makes the text after it the ending of each line or page, up to the next `&l`
or `&p` (docs/Display.md, "Printing to a TTY printer"). Excel reads that text by calling the same procedure again,
which stops at the next `&l` or `&p` and returns past it (`6d.05` in 1.00), so the second code is lost: the message
`&lZ&p]` makes every line end with `Z` and sends `]`, leaving pages ending with a form feed. The digits after `\h`
are read the same way, but the first is taken as its character less `0` before it is checked as a hex digit, so `\hb`
sends `2` (50) rather than 11. The printer does the same.

## VALU leaves out the minus sign (Excel 1.00)

Seen in Excel 1.00 under MAME, December 2026 (`Clip Suspend` in tests/Samples/Excel 1.00/Clipboard; the desk scrap
is tests/Data/Clipboard/Clip Scrap). When Excel writes copied cells to the Mac's clipboard, the unformatted values
(`VALU`) hold each number in General without its minus sign: −7 is `7` and −0.5 is `0.5`
([Clipboard](Clipboard.md#copied-cells)). Excel reads `VALU` first when it pastes, so a negative number copied
through the Mac's clipboard pastes back positive. Excel 1.5 writes the sign. `CopyToClipboard` writes it in every
release.

## Points in a French array constant are all column separators (Excel 1.01)

Seen in the French Excel 1.01 under MAME, December 2026 (`French Entry` in tests/Samples/Excel 1.01). The French 1.01
separates the columns of an array constant with a full stop (`STR#` 256 item 121, `[]{}.;`), which is also its
decimal point. Before it reads the elements, the compiler sizes the array by counting the separators between the
braces, and it counts every full stop, the decimal points among them. So `={1.2;3.4}` is entered as a 4-by-2 array
`={1.2.3.4;0.0}`: the numbers are read as written, 1.2 and 3.4, but the row is given four columns and the second row's
elements are left over from memory, 0 here; `={1.2.3;4.5.6}` became `={1.2.3.4.5;6.0.0}`. The formula's value, the
array's first element, is right. The library reads the array the text means: a number between braces takes at most
one point, and the next is a separator, so `{1.2;3.4}` is one column of 1.2 and 3.4 and `{1.2.3;4.5.6}` two columns
of 1.2 and 3, 4.5 and 6.

## A formula an import cannot compile deletes the undefined names earlier formulas call (Excel 1.00 to 1.04)

Seen in Excel 1.00, the French Excel 1.01, Excel 1.03 and Excel 1.04 under MAME, December 2026 (`Name Lost Syntax`
and `Name Kept Syntax` in the `Imports` folder of each release's samples; `Name Lost`, `Name Kept`, `Name Lost Reuse`
and `Text Arrays` in tests/Samples/Excel 1.01/Imports). A text file whose first line is `=FOO*2` and whose second is
`=FOO*`, which does not compile, is saved without the name FOO, and A1 calls a name past the end of the table. With
the two lines the other way round, FOO is kept, and so it is when `=FOO*` is typed after the import (`Name Kept Typed`,
1.00). Excel 1.5 does the same, saving A1 of `Name Lost Syntax` as `=NAME8*2`, and then stops responding when the
file is closed (below). SYLK files do the same in 1.00, 1.03 and 1.04 (`S Name Lost Syntax`, `S Name Kept
Syntax`): an `E` field that does not compile brings up "Can't read record" for its cell, which then takes its `K`
value, and an earlier cell's formula that calls FOO is saved calling a name past the end of the table.

Each name keeps a list of the formulas that use it. Excel adds a formula to its names' lists when it stores the
formula in a cell, except while it imports a file: the importers store formulas without adding them (`1d.02` in 1.00,
`1d.03` in 1.01, under a flag the import clears through `72.12` in 1.00, `72.13` in 1.01) and add every formula at the
end, when they calculate them (`72.03`). When the compiler (`11.00`) fails partway through a formula, it goes through
the tokens it has written and deletes each undefined name among them whose list is empty (`1d.04` in 1.00, `1d.05` in
1.01), which is meant for names that formula has just added. During an import every list is empty, so the formula
also deletes undefined names that earlier formulas in the file call, and those formulas keep pointing at the freed
memory. Save numbers the names by writing each one's position into its record (`47.0b`) and writes, for each name
token, the number in the record the token points at (`47.0c`). A formula whose name was deleted therefore gets the two
bytes that memory holds when Excel saves: a number past the end of the table, or the number of a name made later in
the same memory. In `Name Lost Reuse`, `=GROWTH({0,1,2})` deletes GROWTH, the `=LINEST(2)` after it adds LINEST where
GROWTH was, and `=GROWTH(1)` above them is saved as `=LINEST(1)`. Where the memory holds a text cell's text, the pass
at the end of the import writes three bytes of a formula list into that text.

The pass at the end of the import also puts the formula on the list kept in the freed record, and closing the document
then walks that list. Closing frees each cell (`10.04` and `47.0f` in 1.00, `13.04` and `47.12` in 1.5), and before it
frees a formula it takes each of its name tokens off its name's list (`1d.04` in 1.00, `1c.05` in 1.5), following the
list from the name's record until it reaches the token or a link of 0 (`1d.0c` in 1.00, `1c.0d` in 1.5). In Excel 1.00
to 1.04 the text cell made for the refused line `=FOO*` takes part of FOO's freed memory first. That leaves a free block
of 10 bytes, whose size lies in the word where a name record keeps its number, so A1 is saved as `=NAME10*2`, and the
walk finds A1's token at the head of the list. Excel 1.5 stores that text cell elsewhere. After the import, the new
window's selection, eight bytes (`17.16` in 1.00, `0f.1c` in 1.5), takes the second half of FOO's freed record, so the
list's first link becomes the selection's count, 1, and the first half is a free block of 8 bytes, which A1 is saved
with (`=NAME8*2`). From a link of 1 the walk reads memory that holds no list, at addresses `0x10`, `0x401` and
`0x40214`. Excel 1.04's SYLK case (below) takes the same path and finds 0 at `0x40214`, which ends the walk. In Excel
1.5 that address holds other data, and the walk reaches `0xFFFFF` and `0xFA001`, which read as links to each other,
and repeats them without end. The procedures are the same in 1.04 and 1.5, and only the memory the walk passes through
differs (on the harness's 4 MB Mac Plus). With a third line `=BAR`, BAR's record takes FOO's freed memory: A1 is saved
as `=BAR*2`, and Excel 1.5 closes the file (`Name Lost Bar`). Excel 1.5's saves of these files were made with the
files kept open.

The French 1.01 reads English function names as undefined names and cannot compile an array constant written with
commas (it separates columns with a full stop), so many formulas in `Text Arrays` fail after a name:
`=GROWTH({1,2,4},…)` in row 127, six calls of LINEST with an array constant in rows 150 to 161, `=LOGEST({1,-2,3})` in
row 154, `=TREND(Y1:Y5,Z1:Z5,{8,"a"})` in row 163 and `=GROWTH({0,1,2})` in row 164. Each deletes its name, and a later
formula that calls the name adds it again. The last call of LINEST, `=LINEST({5})` in row 165, compiles, so LINEST is
saved; the last calls of LOGEST, TREND and GROWTH fail, so those three names are lost. The formulas that called a
deleted copy of a name hold numbers left over from memory, and the text cells A131, A152 and A164 hold three bytes of
a formula list, different on each run, so the import tests leave this file's names and cells unchecked. The library
keeps the names and calls them, as it does every other undefined name.

Excel 2.2 stops saving the imported sheet as BIFF2, as it does on `=NAME8*2` above, and saves it once the 77 cells
that call those names are cleared.

## AFFICHER.PRESSE-PAPIERS reads as a subtraction (Excel 1.01)

Seen in the French Excel 1.01 under MAME, December 2026 (`French Hyphen` and `French Hyphen Sheet` in
tests/Samples/Excel 1.01). SHOW.CLIPBOARD's French name, `AFFICHER.PRESSE-PAPIERS` (`STR#` 258), is the only function
name with a hyphen, and the compiler ends a name at a hyphen as at any other operator. So the text Excel shows for the
command, `=AFFICHER.PRESSE-PAPIERS()`, reads back as the name `AFFICHER.PRESSE` minus a call to a name `PAPIERS`,
in capitals, in small letters and with spaces round the hyphen alike: the command cannot be entered by name. The library
reads the text as Excel does, so a macro's FORMULA enters what Excel's would.

## A SYLK currency format scales by a thousand on a System with a space before its symbol (Excel 1.5)

Seen in Excel 1.5 under MAME, December 2026 (`Intl Currency` in tests/Samples/Excel 1.5), on a System whose currency
symbol is ` F` after the amount and whose thousands separator is a space. A SYLK file's `F$2` format makes Excel build
the format text `0,00 F` in the System's characters and compile it; Excel 1.5 reads a thousands separator after the
digits as scaling by a thousand, and the space before the symbol is one, so the format is `0,00F` scaled: 1234.5 shows
`1,23F` and 5 in `F$0` shows `0F`. The library builds the format with the space a literal, `0,00 F`, as Excel 1.01
does.

## A table that has lost its input hangs the conversion (Excel 2.2)

Seen in Excel 2.2 under MAME, December 2026 (`Table Deleted Input` in tests/Samples/Excel 1.00). Excel 1.00 keeps a
table whose row input cell was deleted, and shows it as `{=TABLE(#REF!,$X$5)}` (spec §12.6). Excel 2.2 opening the
sheet stops at "Convert: 100%" and does not return. With the table's four cells cleared, it converts the sheet and
saves it. The library's exports keep the table and mark its row input deleted ([Export](Export.md)).
