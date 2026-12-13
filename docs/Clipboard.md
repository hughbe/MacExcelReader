# How Excel 1.x uses the clipboard

Excel keeps what Copy, Cut and Copy Chart take in a clipboard of its own, and writes it to the Mac's clipboard (the
Scrap Manager's desk scrap) only when another program may need it. Paste reads the desk scrap back when the
clipboard is not Excel's own. This describes both, from Excel 1.00's code and from experiments in Excel 1.00 and
1.5 under MAME. `ExcelDocument.CopyToClipboard` makes what Excel writes for copied cells, `ExcelDocument.Paste`
pastes the desk scrap as Excel does, and `ExcelClipboardData` reads and writes the desk scrap. It uses the spec's
conventions and cites code as [SYLK](Sylk.md) does, with Excel 1.5's procedures where they differ.

The experiments are `Clip Suspend` (`Clip Source saved`, `Clip Paste saved`), `Clip Shape` (`Clip Shapes Pasted`)
and `Clip Shown` (`Clip Shown Pasted`) in `tests/Samples/Excel 1.00/Clipboard` and `Excel 1.5/Clipboard`. Each runs
a copy macro after Driver, has the harness send Excel a suspend event, which makes Excel write its clipboard,
records the desk scrap from memory (`tests/Data/Clipboard`), then runs a paste macro and saves what it pasted
(`excel-test run --then c --then suspend --then p`, [Testing](Testing.md)).

## Excel's clipboard

Excel's clipboard is in one of seven states (global `g2c26` in 1.00, `g2ff8` in 1.5), set by `68.06`:

| State | Holds | Set by |
|---:|---|---|
| 0 | Nothing | Start-up; cancelling a copy (`1a.10`); "Continue without Clipboard" in the out-of-memory dialog (`0a.0f`) |
| 1 | Text copied or cut in the formula bar, in TextEdit's scrap | Copy or Cut while editing (`1c.05`) |
| 2 | Cells copied or cut: their window, their one area, and whether they were cut | COPY, CUT (`4e.01`); a paste of copied cells again (`3e.04`) |
| 3 | A chart copied with Copy | Copy on a chart (`5a.12`) |
| 4 | A QuickDraw picture | COPY.PICTURE of cells (`3e.0b`); COPY.CHART and Copy Chart (`5a.0c`) |
| 5 | Nothing of Excel's: whatever the desk scrap holds | Start-up when the desk scrap has `TEXT`, `VALU` or `PICT` (`04.0a`); every conversion; a desk accessory's Undo, Cut or Copy (`0c.0e`, `0c.10`); a resume after another program changed the desk scrap (`00.01`) |
| 6 | Nothing, while a copy is being taken | `4e.01`, `1c.05` |

Taking a clipboard of its own over the desk scrap's (leaving state 5), Excel empties the desk scrap (ZeroScrap), at
once when Undo is off, otherwise when the Undo record holding the old clipboard is dropped (`0e.09`). Leaving
state 1 empties TextEdit's scrap; leaving state 4 disposes of the picture.

### Conversion

Excel writes its clipboard to the desk scrap ("converts" it, `6b.00`) only on these occasions, never on Copy itself:

* **Suspend.** An app4Evt suspend event (message `0x01000002`) with the convertClipboard bit converts, without the
  large-clipboard dialog (below); the experiments convert this way. On the resume, a desk scrap another program
  changed cancels a copy of cells and gives state 5.
* **Paste in a desk accessory** (`0c.12`): Paste while a desk accessory is in front converts, then passes the paste
  on. Opening a desk accessory does not convert.
* **Closing the copied cells' window** (`17.03`), when Excel's clipboard holds cells. Closing it from a macro with
  CLOSE does not convert, in Excel 1.00 or 1.5 (the experiment before `Clip Suspend`, which then copied after
  Driver and converted by a suspend). If conversion fails (Cancel in the large-clipboard dialog, or out of memory), the window stays open.
* **Quit** (`0c.01`), after every document has closed; a failure cancels the quit.

Conversion empties the desk scrap (unless the state is 5), writes what the state holds, and gives state 5, so
Excel's own clipboard is gone and a later Paste reads the desk scrap back:

| State | Written |
|---:|---|
| 0, 6 | Nothing: an empty desk scrap |
| 1 | `TEXT`: TextEdit's scrap as Copy left it |
| 2 | `TEXT`, `VALU` and, from Excel 1.5, `LINK`, of the copied cells (below); the copy is cancelled first, so the marquee goes |
| 3 | Nothing: a chart copied with Copy never reaches another program. Copy Chart does |
| 4 | `PICT`: the picture ([Display](Display.md#printing-a-chart) describes the chart's), and from Excel 1.5 `LINK` |
| 5 | Nothing: the desk scrap is left as it is |

Data over 1,024 bytes is written after UnloadScrap (`6b.04`), so the Scrap Manager keeps it in its file on disk.

## Copied cells

Excel writes the copied area's cells row by row, every cell of the area, empty ones included (`6b.02`):

* a tab (`09`) between the cells of a row and a carriage return (`0D`) after every row, the last included;
* each cell's text as it is, with no quotes: quotes, commas, tabs and returns in a text cell go in unchanged, so a
  text cell holding a tab or return splits when pasted back (`a<tab>b` in 1.5's `Clip Source saved`);
* nothing for an empty cell.

`TEXT` holds each cell as Excel displays it in its column, as Save As Text writes it ([Text](Text.md), "Cells"):
a number in its number format and cut to the column as the screen shows it (`3.00`, `13%`, `1/2/84`, `($0.50)`,
`1,235`, `1.2346E+16` in a column of the standard width), text whole, TRUE, FALSE and errors by name, a formula
its value the same way. `VALU`, which only Excel reads, holds each number in General with room for 21 characters
(`6b.03`), as SYLK writes numbers ([SYLK](Sylk.md), "Cells"): `0.13` for 13%, `29221` for 1/2/84,
`12345678901234000`, `100000000000000000000`; every other cell as in `TEXT`. Excel 1.00 leaves out a negative
number's minus sign there, so −7 is `7` ([Excel bugs](ExcelBugs.md#valu-leaves-out-the-minus-sign-excel-100)); Excel
1.5 writes it (`-7`, `-0.5`). The library writes it in every release.

With the window showing formulas, Excel writes only `TEXT`, each cell as the window then shows it (`Clip Shown`): a
formula's text (`=1/3`, `="a"&CHAR(9)&"b"`), a number in General (`29221` for 1/2/84 in 1.00, its date `1/2/1984`
in 1.5, as Save As Text writes it), and text, logical values and errors as they are.

Excel 1.5's `LINK` names the copied cells for other programs' Paste Link: `Excel!`, the document's name as its
window title shows it, with its folder or disk (`Test:Clip Source saved`), `!`, and the area in R1C1 style
(`Excel!Test:Clip Source saved!R1C1:R8C3`), with no length byte or terminator. Excel builds it at each Copy (`6f.08`
in 1.5) and writes it after `TEXT` and `VALU`, with formulas shown too.

**Large clipboard.** Converting more than 50 cells other than on a suspend brings up "Saving large clipboard"
(`6b.01`), with the check boxes Save Formatted Values (`TEXT`) and Save Unformatted Values (`VALU`), OK and Cancel.
Both start ticked up to 100 cells and clear past it. Cancel fails the conversion; OK with both clear writes nothing
and succeeds. In Excel 1.5, ticking only Save Unformatted Values writes the values as `TEXT` instead of `VALU`.

## Pasting

PASTE and Edit > Paste (`3e.03`) paste Excel's own clipboard when it holds copied cells ([Calculation](Calculation.md));
in states 1 and 5 they paste text (`6b.06`), and in the others Paste is disabled. A protected document refuses.
A picture cannot be pasted into a sheet.

**Source.** In state 5 Excel reads the desk scrap's `VALU`, or `TEXT` when there is no `VALU`; with neither the paste
does nothing. So cells copied from Excel into Excel through the desk scrap paste as their unformatted values: 3.00
is 3, 13% is 0.13, $5 is 5 (`Clip Paste saved`).

**Splitting** (`6b.0b`). A tab ends a field and a carriage return ends the field and the row; nothing else is
special: a line feed is part of the field (`e<LF>f` pastes as one cell in 1.5), and so is a NUL. A last return or tab
adds nothing; two returns give an empty row; empty fields between tabs count. The text has as many rows as returns
that start another field, plus one, and as many columns as the most fields in a row.

**Shape** (`3e.0d`). A selection one row high takes the text's rows, and one column wide takes its columns, so a
single cell takes the text's shape. Any other selection, or one so grown that does not match the text, brings up
the alert "Selection size doesn't match clipboard"; OK pastes into the selection as it is, Cancel pastes nothing.
PASTE in a macro pastes without asking (`Clip Shape`: A1:C3 takes the text's first three rows and columns, M1:N1
the text's rows and its first two columns, K1:K8 the 8 × 3 text in 1.00 and the 9 × 3 text's first 8 rows in 1.5).
A paste whose text would run off the sheet is refused, PASTE giving an error and nothing pasted (at A16380), and so
is a selection of more than one area (P1:R1 and P20:R20).

**Filling** (`6b.07`). Each field goes into the next cell; fields past the selection's last column and rows past its
last row are dropped. An empty field, and every cell of the selection the text does not reach, is cleared, keeping
its format (`24.09`). Then Excel recalculates.

**Each field** (`6b.09`, `6b.0a`). A field of two characters or more that starts and ends with `"` loses those two
quotes and no others (`"q"` is `q`; `"q` stays `"q`). It is then read as typing reads it, through typed entry
(`21.05`, [Calculation](Calculation.md), "FORMULA"): `=` and more is a formula, compiled in its new cell (`=1+2` is
a formula); numbers, dates, TRUE, FALSE and errors are read; text that is none of these is cut to 255 characters,
leading spaces kept. A date or time takes the format of the form it was typed in only in a General cell: `1/2/84`
pasted into a cell formatted `0.00` shows 29221.00 (`Clip Shape`, `1d.02`), as FORMULA enters it. A formula naming a
function Excel does not have is a call to a name, added undefined as a name typed in a formula is, so its value is
#NAME? (`Clip Shown` in 1.00, which has no CHAR function). A formula the compiler refuses is text.

These differ from Open's text reader ([Import](Import.md#2-text)): a line feed does not end a line, quotes come off
only at both ends of one field and are never undoubled, there is no 1,024-character field limit, and cells the text
does not reach are cleared.

**Into the formula bar** (`1c.06`, `68.09`). While editing, Paste takes state 1's text as it is, and state 5's
`TEXT` (or `VALU` when there is none) with every tab and return made a space. The bar's text after the paste may be
255 characters, or 1,024 when it starts with `=`; a longer paste brings up an alert and pastes nothing (`1c.04`).

**Into a chart** (`5b.0a`). Copied cells add series, and a chart copied with Copy pastes its formats; text from the
desk scrap cannot be pasted into a chart.

## Excel 1.5

The code is the same, renumbered (conversion `72.00`, cells `72.01`–`72.03`, paste `72.06`–`72.0b`), with the
changes above: `LINK`, the minus sign in `VALU`, and unformatted values alone written as `TEXT`.

## Open questions

* Whether formulas shown is read from the copied cells' window or the front window, when another window is in
  front at conversion **(unknown)**: the experiments convert with the copied cells' window in front.
