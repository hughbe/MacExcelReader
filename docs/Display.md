# How Excel 1.x displays a sheet

The [format specification](Spec.md) describes what a file holds. This describes how Excel shows it on screen: how a
value is turned into text in its number format, how that text is fitted into its cell and row, and how the window
round the cells is drawn, how a sheet is split into printed pages and drawn in Print Preview, and how a chart's automatic axis scales are worked out. It uses the spec's conventions and cites code the same way (`segment.procedure`, spec
Background), and `ExcelValueFormatter`, `ExcelRenderer`, `ExcelPrintPreview` and `ChartScale.SetAutomaticValues` follow it.

Drawing also follows the Macintosh's own code: the Mac Plus ROM (checksum `4D1F8172`) that the screens
were captured under, cited by ROM offset, with Apple's 1985 QuickDraw source (`DrawText.a`, `Stretch.a`), and
the scroll bar definition (`CDEF` 1) in the System file on Excel 1.00's Data disk.

## Formatting values

A number format's tokens are described in spec §7. Excel's TEXT function, given each sample format and a range of
values, shows how a format shows a number (`TEXT Formats 1`, `TEXT Formats 2`, `TEXT Date Limits` in Excel 1.00;
`TEXT Formats 1.5`):

* From 1.01 the decimal point, thousands separator, currency symbol and month and day names are the System's
  (calculation spec, "The System's settings"): `#,##0.00` shows 1234.5 as `1.234,50` on a System with a decimal comma.
* The section follows the sign, but a value that rounds to zero in its section's decimals uses the zero
  section: 0.001234 in `0.0" N";0.0" S";0` shows `0`.
* A single-section format shows a negative number as `-` and the format of its magnitude, dates included:
  -1234.567 in `m/d/yy` is `-5/19/07`.
* Dates and times round to the second (13:36:28.8 shows `13:36:29`). Excel converts the serial to seconds since
  1904 with the Macintosh's date routines, so the last date it shows is 6 February 2040 (serial 49710.27); TEXT
  gives #VALUE! after that.
* Strings and literals show without their quotes, and digits fill the placeholders around literals:
  1234.5 in `00-00-000` is `00-01-235`.

Excel 1.00's display routine (`19.0d`, native code) works through the section's tokens one by one, in the order
they are stored, which gives the rest. It keeps the number as a string of decimal digits with a count of how
many come before the decimal point (negative when zeros follow the point first), and a count of the integer
placeholders still to come, which starts at the header's `a`.

* A negative number shown by the positive section starts with `-`, before any token, so even an empty format
  shows `-` (`TEXT(-1,"")`).
* Number header `03`: the value goes through Excel's decimal conversion (at most 14 significant digits, a tie at
  the 14th rounding down), `c − b` is added to its decimal exponent (two per `%`, minus three per trailing
  comma), and those decimal digits are rounded half up to the positions there are: 1.005 in `0.00` is `1.01` and
  12345678901234.5 in `0.0` is `12345678901234.0`, since the conversion has already rounded it (`TEXT Digits`).
* Scientific header `1C`: the digits are rounded to `a + b` and their trailing zeros dropped; the exponent is the
  decimal exponent minus `a`, and `a` digits come before the point. Percent signs do not move the point here:
  29220.75 in `0E-0000.0%` is `3E00004.0%`.
* Integer digit runs (`04`, `06`) before any `.`: while there are more placeholders to come than digits before
  the point, each placeholder shows `0` for `06` and nothing for `04`. The run that reaches the digits shows all
  of them that the placeholders after it cannot hold, so digits that do not fit go there, and a placeholder with
  no digit left shows `0`. Once `07` has been met, a comma follows every digit or `0` that leaves a multiple of
  three placeholders to come.
* `05`: integer digits that no run has shown come out first (`.000` shows 10000000000 as `10000000000.000`),
  then `.`. A second `05` only prints another `.`: the decimal places carry on across it.
* Decimal digit runs (after a `05`): leading zeros first, even for `04`, then the digits that are left, then
  `0`s for the rest of the run for `06` only. Each run pads on its own, so `#.##0.000,0` shows -0.5 as
  `-.50.000,0` and `0.0.0` shows 0 as `0.0.0`.
* Exponent `1D`/`1E`: `+` (for `1D`) or `-`, then the exponent's digits take the place of the number's, as an
  integer with the token's width (the placeholders after the `E`) as its placeholders, and the comma flag off.
  So they spread over the runs after the `E` like integer digits, and a `.` after them prints and starts decimal
  runs that have no digits left: 1234.5678 in `0E+00 0` is `1E+00 3`, in `0E+00.0` `1E+003.0`, and 1.5E+123 in
  `0E+00000` is `2E+00123`.
* `22` writes `$`; `0A` repeats its character to fill what the column has left; `01` inside a section gets
  General with the width the rest of the section leaves.
* Date and time tokens go to `09.1a`, through the date conversion of `09.1b`, which fails past 2^32 − 1 seconds.
  `mmm` and `ddd` are the first three letters of the name. The 12-hour hours `1F` and `20` show 0 as 12; `13`
  and `14` are 24-hour even in a section with AM/PM, since the compiler makes only the hour just before an AM/PM
  12-hour (spec §7): `h:mm h:mm A/P` shows 1 as `0:00 12:00 A`.

Checked against TEXT in Excel 1.00 for 1,042 random formats: all agree except five whose exponent count Excel's
compiler misplaced (spec §7), where the count byte holds a value left over from memory.

A cell whose formatted text is wider than its column shows as many `#` as fit instead (`19.0e`). Drawing cells,
below, gives the widths in pixels.

Excel tests whether a format shows a date in two places. `07.18` looks for a day, month or year token (`0B`–`12`,
`19`, `1A`) in the positive section; times alone do not count. Its caller `34.04` counts the built-in formats
10–18, the time-only ones included, and any other format `07.18` accepts.

TEXT will not take `General` or a fill (`*-0`), and gives #VALUE! for text longer than 255 characters (1E+300 in `0`). General (`19.0c`) fits the number into the characters the column
has room for, W, not counting a minus sign (Drawing cells, below, gives W in pixels, and what happens to a negative
number that rounds to nothing):

* It is written with an exponent when it has more integer digits than W, or when it is below 1E-3 and its digits
  do not fit, but not in a column narrower than 5 characters for numbers from 1E-3 to below 1E+4.
* Written out, it is rounded half up to W digits, less one for a point and one more for a leading `0.`.
* With an exponent, the mantissa has 1 digit up to W = 6 and W − 6 digits beyond that (one more when the
  exponent has two digits), and the exponent at least two digits: `1E+06`, `1.23E-05`.

Turning a number into text (`=""&A1`, in 1.00 and 1.5 alike, `General As Text`) is General with W = 20: 14
significant digits, written out in full from 1E-18 to below 1E+20 (`0.00000000015`, `99900000000000000000`)
and with an exponent outside that (`1E+20`, `1.2345678901234E+20`).

## Drawing cells

Nothing in the file says how a cell looks on screen; Excel works it out from the value, the cell's format,
alignment and style, the column widths and the sheet's standard font each time it draws a row. This section
gives those rules, so that a reader can show a sheet as Excel 1.00 did. They come from Excel 1.00's drawing
code, segment `19` (native 68000 code), and were checked against what Excel 1.00 showed for test sheets of
General numbers in 13 column widths in plain, bold and italic, and of text, fills, alignments and neighbours
([Testing](Testing.md)).

A number whose format index is past the document's formats (spec §7) is drawn blank: the cell keeps its value,
but Excel shows nothing for it (`Format Missing`, `Format Missing 63`).

**Coordinates.** Columns sit side by side from the left edge of column A, each as wide as its width in the
state block (spec §6, `0x042`); a hidden column (width 0) takes no room and nothing in it is drawn. A column of width
*w* whose left edge is *L* covers pixels *L* to *L* + *w* − 1, the last being its right gridline. Text is
clipped so that it never covers that gridline. Its clip takes in the row's own gridline, though (`19.08` builds it
from the cell's rectangle less 1 on the right only): only a size the 64K ROM scales has glyphs that reach that row
(below).

**Font.** Everything is measured with the sheet's standard font and size (`0x244`, `0x246`), Geneva 10 in every
sample, with QuickDraw's `TextWidth`. `09.1c` caches its metrics (`0x248`–`0x254`). Bold, which QuickDraw draws by
smearing each character a pixel to the right, makes every character a pixel wider: the bold `0` is 8 pixels in
Geneva 10, the plain one 7. Italic text is given half the font's ascent (`0x248`, 5 in Geneva 10) of extra room
for its slant. The widths are the advance widths in the font's `FONT` resource; the System file on Excel 1.00's
Data disk has bitmaps of Chicago 12, New York 10, 12, 20 and 24, Geneva 9, 10, 12, 14, 18, 20 and 24, and
Monaco 9.

Excel also allows any other size. The Font Manager draws one the System has no bitmap for (`RealFont` false) from
another bitmap of the family, looking first for twice the size (below 64), then half of it (when it is even), then
the sizes above it up to 127, then those below it (`FMSwapFont`, ROM `0xED24`–`0xEE7C`): Geneva 11 from Geneva 12,
Geneva 7 from Geneva 14, Geneva 16 from Geneva 18, Geneva 28 from Geneva 14, Monaco 12 from Monaco 9. It returns
the scale as numer ÷ denom with denom 256 and numer
`FixRatio`(size, bitmap size) shifted right 8 bits, so not exactly size ÷ bitmap size: Geneva 11 is 234/256 of
Geneva 12, not 11/12 (`FMSwapFont` in the Mac Plus ROM, at ROM offset `0xED7C`; `FixRatio`, at `0x1593A`, rounds
down). The widths stay the bitmap's whole pixels, a pixel more each for bold, and `TextWidth` adds them up before
it scales the total and rounds down (ROM `0x8CE8`): `1E+04`, 38 pixels in Geneva 12, is 34 in Geneva 11, and a `0`
on its own is 7 (8 × 234/256 = 7.3). The ascent, descent and leading scale to the nearest pixel (`GetFontInfo`;
Geneva 11: 11, 3 and 1). Excel 1.00's `09.1c` adds a pixel to both cached digit widths when `RealFont` is false,
and on screen a `#` counts as 9 pixels too. So a Geneva 11 digit counts as 8 pixels and a `#` as 9, while text is
checked against the room at its plain width: `TRUE` (28 pixels) fits a 29-pixel room. Excel 1.03 instead keeps a
flag for a scaled size, and uses it both to widen those divisors and to add a pixel per character to the width it
checks (below).

**Releases.** In a size the System has a bitmap for, Excel 1.03 and 1.5 draw cells exactly as 1.00 does:
every test sheet in Geneva 10 came out the same, pixel for pixel. In a size with no bitmap, Excel 1.5 still
matches 1.00 cell for cell, while Excel 1.03 does not: when it checks whether text fits, it adds a pixel per
character on top of the scaled width. In Geneva 11, `TRUE` (28 pixels) needs 32 pixels of room in 1.03 and 28 in
1.00 and 1.5, and `1E+04` (34) needs 39. The bold column and row headings of a scaled size depend on the System
rather than on Excel: Excel 1.00 draws them with heavier letters under the System on its own Data disk than under
a later System, where it matches 1.03 and 1.5 pixel for pixel. The cells look the same under both. `FMSwapFont`
takes the extra width a style adds from the family's `FOND` resource when there is one and the Font Manager's
flags allow it, scaled to the size (ROM `0xE7A8`–`0xE7CE` and `0xEA36`–`0xEA82`), and otherwise adds a whole pixel
for bold. The Data disk's System has no `FOND` resources, while System 3.2 (on Excel 1.04's disk) has five, and
its Geneva `FOND` gives bold an extra width of 0 (the style table at offset 28 is all zeros, flags 0), so under it a
scaled bold Geneva gets no extra pixel. Times and Helvetica's `FOND`s do have extra widths (Times bold 341/4096
of the size). `excel-test files` lists and copies out a disk's files to look at them.

**A family the System lacks.** A sheet can carry a standard font the System has no fonts of, saved under another
System. Excel 1.00 works the font's metrics out again when it opens the sheet (`09.1c`), and the Font Manager gives it
the application font, Geneva, at the same size; `RealFont` is false for the family, so Excel adds its pixel to the
cached digit widths and to a `#` as for a scaled size. A Times 12 sheet opened under the Data disk's System caches a `0`
of 9 pixels, Geneva 12's 8 and one, a row of 16 and an ascent of 12, and draws its cells in Geneva 12 (`Render Times
12`, `Render Times 9`, `Render Courier 10`). Under another System the library measures with that System's fonts
(`ExcelDocument.Fonts`), each family it has exactly.

**Rows.** Every row has the same height, the font's ascent + descent + 1 (`09.1c`; 13 in Geneva 10, 15 in Geneva
11), and its bottom pixel is its gridline. `09.1c` sets a floor of (the screen's width + 2) ÷ 64 pixels, 8 on the
Mac Plus, which Geneva 5 reaches: its ascent 5 and descent 1 would make 7, and Excel 1.00 draws its rows 8 high
(`Font Geneva 5`).
Text sits on a baseline one ascent below the row's top: in Geneva 10 capitals cover pixel rows 3–10 of 13 and
descenders reach row 12.

**The room.** A cell's value has its column's width less 2 pixels each side, and less the italic allowance for
an italic cell, to fit in (`19.0a`): 71 pixels in a default 75-pixel column.

**Numbers** (`19.0d`, `19.0e`):

* General gets *W* = (room − the width of `-` for a negative number) ÷ the width of `0` characters, rounded
  down, and is written as spec §7 describes. The width of `0` is a global that `09.1c` sets from the standard
  font each time a sheet window is redrawn (`09.0e`); a bold cell is laid out with the bold one, which `19.0e`
  puts back afterwards for a number but not for TRUE, FALSE or an error. So after a bold TRUE, FALSE or error,
  whatever its alignment, every General number drawn later in the same redraw divides by the bold width (8 in
  Geneva 10, not 7) and may show a digit fewer. Excel draws a window's cells a row at a time, left to right,
  including the nearest cell beyond each edge only where its text runs into view; text is laid out without the
  global, so bold text does not do this (`Render Random` samples; see Excel bugs). The French Excel
  1.01 fixed this: its `19.0e` ends that path by putting the plain width back too (`bra $15FC`, where 1.00's
  branches past the restore), as 1.03's `17.0e` does, and `Render Random 02` and `08` match the screens of 1.01,
  1.03, 1.04, 1.06 and 1.5 without the carry-over. A negative number that rounds to nothing there loses its sign: Excel
  writes the `-`, finds the digits gone and writes `0` over it. So −123 shows as `0` in a 12- or 15-pixel column
  (*W* = 0), where 123 shows as nothing (see Excel bugs), and a tiny negative number such as −0.0000478 shows as
  `0` with room for no digits at all, never in scientific form.
* Any other format fits the room as spec §7 describes, in pixels: General inside a section gets (room − the width of
  the rest of the text) ÷ the width of `0` characters, and a fill (`*`) repeats its character
  (room − 1 − the width of the rest) ÷ its width times, rounded down, to at most 255 characters in all. A value
  with a fill fills the room whatever the cell's alignment (`19.08`): the text up to the end of the fill is drawn
  from *L* + 2, left aligned, and the rest right aligned against the room's right, ending at *R* − 2 without the
  italic allowance and not clipped to the cell, so an italic one slants over the gridline. When nothing comes
  before the rest (the fill first, repeated no times), the text is drawn whole in the cell's alignment instead:
  `60880` in `* 0` in a 59-pixel column gets 6 spaces, drawn from *L* + 2, and the digits end at *R* − 2
  (`Render Random` 01, 08, 11, 14 and 15).
* If the text is then wider than the room, the cell shows as many `#` as fit, room ÷ the width of `#` (9 in
  Geneva 10, 10 bold), centred whatever the cell's alignment. A 71-pixel room holds 7.

TRUE, FALSE and errors are fitted the same way: `TRUE` (26 pixels in Geneva 10) shows in a 30-pixel column, and
`FALSE` and `#DIV/0!` become `##`. Text is never turned into `#`.

**Alignment** (`19.0b`). General aligns text left, numbers right, and TRUE, FALSE and errors centre (`19.0e`).
With *L* and *R* = *L* + *w* the cell's edges and *t* the text's width (with the italic allowance):

| Alignment | Text starts at |
|---|---|
| Left | *L* + 2 |
| Right | *R* − 2 − *t* |
| Centre | (*L* + *R* − *t*) ÷ 2, rounded down |

**Text running into the next cells** (`19.07`, with `19.04` and `19.05` finding where to stop). Text wider than
its cell carries on over its neighbours, to the right for left-aligned and General text, to the left for
right-aligned text and both ways for centred text, as long as each neighbour is blank. A cell with any value
stops it, even empty text (`=""` or an empty constant) or a number; a blank cell that is only formatted, in any
alignment including Fill, does not. Hidden columns let it through, even when they hold a value. The text is cut off at the first cell with a
value, and at the left edge of column A. Numbers, TRUE, FALSE and errors never run on.

**Fills** (`19.0b`). A Fill-aligned cell repeats its text, formatted as for display when it is a number, across
a run: the cell itself and the blank Fill-aligned cells after it (hidden columns included). The text starts at
*L* + 2 and is repeated (run width − 2 − the italic allowance) ÷ *t* times, rounded down: `ab` (11 pixels) 20
times over three 75-pixel columns, `1.50` (24 pixels) 3 times in one, `628` (21 pixels) twice in 44 pixels. Text longer than that is drawn once and
cut off at the run's end. A fill never runs into a blank cell that is not Fill aligned.

**Clearing under text.** Before drawing a cell's text Excel clears the stretch of the row the text covers within
its clip, down to the row's gridline, so text running into its neighbours covers the gridlines between
them. It clears no further: centred text from a cell off the window's right that runs left into a blank cell does
not wipe out text another cell ran into the same blank cell (`Render Random 11`).

**Italic and bold.** QuickDraw slants italic text by moving each row of a glyph right by half its distance from
the bottom row of the font's rectangle (ascent + descent), rounded down: in Geneva 10 the row just above the
baseline moves 1 pixel and the top of a capital 4; in Geneva 12, with a descent of 3, 2 and 5. The Mac II's `DrText`
(below, "On the Mac II") starts italic text half the descent, rounded down, further left, so each row moves that much
less and the descent's rows lean left of the pen: in Geneva 10 the row above the baseline stays put and the top of a
capital moves 3 pixels, in New York 24, with a descent of 5, every row 2 pixels less (the `Render Italic` samples,
Geneva 10, 12 and 24 and New York 12, 18 and 24, plain, bold and running on, captured on the Mac II at 256 colours).
Bold ORs each glyph with itself a pixel to the right.

**A size with no bitmap** is drawn at the bitmap's size and stretched, by QuickDraw's `DrText` and `StretchBits`
(the Mac Plus ROM's, which match `DrawText.a` and `Stretch.a` in Apple's 1985 QuickDraw source). With *x* and *y*
the pen, *u* the text's width at the bitmap's size (bold included) and *n*/256 the scale:

1. `DrText` draws the text at the bitmap's size, from the pen, into a buffer: the source rectangle runs from *x* to
   *x* + *u* + 32 (slop for bold and italic, in the srcOr to srcBic modes) and from *y* − the bitmap's ascent down
   the height of its font rectangle. Bold and italic are applied in the buffer as for a real size.
2. `MapRect` maps the rectangle to the scaled size: each edge's distance from the pen times *n*/256, rounded to the
   nearest pixel away from the pen.
3. `StretchBits` copies the buffer into the mapped rectangle. Down the rows, an error term starts at minus half the
   source height; each source row read adds the destination height, rows are ORed together while it stays at or
   below 0, and a destination row is written, and repeated while subtracting the source height leaves it at or
   above 0. Across, the fraction *f* = `FixRatio`(smaller width, larger width) steps a 16-bit error term that
   starts at *f* ÷ 2: shrinking, source column *i* goes to destination column ⌊(*f* ÷ 2 + *i* × *f*) ÷ 65536⌋,
   columns falling together ORed; enlarging, destination column *i* takes that source column. For exact ratios
   `StretchBits` has faster routines: ½, ¼ and ¾ give the same columns, 2, 3, 4, 6, 8, 16 and multiples of 8 repeat
   each source column, and 1.5 gives each 4 source columns 1, 2, 1 and 2 destination columns.
4. The pen moves *u* × *n* ÷ 256, rounded down: the scaled `TextWidth`.

Pixels kerned left of the pen are not copied. These rules reproduce Excel 1.00's Geneva 11 pixel for pixel. They
are the Mac Plus ROM's, which the screens were captured under.

**On the 64K ROM** of the 512K Mac, which Excel 1.00 also ran on, `FMSwapFont` picks the same bitmap but rounds the
scale to a sixteenth: it adds 8 to numer and clears its low 4 bits (64K ROM offset `0xB4E4`), so
Geneva 11 is 240/256 of Geneva 12, not 234/256. `GetFontInfo` scales the ascent, descent, widest character and
leading by multiplying by numer and dividing by denom (`0x6076`), rounding down: Geneva 11 has an ascent of 11, a
descent of 2 and no leading, so its rows are 14 pixels to the Mac Plus's 15, and 18 show in a window that shows 16
on the Mac Plus. `TextWidth` scales its total as the Mac Plus does. `DrText` maps the rectangle with `MapRect` as
above, so a descender reaches one row below the rounded-down descent, onto the row's gridline, inside Excel's clip.
Across, `StretchBits` (`0x9E2C`) uses the error term it uses down the rows (`0xA484`), not the Mac Plus's fraction: it
starts at minus half the source width, rounded down, and each source column adds the destination width; columns are
ORed while it is below 0, then a destination column is written, and written again while subtracting the source
width leaves it above 0. Equal widths copy, a third ORs each 3 source columns and a double repeats each one. So the
two columns of a bold stroke stay apart where the Mac Plus can merge them. A size the System has a bitmap for draws
the same on both ROMs (`Render Times 12 64K`, Times being Geneva 12 there), and with these rules `ExcelRenderer`
draws Excel 1.00's Geneva 11 on the 64K ROM pixel for pixel (`Render Geneva 11 64K`, with `MacRom.Rom64K`).

**On the Mac II**, whose 256K ROM has Color QuickDraw, `FMSwapFont` rounds numer to the nearest 256th: it adds `0x80`
to the `Fixed` scale before shifting it right 8 bits (Mac II ROM offset `0x18692`), so Geneva 11 is 235/256 of Geneva
12 there, not 234/256, and with that `ExcelRenderer` draws Excel 1.5's Geneva 11 on the Mac II pixel for pixel
(`Render Geneva 11 1.5`). `DrText` (Mac II ROM offset `0x19F28`) takes a smaller source
rectangle in step 1: from *x* + the bitmap's kernMax to *x* + *u*, with no slop (`0x1A0FE`–`0x1A166`). Only where the
Font Manager leaves italic to QuickDraw does it widen the rectangle, to hold its slant (above, "Italic and bold"): it
reaches (ascent − 1) ÷ 2 further right and descent ÷ 2 further left, both rounded down (italic's 8/16 times the bitmap's ascent less 1 and its descent; bold adds
its pixel and takes away the pixel of extra width it brought, so it widens nothing). `MapRect` maps the rectangle from
the pen as above (`0x1A1DC`, `MapPt` at `0x21188`), and `StretchBits` (`0x21E68`, which System 4.2's patch passes
through) shrinks as the Mac Plus's does. So the ratio across is the text's own: shrunk by half, a word 23 pixels wide
in a font whose kernMax is 0 maps to 12 pixels, 12/23, where the Mac Plus maps 55 pixels to 28.
With this rectangle Print Preview's text on the Mac II matches pixel for pixel (`preview-colour.txt`, with
`MacRom.MacII`), italic too: shrunk, the widened rectangle maps through `MapRect` with the rest, and the slant and its
shift left come out as Excel draws them (`Render Italic Geneva 10 1.5` and `New York 12`, shrunk and full size).

## Drawing the window

Excel draws the rest of a worksheet or macro sheet's window round the cells, all in window coordinates from the
top-left of its content area (`Render Basics` and the other `Render` samples, captured from Excel 1.00's screen
and matched pixel for pixel by `ExcelRenderer`; docs/Testing.md).

**Headings.** With headings shown (spec §13, offset 28), a strip of the width at window offset 1 runs down the left and
a row of one row height across the top. Excel sets the strip's width from the standard font and the digits of
the last row number showing, at least three, each time the window scrolls (`18.00` in 1.00), and saves it: 29 pixels
in Geneva 10, 32 in Geneva 11 and 12, 26 in New York 10 and Monaco 9, and in Geneva 10 37 with rows past 999 showing
and 45 past 9999 (`Window Commands`): the bold digit's width for each digit, and 5 pixels more, a pixel and two
margins of two (`17.16` in 1.00). Each column letter and row number is in the standard font, bold, centred in
its heading less the line at its right or bottom edge, but never starting left of the heading: in a column
narrower than its letter, the letter starts at the column's left edge. The headings' lines are solid: one along the strip's right
edge, one under the heading row, and one at each column's right edge and each row's bottom edge.

**Gridlines** (offset 27) are dotted in QuickDraw's `gray` pattern along each column's right edge and each row's
bottom edge, from the headings to the scroll bars. The pattern lines up with the window's content area, rotated
down by the pane's pattern phase (offsets 19–22, one for each pane): in a pane with phase 0 a dot is black where
x + y is even. Scrolling a pane down subtracts the distance scrolled in pixels from its phase and scrolling it right
adds it, modulo 8, but a scroll beyond 32,767 pixels (2,520 rows of 13 pixels) adds 7 whichever way it goes (`18.01`
in 1.00, `Window Commands`: VSCROLL to row 8192 and 16384 and back to 1 each took 1 off). Excel saves phase 0 for a new window in Geneva 10 and 5 in Geneva 11 and 12, and 3 in New York 10 and
Monaco 9, so their dots fall on odd x + y.

**Page breaks** (spec §14) are drawn over the gridline after the row or column each one stores, the bottom
gridline of the row or the right gridline of the column, across the pane's cells, in a pattern that is black but
for one pixel in eight: row *r* of the pattern is clear only in column *r* − 1 (`FE 7F BF DF EF F7 FB FD`),
lined up and rotated by the pane's phase as the gridlines are. They show whether or not the gridlines do
(`Render Page Break` samples, matched pixel for pixel).

**Borders** are solid lines on a cell's edges: the left border on the gridline before the cell, the top border on
the gridline above it, the right and bottom borders on its own gridlines.

**Formulas shown** (offset 26): columns are twice their width, and every cell shows what was typed into it, a
formula's text or a constant (numbers in General), from *L* + 2, left aligned and clipped to its own cell. A
formula is in the document's reference style, R1C1 references counted from its cell; every cell of an array formula
shows the array's formula without braces, counted from the array's first cell, and every cell of a table
`=TABLE(,X1)`, its inputs without dollar signs (`R1C24` in R1C1 style). Excel 1.5 shows a number in a date or time
format as its formula bar does, as a date and time (`1/2/1984  1:30:00 PM`; [Calculation](Calculation.md),
GET.FORMULA). The text export writes the same text ([Text](Text.md)), from which this was read.

**The selection.** Each selected area is inverted from the pixel left of the gridline before its first column to
the pixel right of the gridline after its last column, and from the pixel above the gridline over its first row to
the pixel below the gridline under its last row, clipped to the cell area. In a split window each pane does this from
its own first row and column, whether or not the area shows in it, so an area ending in the column just before a
pane's first still inverts that pane's first pixel across (`Render Split Geneva 12`). The active cell is then inverted back
inside a one-pixel frame, from *L* + 1 to *R* − 3 and from its top + 1 to its bottom − 3, so it shows as it is
with an inverted outline.

**The sheet's end.** Below row 16384 and right of column IV the window is grey (`gray`, the headings' strip
included), and the last row's and column's gridlines are solid lines.

**Split windows** (spec §13, offsets 37 and 39). Split across at *S*, the upper panes end at *S* and the lower ones
start at *S* + 4, without headings of their own, below a bar of two black lines across the window at *S* and
*S* + 3, white between them except in the scroll bar. Split down at *S* the same, the lines running from the top of
the window to the bottom; where the bars cross, each bar's white is drawn over the other's lines. Each pane draws as
an unsplit window does, from its own top row (offset 3 or 5), left column (11 or 12) and pattern phase, clipped to
the pane, and the headings belong to the upper and left panes (`Render Split` samples, matched pixel for pixel).

**Frozen panes** (Excel 1.5, spec §13, offset 121). Frozen at a split, the panes are parted by one black line at *S*,
across or down the whole window, and the lower or right panes start at *S* + 1. There is one scroll bar each way,
from the window's edge with no split box, scrolling the lower or right panes where the panes are frozen that way
(`Render Sheet Gridlines Frozen 1.5`).

**Scroll bars.** The System's scroll bars sit on the content area's right and bottom edges, 16 pixels wide, with
the grow box in the corner. Excel draws a black split box, 4 pixels long, before each bar's first arrow; dragging it
splits the window. A split bar has no split box and is in two parts, each a scroll bar of its own with an arrow at
both ends: the first from the window's edge to *S*, its last pixel on *S* − 1, and the second from *S* + 4, with
black between them. Each part's thumb shows its own panes' top row or left column. The thumb is a 14 × 16 white square inside the track, which is filled
with `ltGray`. The bars are controls with a minimum of 0: the horizontal bar's value is the left column and its
maximum 255, the vertical bar's maximum is 17982 and its value comes from the top row (`18.0c` sets them,
`18.01` and `18.11` set the value with `SetCtlValue`, and dragging the thumb maps the value back with `18.13`;
`16.0c`, `16.01`, `16.11` and `16.13` in 1.03). The value of top row *r* (`18.12`; `16.12` in 1.03) gives the first and last 20 rows 819 each,
so that the thumb moves for each of the first rows, and the 16,343 rows between them the rest:

| Top row *r* (from 0) | Value |
|---|---|
| 0–19 | (*r* × 819 + 10) ÷ 20 |
| 20–16362 | ((*r* − 20) × 16344 + 8171) ÷ 16343 + 819 |
| 16363–16383 | ((*r* − 16363) × 819 + 10) ÷ 20 + 17163 |

Each division rounds down; row 16383 gives 17982. The System's scroll bar (`CDEF` 1 in the Data disk's System, at
`2AE`) puts the thumb (value − minimum) × travel ÷ (maximum − minimum) pixels along its travel, the bar's length less
three times its width (both arrows and the thumb), rounding up only when the remainder is more than half the
divisor (`46A`), and starts it one arrow in from the bar's end: (column × travel + 127) ÷ 255 for the horizontal
thumb. The vertical thumb's 17 captured positions follow from this and the values above. Excel 1.03 sets the bars
the same way, and its captured windows scrolled to rows 2 to 16383 match.

Excel 1.5 runs the bars only over the part of the sheet in use. Each bar's value is its panes' top row or left
column (`18.01` in 1.5 reads them from window record offsets 186 + 2 × pane and 194 + pane), and `18.0c` in 1.5
sets the vertical bar's maximum to the larger of the last row in use (state word `0x014` − 1) and 19, and the
horizontal bar's to the larger of the last column in use (`0x274` − 1) and 7, with the frozen row or column as the
minimum when the panes are frozen with a split that way (`0f.11` in 1.5), and the maximum then at least one more than
it. The Control Manager holds a value past the maximum at the maximum, so a window
scrolled past the sheet's data shows its thumb at the end (`Render Row 200 1.5`, `Render Scrolled Data 1.5`).

**Excel 1.5 in colour.** On a colour screen Excel 1.5 draws each value in the colour of its number format's section
(spec §7): a number in the colour of the section it takes, so `[blue]#,##0;[red]-#,##0` shows 1234 blue and -1234
red, and text in its own text section's colour. The colour covers a row of `#` too, and a white value is drawn
white on white, so it does not show; on a black-and-white screen too, where every other colour is black (`Render White
1.5`). A value whose section has no colour, and every value in General, is black.
The window's gridline colour (spec §13, offsets 127 and 128; `09.04` in 1.5), black when automatic, colours the
gridlines, page breaks (whose clear pixels stay white), borders, the sheet's end lines, and the headings' text and
the lines between them; white gridlines hide the headings altogether. Split bars, frozen panes' lines, the grey past
the sheet and the scroll bars stay black. Inverting the selection swaps black and white and leaves other colours as
they are, so a red gridline or border stays red in a selected area. Eleven windows captured from MAME's Mac II at
256 colours, with every colour in a number format and gridlines of six colours, split, frozen, scrolled to the
sheet's end and with page breaks and borders, match `ExcelRenderer.RenderColour` pixel for pixel (the `Render
Sheet` samples, `tests/Data/Screens/sheets-colour.txt`). Excel draws in colour at 16 colours too, and in black and
white at 4 greys (below, "The screen's depth").

Under System 3.2, the windows of Excel 1.03 and later have the zoom box described under charts below; their sheet
windows otherwise draw as above, Excel 1.04 and 1.06 as 1.03. The French Excel 1.01 draws them as 1.00 does, with
the volume in the window's title (`Test:S01 saved`), TRUE and FALSE as VRAI and FAUX, and without 1.00's bold digit
width carry-over (above). 18 windows captured from each of 1.01, 1.03, 1.04, 1.06 and 1.5 match
(`tests/Data/Screens/sheets-1.01.txt`, `sheets-1.03.txt`, `sheets-1.04.txt`, `sheets-1.06.txt`, `sheets-1.5.txt`).

## Printing and Print Preview

Excel prints a sheet a page at a time, drawing each page into the printer's port with the same pane-drawing code it
draws windows with (`09.02`), on a window state built for the page (`51.21`). With Print's Preview box ticked it
draws each page into an invisible window instead, recording it as a QuickDraw picture (`51.1f`, `OpenPicture`
framed by the print record's page rectangle), and shows the picture shrunk in the "Preview: Page *n*" window
(`51.22`, `51.25`). `ExcelPrintPreview` follows this section: `GetPages`, `GetPagePicture`, which gives the picture
byte for byte as Excel 1.00 records it (checked against pictures cut out of the Mac's memory, docs/Testing.md), and
`Render`, which draws the window.

**Settings.** The print record (spec §14) gives the page and paper rectangles in the printer's dots, the margins,
the header and footer and whether headings and gridlines print. A sheet with none prints with Page Setup's
defaults: header `&f`, footer `Page &p`, margins 0.75, 0.75, 1 and 1 inch, headings and gridlines on, and the
ImageWriter driver's own record: US Letter at 80 dots per inch across and 72 down, page (0, 0, 752, 640) on paper
(−36, −20, 756, 660). Excel holds no record of its own: the Printing Manager's glue it links asks the driver's `PDEF`
code for one, so the record's first word is the driver's version, 2 for the ImageWriter driver of Excel 1.00's Data
disk and 3 for the one on the Excel 1.04 disk (`Print Commands` 1.5), the rest the same. The ImageWriter on Excel 1.00's Data disk offers, in its part of the Page Setup dialog:

| Paper and options | Printer's dots per inch | Page | Paper | Paper's dots per inch | Preview scale |
|---|---|---|---|---|---|
| US Letter | 80 × 72 | (0, 0, 752, 640) | (−36, −20, 756, 660) | 80 × 72 | 3 |
| US Legal | 80 × 72 | (0, 0, 968, 640) | (−36, −20, 972, 660) | 80 × 72 | 4 |
| A4 Letter | 80 × 72 | (0, 0, 800, 640) | (−36, −10, 804, 650) | 80 × 72 | 3 |
| International Fanfold | 80 × 72 | (0, 0, 824, 640) | (−36, −10, 828, 650) | 80 × 72 | 3 |
| Computer Paper | 80 × 72 | (0, 0, 752, 1072) | (−36, −24, 756, 1096) | 80 × 72 | 3 |
| US Letter, Tall Adjusted | 72 × 72 | (0, 0, 752, 576) | (−36, −18, 756, 594) | 72 × 72 | 3 |
| US Letter, Wide | 72 × 72 | (0, 0, 576, 752) | (−18, −36, 594, 756) | 72 × 72 | 3 |
| US Legal, Wide | 72 × 72 | (0, 0, 576, 968) | (−18, −36, 594, 972) | 72 × 72 | 3 |
| US Letter, 50 percent | 80 × 72 | (0, 0, 1504, 1280) | (−72, −40, 1512, 1320) | 160 × 144 | 3 |
| US Letter, No breaks between pages | 80 × 72 | (0, 0, 792, 640) | (0, −20, 792, 660) | 80 × 72 | 3 |

Wide turns the page: its record's `wDev` has bit 1 clear, which swaps the paper's size in 1/120 inch (below). The 50
percent reduction lays the page out at twice the dots, which the preview converts back (below), so its page shows at
half the size on the same paper.

**Where things go** (`51.3d`, `51.14`). The paper's resolution is its size over its size in 1/120 inch (the record's
`iPageH` and `iPageV`): 80 × 72 for the ImageWriter. Each margin is inches × that resolution, truncated to
whole dots (0.79 inch is 56 dots down, 0.31 is 24 across: `Print Commands` PS28, PS29) and at least 0, and the
**printable rectangle** is the paper less the margins, within the page: (36, 40, 684, 600) by default, which Page Setup also stores (spec §14). The header
and footer go in the paper less ¾ inch each side and ½ inch above and below, within the page, (0, 40, 720, 600)
whatever the margins.

**Pages** (`51.18`–`51.1c`). With a print area (the `Print_Area` name), Excel prints each of its ranges in turn,
just those cells. Otherwise it prints from row 1 and column A to the last row and column with a value, a border
or Fill alignment (`51.19`), and on past that column as far as any text runs: unless it is right aligned, a text
needs its width and 2 pixels (centred text half of that and its column's width) from its own column on, so a long
text in column C prints columns A–G even when C is the last column with anything in it. The columns go into bands:
a band ends at a manual column break, at its last column, or where the row headings' width, the band's columns and
the next column would be wider than the printable rectangle less the title columns (a column wider than that gets
a band of its own). Down each band the rows go into pages of (printable height ÷ row height) rows less one for the
headings' row and one for each title row (48 rows of Geneva 10 by default), a manual row break ending a page early.
Pages are numbered down each band, then across, and on from one print area's range to the next. A sheet with
nothing in it prints nothing.

**Print titles** (the `Print_Titles` name: whole rows, whole columns or both) print on every page, as the panes of
a window split without its bars: the title rows above the page's rows and the title columns left of its columns,
the panes drawn top left, top right, bottom left, bottom right, each as below, the upper ones with the column
headings and the left ones with the row headings (`51.21`, `19.10`). A page's own rows and columns still start
where its range starts, so the first page repeats the titles when they are the range's first rows.

**A page** (`51.21`, `09.02`, `09.03`, `09.0c`), in the order Excel draws it, in the standard font:

1. The header, in a band as tall as the font's ascent + descent + 1 at the top of the header area.
2. The cells' rectangle sits one dot inside the printable rectangle's top left corner, as wide as the row headings
   (the window's heading width), the title columns and the page's columns and as tall as the headings' row, the
   title rows and the page's rows. When
   gridlines or headings print, it is framed with a one-pixel line one dot outside its top and left edges.
3. Each pane, in `patOr`: with row headings, in bold, a line down the headings' right edge, a line under the
   column headings (if any) and under each row, and each row's number centred ((left + right of the strip −
   width) ÷ 2, rounded down); then with column headings a line under them across the columns, and in bold each
   column's letter centred in its column less its right gridline ((width − 1 − letter's width) ÷ 2 in), and a
   line down that gridline, the row's height − 2 long; then 4 to 6 in that pane.
4. With gridlines, in grey (`patOr`): a line along each row's bottom and down each column's right edge, from the
   gridline before the cells. The grey is the one Excel sets up for drawing in a pane on screen (`07.1f` in 1.00,
   `0d.25` in 1.5), rotated down by the upper left pane's pattern phase (spec §13), whichever pane is active: a
   window whose first pane has an odd phase, such as a new window in New York 12 (5), prints its dots where x + y
   is odd. Scrolling the lower or right pane, or making it active, changes nothing (`Print Split` samples). Printing on
   a LaserWriter (the print record's device type, `wDev`'s high byte, is 3), and not previewing, Excel draws them in
   another grey, two dots in 64, whose rows are `00 00 00 11 00 00 00 11` (`g08c0` in 1.00, `g0926` in 1.5, which only
   the global data's initial values set; chosen in `09.03` in 1.00, `09.05` in 1.5). The preview never shows it. A hidden first column moves their start back to the visible column before it, and a
   hidden last column moves their end on to the one after it.
5. Each cell's borders in black, a column at a time down the page: left, right, top and bottom, each through the
   gridline pixels as on screen.
6. The cells, a row at a time, as on screen (this document's "Drawing cells"), with the nearest cell beyond the page
   on each side drawn when its text runs onto the page. Instead of clearing the stretch under a text, Excel rubs out
   with white lines the vertical gridlines it covers: each gridline from the text's start up to its end or the
   stretch's last gridline, going on from where the row's last rubbing out stopped (`19.06`). A Fill, or a text at
   least its column's width − 2 wide, is clipped to its row (`19.08`) from the nearest cell on the page with a value
   on its left (from that cell's right edge) to the nearest on its right, on the page or past it (to the pixel before
   it), or else to the cells' edges, whatever the alignment; hidden columns let it through, and on the right a Fill
   passes only blank Fill cells. With formulas shown every cell prints its formula from 2 pixels into its doubled
   column, clipped to that column.
7. The frame again, and the footer in a band at the foot of the header area.

**The header and footer** (`51.2b`–`51.2e`). The text is in sections, starting centred: `&L`, `&C` and `&R` end the
section so far and start one aligned left, centred or right, plain again; `&B` and `&I` make the whole section bold
or italic; `&P` is the page number, `&F` the window's title (with its volume, `Data:Sales`, for a file on another
disk), `&D` the date (`IUDateString`, short: `11/28/26`), `&T` the time (`IUTimeString` without seconds: `9:29 PM`),
and `&&` an `&`; any other letter after `&` is dropped, and an `&` at the end is printed. Each section is drawn in the
band, clipped to it, 2 pixels in from its left or right edge or centred ((band's width − text's width) ÷ 2), on a
baseline one ascent below the band's top.

**What the picture records.** QuickDraw records each drawing call against what it last recorded: the clip region when
it changed, then for text the font, face, mode and size, and for a line or frame the pen's mode and pattern, when
they changed; a line in its short form when both distances fit a signed byte and in its "from" form when it starts
where the last line ended; text with a horizontal, vertical or both step from where the last text started when each
fits an unsigned byte; a frame of the last rectangle as "same". The System on Excel 1.00's Data disk patches
`StdText`, and the patch draws text of more than 16 characters in pieces of 48 (16 from size 14 up), each from
where the last ended, leaving out a piece wholly outside the clip, so a long text is recorded as two or more.

**What the printer gets.** Printing to the ImageWriter in Standard or High quality, the driver on Excel 1.00's Data
disk (`Imagewriter`, its `PDEF 1`) spools each page as a picture framed by the print record's page: PrOpenPage
(`PDEF 1` at `$0E9E`) opens the picture with the page as the port's clip, and the driver's bottleneck procs, which
PrOpenDoc puts in the printing port (`$0B52`), pass each drawing to QuickDraw's own with a test round it (`$019A`,
undone by `$0404`):

* A drawing's bounds are a line's two points with the pen's size added below and right, a rectangle, oval, arc or
  bitmap's own rectangle, a polygon or region's bounding box with the pen's size added, and for text
  (`$0672`) the pen's h to h plus the width StdTxMeas gives, and its v less the font's ascent to v plus its descent,
  scaled by the text ratio across; italic adds 8 dots on the right, outline or shadow 2 dots all round and shadow 2
  more below and right, which underline adds again on the right. In High quality text reaches 2 dots further right.
* A drawing whose bounds miss the page, or that the clip hides entirely, is not recorded: the driver clears the
  port's `picSave` for it. So is an erase, with white as the background colour and pattern, of a part of the page
  nothing has been drawn on yet.
* When the clip the picture last recorded cuts the bounds to the same region as the port's clip, the driver sets that
  clip in the port for the drawing, so QuickDraw sees no change and records no clip. Otherwise QuickDraw records the
  port's clip, which becomes the picture's. Bounds whose right is left of their left, or bottom above their top, are
  taken as the page's width or height, and always record the clip.

So the picture starts with the page's clip, and a clip that cuts nothing the last one did not is never recorded. The
first text also records a text ratio of the page's height and width over themselves. Six pages of five sheets printed
with PRINT() in Excel 1.00 (`Print Basic`, `Print Header` and `Print Spool`: text cut off on either side, running on
and past the pane, with and without headings and gridlines), read from the Mac's memory, are the library's byte for
byte (`ExcelPrintPreview.GetPrintedPage`), and a macro's PRINT hands the host those pages (`ExcelPrintJob.GetPicture`).
Text from a cell before the page that runs on over blank cells to the page but ends before its first column is in
Print Preview's picture but not the printed page (`Spool Past The Page`, page 2). The quality is the low byte of the
print record's `prStl.wDev`: bit 1 for Standard or High, bit 0 for High (the driver's job dialog, `PDEF 4`); Excel's
PRINT() prints Standard (`02`). Draft prints through `PDEF 0` and spools nothing.

**The Preview window** (`51.3b`, `51.25`). The page and paper rectangles are first converted from the paper's dots
per inch to the printer's (`51.3e`: each coordinate × the printer's ÷ the paper's, rounded toward 0), which changes
only the 50 percent reduction's. The window fills the screen below the menu bar, its contents at
(0, 38)–(512, 342) on a Mac Plus and (0, 38)–(640, 480) on the Mac II. Its scale is the smallest whole number from 2
that fits the paper, shrunk, in the screen's width × its height less 36 pixels (512 × 306, or 640 × 444), at most 7:
3 for US Letter on a Mac Plus, 2 on the Mac II. The paper's top left corner is put at the window's local (0, 0) and
the window's origin moved to centre it ((paper's width ÷ scale − the screen's width) ÷ 2 across, (paper's height ÷
scale − the screen's height + 36) ÷ 2 down, each rounded toward 0). Excel fills the window with grey except for the paper, shrunk (each edge ÷ scale) and one pixel
bigger all round, and its shadow; frames the paper, draws a two-pixel shadow along its right edge from 2 pixels
below its top and along its foot from 2 pixels in, and whitens it inside. Next, the default button, is 50 × 20
pixels, 15 to the right of the paper and its top 80 above the paper's foot, with the System's bold outline (a
rounded rectangle 4 pixels outside it with corners 16 across, drawn with a 3-pixel pen); Cancel is 30 pixels below
it. The System's push button (`CDEF` 0) is a white rounded rectangle with corners 10 across, its title centred in
Chicago 12. The screen's rounded corners stay black at its foot. Every pattern, the grey here and the gridlines'
in the page, lines up with the window's local coordinates after `SetOrigin`, not with the screen: for US Letter
the two kinds of alignment give the same grey, but with A4's origin (−146, −13) they are a pixel apart.

**Full size** (`51.22`, `51.3c`, `51.3b`). A click on the paper shows the page full size: scale 1, the origin moved
by the clicked point (in local coordinates) times the old scale − 1, so that the spot clicked stays under the
pointer, and the window drawn as above without the buttons. The full-size paper runs past the window, and what
Excel draws stays inside its contents. Another click goes back to the shrunk page, and a click with Option held
down drags the page about (`51.23`), neither of which `ExcelPrintPreview` draws.

**Excel 1.03 and 1.5.** Both lay out and record pages as 1.00 does, and draw them in the preview the same way, with
two differences, both read from 1.5's code; 1.03's code and captures match 1.00's. Each release's &f prints the
window's title, which from 1.03 on has no volume (`Print Basic`, not `Print:Print Basic`). Under System 3.2, which
both run under, the fonts are that System's: it has no Geneva 14, so a sheet in Geneva 14 gets the rows and widths
of Geneva 12 scaled, as in its windows.

* Excel 1.5 draws a page's borders a different way (`09.05` in 1.5, the counterpart of 1.00's `09.03`). Going
  down each column in turn as 1.00 does, it gathers each cell's left, right, top and bottom border into lines: a
  list of vertical lines, at most 25, kept in order of x, and one of horizontal lines, at most 60, in order of y,
  each line one stretch from a start to an end. A border on a line already in the list that touches or overlaps
  its stretch extends it; one that does not makes Excel draw the stretch there and keep the new one; a border on a
  new line goes into the list in its place, and when the list is full Excel first draws and drops its first line.
  When the pane's cells have all been gone through, Excel draws the vertical lines left to right, then the
  horizontal ones top to bottom, each with `MoveTo` and `LineTo`. So a border two cells share is drawn once, and the
  bottoms of a row of bordered cells as one line.
* Excel 1.5's Preview window has four buttons, each 75 pixels wide (its string `0x206A`, read when it starts) and
  20 high, 15 pixels right of the paper (`58.26` in 1.5): Print, its top 50 pixels below the middle of the paper's
  height ((bottom − top) ÷ 2 + 50 in the local coordinates, the paper's top at −1); Cancel 30 pixels above it;
  Previous 60 above Cancel; and Next, the default button with the bold outline, 30 above Previous. Previous shows on
  every page. When the preview is shown another way (`58.34` sets a flag that `58.18`, the Print command's,
  clears), Excel instead moves Previous off the window and puts the outline round Cancel, which no capture shows.
  The Page Setup dialog's check box is called "Page Preview".
* Excel 1.5 prints every value black, whatever its number format's colour, and leaves a white value out: the page's
  picture has no colour in it, and where a value is white it has the clip and the rubbing out of gridlines under text
  that runs on, but not the text. The picture is the same byte for byte on the Mac II's colour screen and the Mac
  Plus (`Print Breaks Colour 1.5`, `Print Colours 1.5`, `Print White 1.5`, `tests/Data/Screens/preview-colour.txt`).
  Its window on the Mac II is black and white, drawn as above on the larger screen.

**Drawing the page shrunk** (Mac Plus ROM `DrawPicture`, at ROM offset `0xDAEC`). Excel draws the picture into the page
rectangle shrunk the same way, clipped to it. Each point is mapped with `MapPt`: its distance from the frame's
edge times the destination's size over the frame's, rounded to the nearest (halves away from the edge), so lines
stay a pixel wide; each clip with `MapRect`. Text goes to `StdText` with the destination's size as numer and the
frame's as denom. The System's patch draws nothing for a size of 8 or less that the scale shrinks to half or less
across, and splits long text as above. The Font Manager looks for the text size times numer.h ÷ denom.h, rounded
(halves up), and finds a bitmap for it as for any size with no bitmap (above): for Geneva 10 at 214/640 it looks
for 3 and draws from Geneva 9. The scale it returns, across and down separately, is `FixMul`(`FixRatio`(numer,
denom), `FixRatio`(text size, bitmap size)) ÷ 256, and `DrText` draws the text at the bitmap's size and stretches it
as for any scaled size (above), with each direction's own scale.

On the Mac II, `DrText` stretches only the text's own rectangle and `FMSwapFont` rounds the scale (above, "On the Mac
II"); with those, the whole window matches.

**On the LaserWriter.** With the LaserWriter chosen, Excel 1.5's Page Setup and preview use the LaserWriter's print
record, which its driver makes from the ImageWriter's a sheet was saved with (spec §14): 72 dots per inch both ways,
and for US Letter a page of (0, 0, 730, 552) on a paper of (−31, −30, 761, 582), so the printable rectangle with the
default margins is (41, 24, 689, 528). Excel lays out, records and previews its pages as for the ImageWriter, and
every page's picture and window matches: US Letter, A4, US Legal and B5, and Geneva 14 on B5 and US Legal
(`Print Laser` samples, `tests/Data/Screens/preview-colour.txt`). On the Mac II's screen the scale is 2, or 3 for US
Legal, and the shrunk text's scale is not a whole number of 256ths (B5's page is 465 dots wide and 236 pixels shrunk),
so its rounding shows: Geneva 10 on B5 is 130/256, where truncating gives 129 and draws some text a pixel narrower.

## Automatic axis scales

When Excel 1.00 draws a chart it works out every scale field marked automatic (spec §16.5) and writes the result
into the scale record, which Save then writes out: a chart Excel has drawn holds the values it drew with
(`37.0a` in 1.00). A pie chart has no axes and its scale is left alone. Every step below uses Excel's own
floating-point operations in this order; `ChartScale.SetAutomaticValues` follows them and gives the same doubles
for every chart sample, Excel's own from 1.00, 1.03 and 1.5 among them.

**The data** (`37.16`): the smallest and largest value on the axis, over the chart's series. With an overlay, the
main chart plots the series before the overlay's first series and the overlay the rest.
A chart with no series keeps its scale as it is.

* A stacked chart (header bit 13, not scatter) runs from 0 to the largest total of a category's values, each
  counted positive: two series of −1, −2, −3 and −4, 5, −6 give 0 to 9 (`Scale Stacked Negative`).
* A 100% stacked chart runs from 0 to 100.
* A scatter chart's X axis takes the series' category numbers, or 1, 2, … for a series that has none.
* A logarithmic axis leaves out values that are not positive, and has 1 wherever a linear one has 0.
* With no values both ends are 0 (1 on a logarithmic axis).

**A single value.** When the data's ends are equal, the minimum moves a tenth of its size away from zero, and
for a scatter chart the maximum moves a tenth the other way: 5 gives 4.5 to 5, or 4.5 to 5.5 in a scatter chart.
All zeros give 0 to 1.

**Fixed fields.** A fixed minimum or maximum replaces the data's. On a logarithmic axis a fixed maximum *m*
becomes 10 to the power of ⌈log₁₀ *m*⌉, and a fixed minimum, which the record holds as an exponent *e*, becomes
10 to the power of ⌊*e*⌋.

**Starting at zero.** Unless the minimum is fixed or the chart is a scatter chart, a scale whose data does not
straddle zero starts at zero when the range is at least 8% of the end furthest from zero (|100 × range ÷ end| −
10 + 2 ≥ 0): 92 to 100 starts at 0, 93 to 100 and 92.5 to 100 do not. Negative data ends at zero instead. When
the end it divides by is 0 (data starting at 0 under a fixed maximum below it), the scale never starts at zero.

**The major unit.** With *p* the power of ten below the range (10 to the power of the exponent `Num2Str` gives
the range, less 1) and *n* intervals, Excel takes the smallest of 10, 20, 50, 100, 200, 500 and 1000 (a table in
1.00's initial data) at least ⌈100 × |range| ÷ *n* ÷ *p*⌉, and the unit is that × *p* ÷ 100. A fixed end beyond
the data's other end makes the range negative; the unit is the same as for its size (fixed maximum −20 over data
0 to 10 gives a unit of 2 and a minimum of −22). 0 to 101 over 10
intervals needs 10.1, so the unit is 20 × 100 ÷ 100 = 20 and the axis runs to 120.

*n* is the number of tick labels that fit along the axis, from 1 to 10. `37.08` works it out before the labels
are laid out: it sets the plot area to the space left after the titles and legend (`37.10`), works out the scales,
and only then measures the labels (`37.09`), takes their room off the plot area (`37.0e`) and sets it again. So
the count is against that provisional plot area:

* Along a vertical axis: its height, less twice the other axis's label height, divided by the axis's label height.
* Along a horizontal axis (a bar chart's value axis, a scatter chart's X axis): its width divided by three widths
  of the digit 0 in the axis's label font.

Each division rounds down. A label height here is the font's ascent and descent and a width that of 0 (in bold
for bold labels), from `37.0b`, in twips: 20 a pixel (`32.01` maps the window's pixels onto the drawing's twips).
On screen Excel 1.00 draws a chart's labels at their own size in every window; `30.26`, which picks smaller sizes
to fit a window's share of each font, belongs to printing: it is reached only through `30.23`, whose two callers both
print, `30.21` from the print code (`51.34`) and `5a.0c`, which calls the print code itself (`51.28`).

**Wrapping category labels** (`37.2b`, `33.1e`, `33.1f`). A category label's slot is the plot area's width divided
among the labels (as many as the categories, one fewer when the value axis does not cross between them, divided by
the categories between labels), but never narrower than a 0; in a bar chart it is a third of the chart area's width.
Excel converts it to pixels and fills each line a word at a time (`33.21`), a word running to and including the
next space or hyphen, while the words' widths, trailing spaces included, fit. A first word too wide for its line
breaks between characters, and a line takes at least one character. A return or line feed ends a line. Excel's own
column charts with labels from one to nine lines of Geneva 9 (the `Labels` samples) lose exactly 240 twips of plot
height for each line more.

**The room the labels take** (`37.0e`), on each side of the plot area in turn:

* An axis's labels measure as the largest label's box: its lines of text (each the font's ascent, descent and
  leading) and its widest line, with a pixel of margin all round (`37.09`, `33.1d`). Category labels are the first
  series' categories, every so many as the category axis says, each wrapped to its slot. A hidden axis, or one
  without labels, takes no room.
* Number labels (`37.2a`, `37.2c`) are not all measured. Excel formats the scale's minimum and maximum, and when the
  major unit is not whole the minimum plus a unit and the maximum less one, as General shows them in a cell as wide
  as the label's slot in pixels (at least four 0s wide: `33.01` calls the cell routine `19.0d`), and lays out the one
  with the most characters, wrapped to the slot. A horizontal axis shares the plot area's width among its intervals;
  a vertical one has a quarter of the chart area's width. A logarithmic scale's labels are the powers of ten at its
  ends; one too large for a number has none. Categories that are numbers are labelled 1 to the number of categories,
  in slots of at least 210 twips.
* Along the top and bottom of a column or line chart the category axis's labels lie (a bar chart's value axis);
  along the left and right the value axis's, with 100 twips more.
* On the side the labels are on (the low side, or the high side when the scale runs in reverse): labels next to
  the axis take their size less how far the axis is from that side, never less than 0; "low" labels take their
  size. On the other side only "high" labels do.
* The other axis's labels overhang the ends: each side takes at least half the other axis's label size, except
  the value axis's labels on a chart whose value axis crosses between categories (and is not a scatter chart).
* Each side also takes twice the axis's tick length.

`37.08` takes the room off the left and right first, measuring the labels in the provisional plot area's width;
then it measures again the labels along the top and bottom (a bar chart's value labels, otherwise the category
labels) in the narrower width, and takes the room off the bottom and top.

The saved plot area is the provisional one less this room, so a chart Excel has drawn gives back the provisional
plot area and with it *n* (`ChartDocument.GetLabelSpaces`; `GetTickLabelSize` gives the label box), except where
the room stopped at a quarter of the chart area (below): there the provisional plot area is laid out forward from the
chart area instead (`Chart Size Zero`, a chart sized to 40 pixels square, whose category labels, wrapped to its
9-pixel plot area, would otherwise give back a provisional height of six labels where Excel counted none). Label counts worked out this way reproduce Excel's
scales for all 728 chart saves of the experiments, among them 495 library charts in windows from 100 to 340
points, with labels in the System font (Chicago 12), Geneva 9 and New York 9.

**The other fields.** An automatic minor unit is a fifth of the major unit. Then each unit, fixed or not, is
limited: one too small to change either end of the scale becomes the whole range, and one that would divide the
range into more than 500 parts becomes the range ÷ 500. An automatic maximum moves up and an automatic minimum
down to a whole number of major units, unless it is one already; the multiple is the unit times the quotient
rounded towards zero. An automatic crossing point is 0, or the end of the scale nearer to zero when zero is
outside it. Last, an automatic minimum not below the maximum becomes the maximum less a major unit, and an
automatic maximum not above the minimum the minimum plus one.

**Overlays.** Each time it draws a chart with an overlay, and both charts have series, Excel works out again
whether the overlay shares each axis with the main chart (`37.34`), and saves the result in the overlay option
flags (spec §16.5):

* The value axis is shared when either chart's value axis is hidden (its line pattern is 0, as Excel makes an
  overlay), neither chart is a pie, both are bar charts or neither, and both are 100% charts or neither. The chart
  whose axis is hidden takes the other's logarithmic and reverse-order settings.
* The X axis is shared when both are scatter charts. It is also shared when either chart's category axis is hidden,
  neither is a pie or scatter chart, and both are bar charts or neither. The chart whose axis is hidden takes the
  other's reverse order (of its X scale for a scatter chart) and, for scatter charts, its logarithmic setting; the
  overlay takes the main chart's crossing between categories.

On a shared axis both charts get the range of their data together (`37.2f`): the smaller minimum and the larger
maximum of the two, each chart's own taken as above. A scatter overlay with 2 points on a scatter chart with 3 gets
the main chart's X axis, 1 to 3. The scale counts as a scatter chart's only when both are scatter charts.

**Logarithmic scales** (`37.2d`) hold exponents of ten. The maximum is ⌈log₁₀ max⌉, allowing 1E−10 for rounding
in the logarithm, and the minimum ⌊log₁₀ |min|⌋: 0.5 to 30 gives −1 to 2. The minor unit is 1, and the major unit
is (⌊range⌋ − 1) ÷ (*n* − 1) + 1 in whole numbers, where *n* is not limited to 10. An automatic maximum is then
the minimum plus the range moved up to a whole number of major units.

## Laying out a chart

When Excel 1.00 draws a chart it lays it out from the outside in (`37.03`), in twips, with vertical coordinates
running upwards from the chart area's foot (so a box's top field is its lower edge, spec §16.5):

1. **The chart area** fills the drawing less its margins. A chart Excel has not drawn gets 15/16 of the drawing's
   width and 23/25 of its height, centred: 9075 by 4784 twips in the 9680 by 5200 drawing of a new chart, with
   margins of 302 and 208. After that Excel scales the saved chart area with the window, so a chart's layout
   follows its history; the saved one is the one to start from.
2. **The border and shadow** (`37.04`): a border takes its weight plus two pixels off each side, and a shadow a
   fortieth of the chart area's smaller side more off the right and bottom (`Draw Chart Area Border`, `Draw Chart
   Area Shadow`, `Draw Chart Area Border Shadow`). The automatic title stands below the border.
3. **The title** (`37.07`), laid out in four-fifths of the chart area's width, takes its box and 5% of the chart
   area's height off the top. A text object's box (`33.1d`) is its lines and widest line with a pixel of margin all
   round, a pixel more each side for a border; a shadow adds a fortieth of the chart area's smaller side to the
   room it takes (`38.02`). Its font is the Macintosh number and size at mem 20 and 21 (spec §16.7): Geneva 10 in
   Excel's own charts, 0 and 0, the System font at 12, in the library's. A chart without a title of its own but with a single named series is titled with the
   series' name, in Geneva 9: `37.07` sets its font from the chart's title object (`33.22`), which `0f.02` copies
   from the template text object `0f.0d` makes, whose font `0f.10` sets to Geneva 9, plain. Library charts lose
   280 + 5% at every window size. Excel's own charts
   made from unnamed series have no title.
4. **The legend** (`57.00`–`57.04`): its entries are the series' names, or a single series' categories (not in an
   area chart, or with an overlay's series). Each entry is a key, as wide as the legend font's ascent and widest
   character, and its text, wrapped beside it, with a pixel of margin all round; entries are 80 twips apart (the
   spacing is (bits 12–10 of the legend word + 2) × 40). A legend on the right or in the corner stacks them, the text
   wrapped in a third of the chart area's width; at the top or bottom they go in as many columns as fit the chart
   area's width (the text in a fifth of it, or its share), rows as even as they can be, no more than half the
   chart area high. A legend of fixed size keeps its saved box. The box and a pixel (20 twips) come off the bottom,
   the top or the right, with the legend's shadow (a fortieth of the chart area's smaller side) on top of them
   (`57.04`, `38.02`; `Draw Legend Thick Shadow`); a corner legend takes them off the right and the top, unless it is more than half the chart
   area high, when it goes on the right. The key is the legend font's ascent scaled by the device's vertical
   resolution over its horizontal one (1 on screen) and a pixel, then its widest character, a pixel more in bold,
   less a pixel; no wider than the room.
5. **The tick length** of both axes is the smaller side of what is left, divided by 70.
6. **The axis titles** (`37.05`, `37.06`), the category axis's first: a title beside the plot area (the value
   axis's, or a bar chart's category axis's) is laid out in a fifth of the chart area's width and takes its box's
   width and 20 twips off the left; one below it, in half the width, takes its box's height and 20 twips off the
   bottom. Vertical text swaps the widths, and stacks its characters, each a line high, in columns an M wide with an
   n between them (`33.1e`); from Excel 1.01 on the columns are a W wide, for the layout and for drawing (`33.1e`
   and `33.1b` in the French 1.01, `31.1e` and `31.1b` in 1.03, `33.20` and `33.1d` in 1.5), a pixel more in
   Geneva 10 (`Draw Arrow 1.01`, `Draw Arrow 1.03`, `Area Drop Lines`). A centred vertical title in Geneva 12 or
   24, whose W is 2 or 4 pixels wider than its M, shows it on screen in every release (`Draw Vertical Title
   Geneva 12` and `24`, saved and captured in 1.00, 1.01, 1.03, 1.04, 1.06 and 1.5): drawn with the other
   letter, each window differs by 104 to 416 pixels.
7. **The provisional plot area** is what is left: Excel counts the tick labels that fit against it (`37.0a`, below),
   works out the scales, and takes the labels' room off it (`37.0e`) to leave the plot area.

**A pie** has no axis titles or tick labels: the room the title and legend leave is the plot area (`37.10`), and a
pie with series takes its labels' room off it (`56.09`). If any slice has series labels (point format bit 11), they
measure the widest and tallest category label, each wrapped in a fifth of the chart area's width in the category
axis's font (`37.2b`); if any has point labels (bit 10), the widest and the heights added up of the slices' value
labels in the point label's font (`56.0a`), the two stacked when there are both. Across that is the widest label and a
sixteenth of the room's width; down, half the height and a sixteenth of the room's height, at least 300 twips. Excel
takes the height off the top and then the foot, the width off the right and then the left, and the pie is the largest
square in what is left, at least 2 pixels, in its middle (`56.03`). It saves the width it took in the category axis's
tick-label word and what came off the top in the value axis's (spec §16.5). A pie plots one series, its first
(`37.13`), so a pie of three series is titled as a chart of one (`Main Pie Of Three Series`).

**An overlay** (`37.00`) is laid out first, then the main chart. The overlay takes the main chart's area, with its
border, shadow and margins, and in its pass the title, the axis titles and the legend are the main chart's: the
title and its automatic title (one series in the main chart and none in the overlay, `33.0c`), the axis titles
placed by the main chart's bar setting (`37.05`), the legend sized and its room taken from the main chart's
(`57.03`, `57.04`). An overlay without series plots in the room left and keeps no tick-label places (`37.08`). Then
both charts plot in the plot area where their own overlap, each edge the nearer the middle (`37.31`–`37.33`): an
overlay's value axis on the right narrows the main chart, and an overlay pie's square cuts a column chart's plot area
to it (`Overlay Chart Type 6`). A pie's labels' room is taken in a second pass (`37.03` with its pass flag set) and
the plot areas overlapped again.

Each step takes its room off one side (`37.0f`), but never leaves less than a quarter of the chart area's width or
height; below the plot area the top first moves up as far as the chart area allows. Laid out this way, every chart
Excel 1.00 saved comes out with the plot area and tick length it saved, overlays included: charts with titles,
legends in every position and axis titles among them, and library charts Excel had not drawn before
(`ChartDocument.LayOut`). Charts Excel 1.03 and 1.5 saved differ by a pixel or so in places: 1.03's value labels of
fractions and its scatter X labels, 1.5's automatic titles and automatic axis titles.

Last, `37.03` saves how far the plot area's upper edge lies below the room the border and title left (spec §16.5,
word 6): the legend's and the labels' room above the plot area, or 0 when the plot area reaches the title's room. All
325 charts Excel 1.00 saved that the library lays out as saved give it back (`ChartLayout.GapAbovePlot`).

**What the drawing leaves.** Excel saves the layout it last drew with: the chart and plot areas and the margins, the
gap above the plot area, both axes' tick lengths, where each axis's line stands (`37.02`, `37.22`, from the crossing
settings), the automatic scales (above), and the boxes of the titles and the legend, placed as they are drawn. The
title stands as "Labels and titles" (below) puts it, with its position code 5. An axis title beside the plot area is
centred on it up and down, 20 twips right of the room's left edge; one below it is centred across it, 20 twips above
the room's foot. The legend (`57.04`, `57.05`) stands in the room it took: at the bottom centred across that room
with its foot 20 twips and its shadow up; at the top centred across it at its top; in the corner or on the right at the
room's top, its shadow and 20 twips in from the room's right edge. Then a legend at the top or bottom no wider than
the plot area is centred across the plot area, and one on the right no taller than it is centred on it up and down;
the box is kept within the chart area. Laid out and written back so, all 406 charts Excel 1.00 saved, pies and 55
with overlays among them, come out byte for byte as saved (`ChartDocument.UpdateLayout`,
`UpdateLayout_SavesWhatExcelSaves`). An overlay's axis lines are worked out only when it has series. The library
leaves a chart without series as it is.

## Drawing a chart

Excel 1.00 draws a chart in twips and maps each point to the window's pixels as it goes (`32.04`): across, a twip
coordinate becomes x × (window width − 16) / drawing width, and down, (drawing height − y) × (window height − 16) /
drawing height, both truncated, where the window's size is words 3 and 2 of the chart's window block. A length
mapped on its own (`32.02`) is truncated the same way, so where Excel draws a line by its length rather than to its
end, the end can fall a pixel short of the mapped point. The chart's drawing coordinates are the chart area's plus
the margins (spec §16.5), its foot standing the top margin up from the drawing's. Each margin is half what the chart
area leaves, rounded down, so where that is odd the spare twip lies above the chart area, not below it: with it
below, 39 of the windows captured from Excel 1.00, 1.03 and 1.5 differ, the `Draw Geneva 9 Window` charts, sized for
it, among them.

**Lines.** Every line is QuickDraw's: a one-pixel pen run from the top end down a scanline at a time, each row a
slab whose edges start half a pixel in and half the slope along and step by the slope, 16.16 fixed point with the
slope truncated (the Mac Plus ROM's DrawLine). Excel moves to a point and draws a line of a given length
(`32.05`, `32.07`), with the start half a pen left of and below the point. The pen is the line's weight square,
(weight + 1) × 20 twips mapped across and down (`38.00`, `38.01`): a pixel for a hairline, 2 for medium, 3 for
thick, so a hairline starts 10 twips off (`38.06`). Axes, their ticks, gridlines, drop and hi-lo lines and series lines take their own weight
(`Draw Medium Lines`, `Draw Thick Lines And Axes`); a column's frame stays a pixel whatever its weight
(`Draw Thick Column Borders`):

* **Axes** (`3a.03`) run from the plot area's foot or left edge for the plot area's height or width. The value axis
  stands at its saved position in a column or line chart; a bar chart swaps the two axes.
* **Ticks** (`3a.04`–`3a.06`) are drawn a 70th of the plot area's smaller side long, and at least a pixel and a
  half (`3a.00`; the saved tick length, a 70th of the chart area's, only lays the chart out). A tick outside or
  across starts its length out from the axis and runs back to it. Minor ticks are a 100th of the plot area's
  smaller side long, at least a pixel and a half, and follow the same rule (`3a.00`, `3a.04`): at every minor unit
  of the value axis, the major places included, and every half category of the category axis (`Draw Minor Ticks`,
  `Draw Minor Ticks Cross`).
* **Gridlines** (`3a.08`, `3a.0f`) cross the plot area in their pattern and weight, before the axes are drawn: the
  value axis's minor then major, then the category axis's. None is drawn where the other axis's line stands when
  that axis shows, and each is clipped to the plot area widened across it by (pen − 1) / 2 + 1 pixels (`3a.0c`;
  `Draw Thick Gridlines`). Minor gridlines on a logarithmic scale fall at 2 to 9 times
  each power of ten.
* **The order**: the chart and plot areas, gridlines, axes and ticks, then the series, then the tick labels, the
  legend and the text objects. The main chart is drawn first and an overlay over it.
* **Text** (`33.1b`): every label, legend entry and text object is drawn a line at a time (`33.09`), and each line
  first erases its own rectangle, from a pixel left of the line to its end and from its ascent above the baseline to
  a pixel below its descent (`33.0a`), unless the text's box is filled solid black or white. So a marker, column or
  axis under a label is cut away only behind its lines (`Draw Log Point Below Axis`, `Draw Labels Column
  Negative`, the wrapped labels of `Draw Overlay Axis`). The text is clipped to its box.
* **Excel 1.5's text colour and background** come from the text's font descriptor (spec §16.4; the text drawer,
  `33.1b` in 1.00, `33.1d` in 1.5). Automatic colour is black; otherwise the text takes the colour in byte 0.
  Transparent text erases nothing behind it: the labels of `Draw Labels Plot Pattern Transparent 1.5` vanish into
  the black columns and grey plot area, where Excel 1.00, which never reads the background, erases behind them as
  always. Automatic counts as white out on a screen of fewer than four bits a pixel (`09.1a` in 1.5 decides that
  from the main screen's depth), and on the Mac Plus white out erases as Excel 1.00 does, over a grey plot area or
  chart area too (`Draw Labels Plot Pattern`, `Draw Labels Plot Pattern White Out`, `Draw Labels Chart Pattern`).
* **On a colour screen** (Excel 1.5, four bits a pixel or more) the erasing depends on colours (`33.1c` in 1.5,
  `ChartTextColours`). The area behind the text is the first with a pattern of the text's own box, the plot area
  (for a data label or free text whose box meets it) and the chart area. Of that area's two colours, the one its
  pattern shows most of is the text's background colour, or the other one where that is the text's colour: the
  foreground colour, of the set pixels, for solid, 75% grey and the two mostly black diagonals, and the background
  colour, of the clear pixels, for the rest (`33.1b`, its mask `0x5006`). The text erases when it is white out,
  when its colour is the most-shown one, or when it is the other colour and the pattern is neither solid nor white.
  With no patterned area behind it the text erases when it is white out, in white, and text that is white erases
  in black, the window's other colour. Each line erases as on the Mac Plus, but filled with the white pattern in
  the background colour (`33.0a`), so in a solid colour, not the area's pattern. So over a plot area of 25% grey,
  yellow on red, which shows mostly red: black labels are drawn over the pattern, red ones on a yellow rectangle,
  yellow and white-out blue ones on red (`Draw Colour Plot Black 1.5`, `Draw Colour Plot Most 1.5`, `Draw Colour
  Plot Other 1.5`, `Draw Colour Plot White Out 1.5`). Over a solid plot area, which shows its foreground colour, a
  label of that colour erases in the background colour (`Draw Colour Plot Solid Most 1.5`); a green label over a
  chart area of 75% grey, cyan on green, erases cyan (`Draw Colour Chart Other 1.5`); and white labels with no
  area behind them come out white on black (`Draw Colour No Area White 1.5`). These are captured from MAME's Mac
  II at 256 colours ([Testing](Testing.md#running-it-in-mame)).
* **A line chart's series** (`53.03`) joins its points with segments that each start half a pen from one point and
  run for the distance to the next, its length truncated to pixels. A point is the category's middle (or its edge,
  when the value axis crosses at a category) and the plot area's foot plus the value's share of its height
  (`37.23`), mapped without the pen's offset. A stacked line chart plots each point at the running total of the
  values' sizes so far, as a stacked column stands (`Draw Stacked Line Labels`); its labels show the point's own
  value. In a line or scatter chart of one series, the point formats (spec §16.8) number the points, whether or
  not the chart varies by category: each point takes its own format for its marker and for the segment to it
  (`53.03`). With more than one series they number the series.

**Markers** (`53.08`) are 8-pixel bitmaps from Excel's resources, from 4 pixels left of and above the point to 3
right of and below it: Excel clears a mask a pixel larger than the marker, then draws the marker, so lines stop a
pixel short of it. Each is a CopyBits of a bitmap 8 rows of 2 bytes, the second 0, bounded at (0, 8, 8, 16): the mask
in srcBic, then the marker in srcOr. The star has no mask. Automatic markers and patterns go through the
markers and patterns in turn, series by series (`3c.03`), the overlay's series first: the main chart's count on
from the overlay's. Automatic markers go through the first eight markers, leaving out the dash. Excel 1.5 goes
through all nine, the dash ninth: its screen's device record counts 9 markers and 15 line patterns (`g29ae`,
`g29aa`, read by `3c.03` in 1.5), so a tenth series has the filled diamond again (`Draw Markers Ten 1.5`). Its dash
is two rows of four pixels right of the point, the mask the same, and it masks the star with a square of 7 pixels
(`Draw Colour Markers 1.5`).

**Columns and bars** (`39.03`, `39.04`, `39.00`): each category's share of the plot area holds its series' columns.
A column is 100 units wide, the next series' starts a column and the overlap further on, and half the gap between
clusters lies either side, so a column is the share × 100 / (gap + (series − 1) × (100 + overlap) + 100). A column
runs from where the category axis crosses to its value. Its corners are mapped to pixels; a column no pixel wide
is drawn one pixel wide, and one no pixel high is not drawn. It is filled with its pattern and framed with a
one-pixel pen. A bar chart's categories run up from the plot area's foot (`37.24`). A stacked column runs from the
running total of the values' sizes below it to the total including its own, as a percentage of the category's
total in a 100% chart; it still stands a column and the overlap on from the series before it (`39.04`).

**Areas** (`55.00`, `55.01`): each series is a polygon along its tops and back along its base: the series below's
tops when stacked, which adds the values' sizes; otherwise the category axis's line moved half a pen (10 twips)
toward the series, so the area leaves the axis showing (`55.02`). QuickDraw fills it as
the region its edges make: each edge that is not upright adds inversion points where its left edge, worked out as
DrawLine works it out, steps to another pixel (PutLine). The border (`55.01`) runs along the tops, clipped short of
the last point; down the right side a pen in, from the last point (a pen lower when the tops fall to it) to a pen
above the base; and down the left side from the first point to a pen above the base. It does not run along the
base, so an area whose values are all on the axis shows only its tops (`Draw Zero Stacked Area`).

**Invisible lines** (`38.00`): a line whose pattern is 0 takes a pen of weight −1, no pixels wide, and Excel still
draws it, leaving the pen's pattern as it was; it shows on screen as nothing, but a picture records it.

**Clipping** (`31.03`, `31.06`): the series are clipped to the plot area within the chart area, its foot taken 60
twips (three pixels' worth at 72 dots an inch) lower for line, area and scatter charts, and a scatter chart's right
side as much further. Hi-lo lines and markers are clipped instead to the plot area widened by 4 pixels on every
side, within the chart area (`53.00`, `54.00`); drop lines to the plot area widened by 4 pixels left and right only
(`3c.06`; `Draw Thick Drop Lines`, whose thick line would otherwise run a row past the axis). Labels are not
clipped by the series.

**Pies** (`56.00`–`56.05`): the pie is a circle as wide as the plot area's smaller side, in its middle (`56.01`).
Each slice runs from the running total of the values' sizes so far, as a share of 360°, truncated to whole
degrees (`Draw Pie Values`: 20.57° is drawn at 20°), turned by the first slice's angle (`56.02`). The pie shrinks to 100/(100 + the largest explosion) of that (`56.0e`, `56.0f`), and
a slice pulled out moves along its middle angle by the diameter × its explosion / 200, in Excel's sines, mapped as a
length (`56.0d`). A slice is filled with FillArc, which only a chart that varies by category does for
automatic slices, and its edge drawn with FrameArc and its two radii. QuickDraw's oval takes, on each scanline,
half-pixel steps out from the centre while (2x/w)² + (2y/h)² stays within 1, y measured to the row's middle; a
frame takes away the oval a pixel inside; an arc keeps what lies between the rays at its start and stop angles,
clockwise from 12 o'clock. A radius runs from the centre to the circle's edge, at half the sum of the rect's sides
plus the side times Excel's sine of the angle (a table of round(32767 × sine) for each whole degree, `56.06`), and
both ends are moved a pixel by the pen according to the radius's quadrant (`56.05`).

**Drop lines and hi-lo lines**: a drop line (`3c.04`) runs from half a pen off a point to the category axis, its length truncated to pixels, and none is drawn
on the category axis or where the value axis stands (`3c.05`). A line chart draws each series' drop lines as it
draws its lines, an area chart once every area is drawn, from the top series' points. Hi-lo lines (`53.01`) run, at
each category, from half a pen off the lowest point up to the highest, after the lines and before the markers. A
column or area chart with drop lines starts its automatic patterns 2 on, or 4 on when the drop lines are 50% grey
(`3c.03`).

**The chart and plot areas** (`31.03`, `31.07`–`31.09`) are drawn first, the chart area only for the main chart.
Each is its box mapped as a rectangle (`38.04`): its lower left corner mapped as a point, its width and height plus
19 twips mapped as lengths. A shadow (spec §16.5) is the rectangle moved a fortieth of the chart area's smaller
side down and right, in black; then the box is filled with its background, white under a shadow, and framed a
pixel inside its right and bottom edges with its border's pattern, in bands as wide and high as the border's pen
(FrameRect). The legend's area is drawn the same way (`Draw Legend Border Fill`, `Draw Legend Thick Shadow`). An area with no border, background or shadow
draws nothing.

**Text objects** (`33.1b`): a bordered object moves its text in by the border's pen and narrows its room by twice the pen. Each line is aligned a pixel inside: left,
right, or centred at (room + 1 − width) / 2, a line's width being its words' widths added up as it was wrapped
(`33.21`), not the line measured whole. In a font the System has no bitmap for, whose `TextWidth` rounds its total
down, a hyphen makes that a pixel less: `-0.5` in Monaco 12, drawn from Monaco 9, is 7 + 23 pixels, not 31, so a
negative tick label stands a pixel right of where its whole width would put it (`Draw Labels Font Monaco`,
`Draw Labels Font Monaco 24`). Free text is aligned up and down in its room, the box's height less a
pixel and twice the pen (`33.03`): at the top, at the foot, or centred at (room − text height + 1) / 2. Vertical
text stacks its characters a line apart in a column an M wide (`33.09`), the first baseline two pixels and an
ascent below the top; the column erases one rectangle, as wide as its widest character. Text takes its font, size and style from its font descriptor (`33.22`; spec §16.4): bold from bit 4 of the
style byte and italic from bit 5. Italic text is half the font's ascent wider: a line wraps in that much less
room and is that much wider when aligned (`33.1f`), and its erased rectangle runs that much further right
(`33.0a`); vertical italic text is that much taller (`33.1e`). QuickDraw slants each row of the glyphs right by
half its distance from the bottom of the font's rectangle, rounded down (`Font Codes H3`).

**Arrows** (`52.00`–`52.04`) are text objects (spec §16.7) drawn from the tail, the point of the box nearest the
tip, to the tip, both mapped as points. A head's barbs stand (length + 1) × 100 twips back along the arrow and
(width + 1) × 50 twips either side, mapped as lengths and turned onto the arrow by its direction over its length
in pixels, an integer square root found by Newton's method from the larger side (`52.02`). Under a filled head the
shaft stops halfway between the barbs' middle and the tip, and otherwise runs to the tip (`52.00`); a filled head is
the triangle of the tip and the barbs filled with the arrow's pattern, an open one two lines from the barbs to the
tip. The lines are drawn with a pen the shaft's weight square ((weight + 1) × 20 twips, mapped as lengths across
and down, `38.01`), each starting half of that left of and above its point (`38.06`). QuickDraw draws a line with
a wider pen as the pen's rectangle down and right of each point of the one-pixel line.

**The legend** (`57.00`) lays its entries out as the layout does (above): stacked a spacing apart down from the
top of its box on the right or in the corner, or across in columns as wide as the widest entry and the spacing. A
stacked chart of more than one series lists its series in reverse, the top one first, as they are stacked. Each
entry is clipped to its box, which starts a spacing in from the legend's. Its key (`33.16`) stands a pixel in, as
wide as the ascent scaled as the layout scales it and a pixel: a box of the series' pattern as high as the ascent,
framed, for columns, bars, areas and pie slices; a line through the series' marker, at half the ascent below the
top rounded down, for lines; the marker alone for scatter charts. The text starts the key's width less a pixel and
an M further in, its first baseline a pixel and an ascent below the box's top.

**Data labels** (`33.0d`, `33.10`) copy the chart's built-in text objects: −2 for a series' label (point format bit
11), −1 for each point's (bit 10). Whether a chart has them is its default series format's (`31.0c`): with bit 11
set, series labels, otherwise with bit 10, point labels; a slice's own format decides only whether its value shows as
a percentage. They are drawn last, after the titles and the legend (`31.03`). Each is laid out in a fifth of the chart area's width and placed at a point by
its chart type (`33.05`), then aligned on it (`33.08`): centred, starting there or ending there across, and with
its foot there, centred or its top there up and down.

* A pie's labels (`56.0b`, `56.0c`) stand 9/8 of the radius out along each slice's middle, centred on that point
  up and down, and across centred when it is within an eighth of the diameter of the middle, otherwise starting
  there on the right and ending there on the left. A series label shows each slice's category; a point label its
  value, or with bit 9 its percentage of the total in 0.00% (`Draw Pie Percent Thirds`: 33.33%).
* An area's series label (`55.03`) is centred halfway up the series between its two middle categories, the
  middles of the tops and bases averaged (`55.02`'s mode 1), and shows the series' name.
* A column's point label (`39.01`) stands 2 pixels above the column's end, centred on it, or below a column that
  runs down. Its middle is each edge halved, truncated, and the halves added (`39.04`), a twip short of the true
  middle when both edges are odd, which can move the label a pixel (`Draw Labels Font Geneva 18`); in a stacked chart of more than one series it is centred both ways on the middle of the column's own
  part (`Draw Stacked Column Labels`), and a bar's is centred across the middle of its part with its foot on the
  bar's upper edge (`39.04`; `Draw Stacked Bar Labels`); a bar's starts 2 pixels beyond its end. A line or scatter point's label (`53.04`) starts 5 pixels
  right of the point, centred on it up and down. They show the value in its series' values format (spec §16.9;
`Draw Labels Format Percent`, `Draw Labels Format Scientific`), which for General is General in the room of a
long line (`Draw Labels General`, `Draw Labels General Line`: 1234.5678, 1.2345E-05, 12345678901). A column too
short to draw still has its label.

**Labels and titles** sit as the layout put them (above). A label's box is as wide as its text, trailing spaces
included, and the text is centred in it by its width without them, so a value label in a format whose positive
section ends in a space, as `$#,##0 ` does, stands half a space right of the others (`Draw Labels Format
Currency`). Value labels are in the first series' values format and a scatter chart's X labels in its categories'
(X values') format (`37.3d`; `Draw Labels Format Axis`), General with the room of the label's slot when that is
General. A user format (19 or more) is looked up in the sheet the series come from (`37.35` makes its format table
current), and is General when that sheet is not open. Format 63, which a new chart gives a series whose cells' formats
differ ([Calculation](Calculation.md), "New charts"), stands for each point's own cell's format while that sheet is open
(`37.3d`, `37.20`): the cell at the point's place along the series' reference, General when the reference has no
cell there or the cell is blank. The axes' labels take the first series' first point's, so the value labels of `Value
Formats` are `$0.00 ` to `$2.00 ` (its B38) and those of `Mixed Value Formats` `0.00` to `3.50` (its B24, where C24 is
blank); a point's label and a category's label take their own cell's. With the sheet closed format 63 is General. Value labels right-aligned a pixel inside the widest
label's box, which ends two tick lengths left of the plot area, each box a line and a pixel's margin high and
centred on its tick; labels along the foot centred under their place, their box's top two tick lengths below the
axis. A scatter chart's X labels stand at its X scale's major units, and a logarithmic scale's labels are the
powers of ten. Titles are placed as they are drawn (`33.0d` sizes each with `33.1d`, `33.05` places it, and the box
is saved): the chart title centred over the plot area, its box's foot the gap above the plot area (above) and 5% of
the chart area's height above the plot area's top, raised by half its shadow, which puts it under the border (68
titles in the samples, `ChartTitle_StandsOnTheGapAbovePlot`); the axis titles centred along the plot area at the edge
of the room its labels leave (`33.06`, from the plot area and the provisional one, `37.3e`). Each line is centred a
pixel inside the box. The automatic title is centred over the plot area at the top of the chart area.

Drawn this way, all 107 chart windows captured from Excel 1.00's screen match it pixel for pixel, title bar and
frame included: line, column, bar, area, scatter, logarithmic and pie charts, stacked and 100%, with overlays,
exploded slices, legends in every position, data labels, titles, axis titles, Geneva 9 labels and windows of a
dozen sizes, drop lines, hi-lo lines, free text, arrows of every head and weight, minor ticks, medium and thick
lines, borders, gridlines, drop and hi-lo lines, bordered and shadowed legends, stacked columns' and lines' labels, `CLOCK.CH`, and charts Excel
made itself from a sheet (`ChartRenderer`, `tests/Data/Screens/charts.txt`).

**The French Excel 1.01** draws charts as 1.00 does, with its column of vertical text a W wide (above) and its own
built-in formats (spec §7): its currency formats put the symbol, from the System's international settings, after
the number and show negatives with a minus sign (`4 $`, `-2 $` under an English System), so labels in them are
wider than 1.00's (`Draw Labels Format Currency 1.01`, and the category labels of `Draw Arrow 1.01`, which wrap
`175,000 $` to `175,0` and `00 $`). Its saves of the 1.00 samples lay out as it saved them, and its windows match
pixel for pixel (`tests/Data/Screens/charts-1.01.txt`). Excel 1.04 and 1.06 write every 1.00 sample's chart as 1.03
does, but for bytes left over from memory, and lay them out and draw them the same (eight windows each,
`tests/Data/Screens/charts-1.04.txt` and `charts-1.06.txt`).

**Excel 1.03** draws charts the same way, with two differences. A new font descriptor gets the default font Excel
reads from its resources at start-up (`02.00`, `0d.10` in 1.03), Geneva 10, where 1.00's `0f.10` sets Geneva 9, so
a chart titled automatically from its one named series is titled in Geneva 10. And its windows, under System 3.2,
have a zoom box at the right of the title bar: an 11-pixel square outline with a 7-pixel one in its top left
corner, 19 pixels in from the frame's right line, with a white pixel either side. Excel 1.03 opened and saved
each of the 1.00 `Draw` samples, and 103 of the 106 windows captured match `ChartRenderer` with
`ExcelVersion.Excel103` and System 3.2's fonts pixel for pixel (`tests/Data/Screens/charts-1.03.txt`), and so do
the other three once the System's missing fonts are substituted: System 3.2 has no New York (its families are
Chicago, Geneva, Monaco, Times and Helvetica), so the Font Manager draws a New York label in the application font,
Geneva, at the same size, scaled as usual (`Font Codes H1`, `H3`, `H4`; `MacFontSet.GetFont` substitutes the same
way). With Geneva 18's taller labels `Font Codes H4` fits 4 to 7 value labels where 1.00 fitted 8 to 10.

**Excel 1.5** has the same automatic title font and zoom box. It saves the category count as a word over header
bytes 4–5 (spec §16.5), leaving byte 4 0, so the categories are counted from the series, as Excel does when it
draws. Unlike 1.00 and 1.03, it does not start a column or area chart's automatic patterns two on when the chart
has drop lines: its first series is black even then (`Draw Drop Lines Area`, `Draw Medium Drop Lines Area`). And
it erases behind a line of text an eighth of the font's line height (ascent + descent + leading) further right
(`33.0a`: a pixel for Geneva 9, two for Chicago 12), but like the rest of the text's drawing no further than its box,
which `33.1d` clips to (`31.06`, as `33.1b` does in 1.00). A legend's or a title's box leaves room for the whole
widening; a tick label's box is its text and a pixel of margin, so a pixel of it shows there whatever the
font: Geneva 9 to 24, Chicago 12 and Monaco 12 and 24 alike, where the category labels lie over a column that
runs down (`Draw Labels Font Chicago 12 1.5`, `Geneva 24`, `Monaco 24`, `Draw Labels Column Negative 1.5`). It lays a legend at the side out 120 twips wider (`5e.04` in
1.5, `57.04` in 1.00), and takes a value format of 19 or more from the sheet the series come from, when it is open:
`PROFIT CHART`'s labels are `BREAKEVEN`'s `0.0%` (`ChartDocument.NumberFormatSource`). With these, every chart
sample Excel 1.03 and 1.5 saved lays out as they saved it, and all 105 of the 1.00 `Draw` charts opened, saved and
captured in Excel 1.5 (`tests/Data/Screens/charts-1.5.txt`) match pixel for pixel.

**Excel 1.5 in colour.** On a colour screen Excel 1.5 sets QuickDraw's foreground and background colours before each
part it draws (ForeColor and BackColor, `11.16` and `11.17` in 1.5, which do nothing on a black-and-white screen),
so a pattern's or marker's set pixels take the foreground colour and its clear pixels the background colour; it
draws the same shapes as on the Mac Plus (`ChartRenderer.RenderColour`).

* An area (the chart area, plot area or a text's box; `3a.00`, `3a.01`, `31.07` in 1.5) takes the colours of its
  format (spec §16.4); with no pattern, or its two colours the same, the background is white. Its border, the axes,
  gridlines, drop lines and hi-lo lines take their line's colour (`38.00` in 1.5; `Draw Colour Gridlines 1.5`: red
  gridlines, a blue value axis and a green category axis).
* A series' columns, bars, areas and slices, and their legend keys (`3c.04` in 1.5), take the point format's colours
  (spec §16.8), the background white where the two are the same; its frame or line takes its line's colour, black
  while the line is automatic.
* An automatic series takes Excel's colours in turn after white (`3c.03`, `3c.08` in 1.5). Series *n*, counting the
  overlay's first from 0 (or a pie's slices, when it varies by category), takes colour (*n* + 1) mod 7 of black,
  white, red, green, blue, yellow, magenta and cyan, one on if that is at or after the colour it avoids: red, green,
  blue, yellow, magenta, cyan, black and round again. An area avoids the drop lines' colour for the first eight
  series of a chart with drop lines, else the plot area's foreground colour when the plot area has the series'
  pattern, else the chart area's on the same test, else white; its background is white, or black behind a white
  series. Its pattern lasts for a round of seven series and skips white (`3c.09` in 1.5): the first seven series
  are solid, the next seven 75% grey, and so on, where on the Mac Plus each series takes the next pattern (`Draw
  Colour Series Nine 1.5`). Over a solid yellow plot area the first series is white and the second red (`Draw
  Colour Plot Most 1.5`); slices go red, green, blue round the pie (`Draw Colour Pie 1.5`).
* An automatic marker is the same for a round of seven series, the next marker for the next round (`3c.03` in 1.5).
  A line chart's is in the series' colour avoiding white, on white, and the line stays black (`Draw Colour Legend
  Lines 1.5`: red, green and blue diamonds on black lines); a scatter chart's takes the series' area colours (`Draw
  Colour Scatter 1.5`, `Draw Colour Scatter Nine 1.5`); other markers take their point format's.
* A line chart of more than one series whose lines are automatic and which has no markers tells the series apart by
  their lines instead (`3c.03` in 1.5): each takes Excel's colours in turn, avoiding as an area does, and the lines
  of each round of seven the next of the 15 patterns, 75% grey for the second (`Draw Colour Lines No Markers 1.5`).
  A round is one fewer series than the colours Excel counts, so in black and white, on the Mac Plus or a Mac II
  screen of fewer than 4 bits, where it counts two, each series' line is black in the next pattern: solid, 75% grey,
  50% grey, 25% grey, white and so on (`Draw Lines No Markers 1.5`, `Draw Colour Lines No Markers 1.5 Depth 1`).
* A marker whose two colours are the same clears its mask in white, as an area's background is white then (`Draw
  Colour Markers 1.5`, markers 1 to 9 set in each series' format).
* Excel 1.5 draws a line chart's lines clipped to the plot area widened by 4 pixels, as its markers are (`5a.00` in
  1.5), not to the plot area as 1.00 does. So a line's first point on the value axis puts a pixel of the line's
  colour over the axis, which on a black-and-white screen is black on black.
* Text takes its colour, and erases in its background colour, as above (`33.1c` in 1.5, `ChartTextColours`); an
  axis's tick labels, which have no box, have the chart area behind them.

The Mac II at 256 colours shows the eight colours as black `000000`, white `FFFFFF`, red `DD0000`, green `008800`,
blue `0000DD`, yellow `FFFF00`, magenta `FF0099` and cyan `0099FF`: the entries of its standard colour table the
Color Manager picks for the QuickDraw colours (`ColourBitmap.ScreenRgb`). All 18 `Draw Colour` windows
(`tests/Data/Screens/charts-colour.txt`) match `ChartRenderer.RenderColour` pixel for pixel, drawn with System 3.2's
fonts or System 4.2's.

**The screen's depth.** Excel 1.5 reads the main screen's pixel size
(`09.1a`, `09.1b` in 1.5; 1 without Color QuickDraw) and draws in colour from 3 bits a pixel up, so at 4 and 8 bits,
counting eight colours; below that it counts two and draws as on the Mac Plus. In colour it takes each of the eight
QuickDraw colours' index in the screen's colour table from the Color Manager (`09.1c`). At 16 colours the table is
the Mac II's standard 4-bit one, whose entries for the eight are black, white, red `DD0806`, a dark green `006411`
(its nearest to QuickDraw's green), blue `0000D4`, yellow `FCF305`, magenta `F20884` and cyan `02ABEA`
(`ColourBitmap.ScreenRgb(colour, 4)`); every pixel is where it is at 256 colours, as Excel sets only those eight and
QuickDraw dithers nothing. At 4 greys and in black and white the window is black and white: a value in a coloured
section is black and a white one does not show, the gridlines and headings are black whatever their colour, areas and
series take the Mac Plus's patterns, and automatic text counts as white out (above). Both windows are the same pixel
for pixel at the two depths. Three sheet windows (every colour in a number format, red gridlines, frozen panes with
green gridlines) and five charts (two coloured plot areas, nine automatic series, a pie and a line chart without
markers), captured at each of the three depths, match `ExcelRenderer.RenderColour` and `ChartRenderer.RenderColour`
with that depth pixel for pixel (`tests/Data/Screens/depths.txt`).

## Printing to a TTY printer

With a TTY printer chosen (Printer Setup, or `PRINTER.SETUP(2, port, baud)`), Excel prints a sheet as plain text and
sends it out of a serial port itself, with no printer driver (`51.07` in 1.00). `ExcelTtyPrinter` follows this
section (`GetPages`, `Print`), and a runner's PRINT hands the host a job whose `GetTtyOutput` gives the same bytes;
both match, byte for byte, everything Excel sent in five experiments (`TTY Printing`, docs/Testing.md).

**The port.** Excel opens `.BOut` for the printer port or `.AOut` for the modem port, with their inputs (`6d.01`),
resets it to the chosen baud rate with 8 data bits, no parity and 2 stop bits, turns on XON/XOFF and CTS handshaking,
and writes the text with `_Write` (`6d.00`). The Mac's serial driver sends nothing until an interrupt reports CTS
changing, so a printer that holds CTS steady from the start prints nothing; `excel-test run --tty` raises CTS once
Excel has turned its interrupt on. Every line ends with a line feed and a carriage return (`0A 0D`) and every page
with a form feed and a carriage return (`0C 0D`), unless the printer message changes them.

**Settings.** The print record's TTY fields (spec §14) give the left margin and print width in characters and the
top margin and print length in lines, with its headings flag, header, footer and printer message. A sheet with no
record prints with Excel's own settings: left margin 10, width 80, top margin 4, length 57, headings, header `&f`,
footer `Page &p` and no message (`6d.07`); Page Setup's defaults give a new record a left margin of 9. Printing does
not give the sheet a record, as printing to a Macintosh printer does. With a TTY printer chosen, PAGE.SETUP sets the
TTY fields (docs/Calculation.md).

**The printer message** goes out once, before the first page, read as follows (`6d.05`, `6d.06`):

| Text | Sends |
|---|---|
| `\` and up to four digits | The character with that code, its low byte. The digits are decimal, or after `\h` (or `\H`) hex and after `\o` (or `\O`) octal. 0 to 9 are digits in any of these, so `\o9` is 9; A to F, in either case, are hex digits after the first, and a first digit counts as its character less `0`, so `\hb` is 50, `2` |
| `\` and another character | That character |
| `^` and a character | Its code less 64: `^[` is escape, `^G` the bell |
| `&l` and text | Nothing: the text, up to the next `&l` or `&p` or the end, ends each line from here on; that `&l` or `&p` is passed over (docs/ExcelBugs.md) |
| `&p` and text | Nothing: the text ends each page from here on, as `&l` |
| `&` and another character | Both |
| Any other character | Itself |

Each PRINT starts again from the line feed and form feed endings.

**Pages.** Excel takes the pages in the same order as for a Macintosh printer ("Printing and Print Preview"), in
characters and lines (`51.1a`, `51.1b`): a page holds the print length less the headings' line and the title rows,
those the sheet state counts (spec §6); a band of columns ends where the row headings, the title columns (the
width the sheet state holds, in characters if a TTY printer was chosen when Excel worked it out, docs/Calculation.md)
and the columns, counted from −1, would pass the print width with the next column, so a band can be a character wider
than the width. A column prints in ⌊(*w* + ⌊*d*/2⌋ − 5) / *d*⌋ + 1 characters for *w* pixels, *d* the digit width,
twice its width in the formulas view, and a hidden column in none (`51.27`: 11 for 75 pixels in Geneva 10). The cells
in use reach as far as text runs, counted in characters: the text's length, or for centred text half of that and its
column's characters (`51.19`).

**A page** (`6d.07`) is the top margin, with the header on the margin's last line but one when the margin has two
lines or more and the header is not empty; the headings' line, the title rows and the page's rows; with a footer,
blank lines until the print length and one more line have gone by since the margin, then the footer, without a line
ending; then the page ending. With no footer the page ends after its last row.

**The header and footer** (`51.2c`) take the left margin and the print width, and the codes of the printed header
(`&l`, `&c`, `&r`, `&p`, `&f`, `&d`, `&t`, `&&`; `&b` and `&i` change nothing): each section goes at the left of the
width, ⌊(width − length) / 2⌋ characters in, or at the right, a later section over an earlier, and a section stops
growing once it is as long as the width. Their text is sent as it is.

**Lines** (`6d.09`) hold the left margin, the row number at the left of the headings' width, the title columns and
the page's columns, each line as long as those together, spaces where nothing prints. The headings' width is 3, and
one more for each power of ten from 100 the sheet's rows reach once rounded up to whole pages (`6d.08`): 4 for a
sheet of 70 rows at 56 to a page. On the headings' line each column's letters, or its number in R1C1 style, cut to
a character less than the column, start ⌊(width − length − 1) / 2⌋ characters in (`6d.04`).

**Cells** (`6d.02`, `6d.03`). A column's characters hold its cell's text in the column's first character on, ending a
character before its end, or starting ⌊(width − length − 1) / 2⌋ in when centred:

* Text prints as it is. It runs on over blank cells to the right as far as the next cell with a value, and when not
  aligned left back over blank cells to the end of the last one; a later cell's text goes over an earlier one's run.
  Text runs in from the nearest cell with a value before the page's first column, passing hidden columns, and back
  from a cell after its last, up to 255 characters on.
* Other values are fitted into the column less a character as on screen, counting characters: General's digits, a
  format's text, or a row of `#`s in the middle when it does not fit. General puts numbers at the right and TRUE,
  FALSE and errors in the middle. They stay within their column.
* A Fill repeats over the blank Fill cells after it as many whole times as fit in its run less a character, at least
  once.
* A hidden column does not print, and text runs over it.
* In the formulas view each cell shows its formula from the column's first character, cut off at its column.
* Characters past 127 (accented letters, `•` and the like) print as spaces.

PRINT's copies send every page once for each, and with cut sheets Excel asks for each sheet before its page
(`51.1c`).

**Excel 1.03 and 1.5.** Excel 1.03 sends the same bytes as 1.00, its `&f` without the volume as for a Macintosh
printer. Excel 1.5 (`74.02` in 1.5) lays text out as it does other values, so text stays within its column on the
left: it runs on to the right as before, but neither runs back over blank cells nor runs in from a column before the
page's first, where only a Fill still runs in (`74.03` in 1.5). Text from a column after the page's last still runs
back into it.

## Printing a chart

Excel 1.00 prints a chart, and COPY.CHART(2) copies it as shown when printed, by drawing it once in the printer's
dots (`30.21` from the print code `51.34`; `5a.0c`, which calls the print code itself, `51.28`, for COPY.CHART). Print
Preview refuses a chart with an alert (`0x1D2`, `0x1C7` in 1.5; `51.07` in 1.00), so a chart's printed drawing is
seen only on paper or in COPY.CHART(2)'s picture (`Copy Printed Title`).

**The page.** A chart's page setup (spec §16.6) gives the print record, the left and top margins, the print width and
height and Fit to Page. The chart prints in the print width and height from the paper's corner less the left and top
margins, each converted to dots as a sheet's margins are, within the page (`51.3d` in 1.00). A chart without one
prints with Page Setup's defaults (`51.16`, `51.17`): the ImageWriter, US Letter, margins of 0.75 inch left and 1
inch top, the paper less 0.75 inch each side and 1 inch above and below to print in, and Fit to Page.

**The rectangle** (`30.22`, `30.0f`). The drawing keeps its twips, the chart's drawing width and height (spec
§16.6), and is scaled into the space the page gives it: with Fit to Page the printable rectangle less the margins,
with Screen Size the window's contents, its pixels taken as dots. The space's twips are its dots × 1440 over the
printer's resolution each way (80 dots an inch across and 72 down for the ImageWriter). The drawing takes the
window's proportions: when the space is taller than they need, its height is the space's dots down scaled by the
drawing's height over the space's twips and then by the space's twips across over the drawing's width, each
truncated, and it is as wide as the space; otherwise the same across. It is centred in the space, which stands at the
printable rectangle's corner: a chart in a 310 by 200 window, 5880 by 3320 twips, fills 560 by 284 dots at 218, 40 on
US Letter (`ChartPrinting.Rectangle`). Lengths and points map between the dots and the twips by the rectangle's sides
over the drawing's, truncated (`32.01`, `32.02`), as on screen, where the rectangle is the window less 16 pixels.

**Fonts** (`33.22`, `30.26`, `30.27`). With Fit to Page on the ImageWriter each font is drawn at the size that fits
the dots its screen size covers. Excel takes the screen size's line height (ascent, descent and leading) and widest
character in bold italic, which bold makes a pixel wider, as twips at 20 a pixel and then as dots, the height less
one. It tries the sizes from 2 up until one's widest character reaches that width or its line height that height,
and steps back one from a size over either, or from 128. Then it takes the largest size of the family with a bitmap
no larger, unless four-fifths of the size it found is larger than that, when it keeps the size it found; with no
bitmap that small, the smallest the family has. The application font (1) is Geneva. On the LaserWriter each size is
scaled by the space's width over the window's less 16. With Screen Size, or another printer, fonts keep their sizes.
In `Copy Printed Title`'s picture the title, the System font at 12, is Chicago 19 and the labels, Geneva 9, Geneva 14
(`ChartPrinting.FontSize`).

**The layout** is the screen's ("Laying out a chart", above), with the text measured in the printer's dots at those
sizes and mapped onto the twips: a label's height is its line height in dots as twips, a slot or room in twips is
taken as dots to wrap and format in, and a legend key's ascent is scaled by the vertical resolution over the
horizontal one (9/10 on the ImageWriter, `33.1d`). What Excel gives in twips stays in twips: a border's weight and two
pixels, the 20 twips beside an axis title and the legend, a 0's width in the smallest category slot
(`ChartDocument.LayOut` with a `ChartPrinting`). Titles are placed from that layout as the chart is drawn (`33.05`,
above).

**The drawing** is the screen's ("Drawing a chart", above) in the rectangle's dots, with the same QuickDraw calls, so
COPY.CHART(2)'s picture records them: the clip, each axis's line and ticks, each column filled and framed, then each
label in turn, clipped to its box (the box mapped and 19 twips more each way), erased in white and drawn in its
printed font. A label beside an axis is centred on its tick as `33.08` centres a box, its foot half its height
below, rounded down; a label's box is its text's width, italic's extra and two dots, as twips, and its line is
centred in the box's dots less one each side. Laid out for the printer and recorded so, `Copy Printed Title` comes
out as Excel's picture byte for byte (`ChartRenderer.GetPrintedPicture`; `RenderPrinted` draws it as a bitmap, a
pixel a dot). Pie slices are recorded as arcs (FillArc with the slice's pattern where it is filled, then FrameArc and its
radii as lines), areas as polygons (FillPoly) and markers as their two CopyBits, and the 8 `Copy Printed` pictures of pies with and without a legend or
labels, areas, a stacked area, line markers and a scatter chart come out as Excel's byte for byte
(`CopyChartAsPrinted_RecordsShapesAsExcelDoes`).

**The page** (`51.34`). Printing a chart prints each copy on a page of its own, whatever pages PRINT asks for: the
header, then the chart in its rectangle, then the footer, each band drawn as a sheet's are ("Printing and Print
Preview", above) but in the application font at its default size, Geneva 12, which Excel sets before each. Page
Setup's defaults (`51.16`) give a chart the header `&f` and footer `Page &p`, and the page number is 1 on every copy.
The ImageWriter driver spools the page as it does a sheet's ("What the printer gets", above), so in `Print Chart`'s
page the clip is the page throughout: none of the header's, labels' or footer's clips cuts what is drawn under it. `Print Chart`'s page, printed with PRINT() and read from the Mac's
memory, is the library's byte for byte (`ChartRenderer.GetPrintedPage`); a macro's PRINT hands the host that page
(`ExcelPrintJob.GetChartPicture`). Afterwards Excel lays the chart out again for its window, and saves that layout
with the title left where the printed drawing placed it, only its size the window's (`Print Chart`).

**COPY.CHART(2)** then lays the chart out again (`5a.0c`) with the printer's dots still mapped onto the twips but the
fonts at their own sizes and the legend key at its screen scale, and leaves it so: Excel saves that layout, 2949 by
5137 twips of plot area where the screen's is 2773 by 5061 (`Copy Chart As Printed`), with the scales that layout's
labels decide. The layout does not move the titles: `Copy Printed Title`'s stands where the printed drawing put it,
as wide as 'Sales' is in Chicago 19, centred over the printed plot area, and only its box's size is the new
layout's. Drawn for the printer and then laid out so, all 21 charts Excel saved after COPY.CHART(2), column, line,
bar, pie, area and scatter charts, labels in five fonts, titles, legends, axis titles and two window sizes, come out
byte for byte as saved (`ChartDocument.UpdateLayoutAfterCopyAsPrinted`, `CopyChartAsPrinted_WritesBackWhatExcelSaves`). COPY.CHART(1), as shown on screen, leaves the screen's layout (`Copy Shown
Column`).

## Open questions

None.
