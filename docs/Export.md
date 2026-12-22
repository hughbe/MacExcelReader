# Export to xlsx and xls

`ExportXlsx` and `ExportXls` write an Excel 1.x worksheet or macro sheet as a workbook that later Excel opens: an
Office Open XML workbook (.xlsx, or .xlsm for a macro sheet, [ECMA-376]) or an Excel 97–2003 workbook (.xls, BIFF8
in a compound file, [MS-XLS] and [MS-CFB]). `ChartDocument.ExportXlsx` writes a chart as an .xlsx workbook, and a
sheet's .xlsx export can add charts as chart sheets. This document says how each part of the file carries over, and
what cannot. Spec sections are cited as "spec §7". The API is in the [usage guide](Usage.md#exporting-xlsx-and-xls).

## The workbook

The workbook has one sheet, named `Sheet1` unless `ExcelExportOptions.SheetName` gives another. A macro sheet
becomes an Excel 4 macro sheet: `xm:macrosheet` in a macro-enabled .xlsm, and a BOUNDSHEET of type 1 with a BOF of
type `0x0040` in .xls. Dates count from 1904, as Excel 1.x's do (spec §9), so the workbook sets its 1904 date
system. The calculation mode, iteration settings, reference style and precision setting carry over.

## Cells

Every cell with a value, and every empty cell whose format differs from the default, is written with its value.
A formula cell keeps its last result, so the workbook shows the values Excel 1.x calculated until it
recalculates. Text is written as shared strings; a text result of a formula is written in the cell (`t="str"`) or in
a STRING record after the FORMULA record.

An error code Excel does not define, which Excel leaves only where it reads memory it should not (a WKS record
shorter than its formula, INSERT on hidden columns; [Excel bugs](ExcelBugs.md)), cannot be stored in either format. The cell gets the text Excel 1.x shows for it,
such as `#ERR2`, and the export reports `ErrorWrittenAsText`.

## Formats and styles

Each combination of number format, font style, alignment, borders and protection becomes one cell format (an `xf`).
A number format other than General is written as its text, with the codes Excel 1.5 reads where the document is one
Excel 1.5 saved. The fonts are the sheet's font in four styles (plain, bold, italic, bold italic); a font family
the library cannot name is written as Geneva. Borders are thin black lines.

Column widths are written for every column whose width differs from the standard one: the width in characters of
the sheet's font plus the cell's padding, which is how later Excel measures a column. A column of width 0 is hidden.
Rows have the sheet's row height.

## Formulas

A formula is read from its tokens (spec §15) into a tree and written in the target format. Most parts map one for
one: operators, constants, array constants, references, unions, intersections and ranges, names, and calls.

- **Function numbers.** xlsx writes function names. BIFF numbers functions and macro commands in two separate
  lists, where Excel 1.x numbers both in one (spec Appendix A). The exporter's table maps each Excel 1.x number to
  BIFF's. It follows the order of Excel 1.5's own translation table, which lists its 279 functions and commands in
  BIFF's order ([BIFF2](Biff2.md) §6). A command call sets bit 15 of the number, and a dialog-box form (`RUN?()`)
  sets bit 7 of the argument count, as in Excel 1.x.
- **Classes.** Each reference, name, array constant and call in .xls keeps the class Excel 1.x gave it (spec
  §15.4), in the same bits 6–5 of the token.
- **IF and CHOOSE.** BIFF8 stores the jumps that let Excel skip the branches it does not take. The exporter works
  them out from the tree; it does not copy Excel 1.x's, whose tokens differ in size.
- **Whole rows and columns.** A range of every column of some rows is written as rows (`1:1`), and a range of every
  row of some columns as columns (`A:A`), so it still covers the whole row or column of the larger grid. A range of
  the whole sheet, `$A$1:$IV$16384`, runs to the larger grid's last row (`$1:$1048576`).
- **Names.** A name's relative references are offsets from the cell that uses it, in both formats. A name that the
  larger grid reads as a cell (`TAX1`, column TAX of row 1) or that looks like an R1C1 reference gets a `_` in
  front, as does a name that the format would not allow or that another name already has, and the export reports
  `NameRenamed`. Print_Area, Print_Titles and Criteria become the built-in
  names of later Excel; Database and Recorder stay ordinary names. `ExcelExportOptions.Language` says which names a
  translated Excel treats as built in.
- **Links.** A reference to another document becomes a reference to another workbook (`[1]Sheet1!A1`), through
  `ExcelExportOptions.LinkTarget`. A reference to the document itself becomes a reference to its own sheet.
- **Function macros.** A call to a function macro is a call to its name. A name with no definition, which Excel
  1.00 makes for a function it does not have (`CHAR` in a sheet Excel 1.00 saved), is written in xlsx with OOXML's
  prefix for an unknown function (`_xludf.CHAR(9)`), so that later Excel does not take it for its own function.
- **Active-sheet references.** On a macro sheet, `=!A1` refers to the sheet that is active when the macro runs.
  xlsx keeps the text `!A1`. In .xls it is a 3-D reference through a "same-sheet" supporting link: a SUPBOOK whose
  path is one NUL character, with sheet −2 in its EXTERNSHEET entry ([MS-XLS] 2.4.271, 2.5.344). On a worksheet
  such a reference has no meaning in later Excel, and the formula is written as its value.
- **Array formulas and tables.** An array formula is written once with its range (`<f t="array">`, or an ARRAY
  record), each other cell of the range holding its result. A table becomes a data table with its input cells. An
  input cell that was deleted (`{=TABLE(#REF!,$X$5)}`) is marked deleted, by `del1` or `del2` in xlsx and the
  TABLE record's deleted flag in .xls. A table whose record holds no input cells, as in a damaged file, is written
  as its values (`TableWrittenAsValues`).

A formula is written as its value, and the export reports `FormulaWrittenAsValue`, when the target cannot express it:

- a call to a function number no Excel release defines, which a damaged file or an import leaves, or to one of
  the three chart functions Excel 1.x numbers 176, 203 and 204, which have no name;
- a call with fewer or more arguments than the function takes, as Excel 1.5's table gives them, such as `SUM()` or
  a SUM of 20 arguments from an imported Multiplan or WKS file, which later Excel rejects;
- tokens that do not form one expression, or a reference to a name the document does not have;
- an array constant with an element type no later format has, such as Excel 1.5's type 255 (shown as `?255`);
- an error constant Excel does not define.

Of the 196,000 formulas in the samples, 122 are written as values, the same in both formats, nearly all from
damaged files and imports.

## Protection, windows and Page Setup

Sheet protection carries over with its password hash, which Excel 1.x computes as BIFF and xlsx do (spec §6.2).
The first window's settings carry over: formulas shown, gridlines and their colour, headings, the top-left cell,
frozen panes and the selection. Page Setup carries over its margins, headings and gridlines settings, header and
footer (with a `&C` added where the text starts with no section code) and the page breaks, each written at the row
or column after the one Excel 1.x stores.

A chart sheet carries over its chart's Page Setup in both formats, or the one Excel gives a chart that has none: the
margins, the header and footer, and in xlsx whether the paper is upright or on its side. Excel 1.x keeps a chart's top
and left margins and the height and width it prints in (spec §16.6); the other two margins are what is left of the
paper. In .xls a chart that is not set to Fit to Page is marked to print at its size on screen. No such setting was found for
xlsx, where a chart fills the page inside its margins, so there the margins are set to leave the room the chart takes when
Excel 1.x prints it at that size ([Display](Display.md)).

## Charts

A chart becomes a chart sheet, sized as Excel last drew its chart area. In xlsx the sheet holds a DrawingML chart
([ECMA-376] Part 1, §21.2), and in .xls the BIFF8 chart records ([MS-XLS] 2.1.7.20.1, the chart sheet substream).
`ChartDocument.ExportXlsx` and `ChartDocument.ExportXls` write a workbook of that one chart sheet, named `Chart1`
unless `ExcelExportOptions.SheetName` gives another. A sheet's `ExportXlsx` and `ExportXls` add a chart sheet after
the sheet for each chart in `ExcelExportOptions.Charts`.

**Series.** Each series keeps its name, its values and its categories, or a scatter chart's X values, as the chart
file holds them (spec §16.9), so the chart draws without its source. A series whose reference is a range of cells
also refers to them. A series from the document named by `ExcelExportOptions.DocumentName` refers to the
workbook's own sheet (`Sales!$B$2:$D$2`). A series from another document refers to the workbook
`ExcelExportOptions.LinkTarget` gives for it, `Sales.xlsx` or `Sales.xls` by default, through an external link
(`[1]Sheet1!$B$2:$D$2`). In .xls the reference is a 3-D area through the workbook's EXTERNSHEET entries, as a
formula's is, and the values and categories are also kept as the chart sheet's own data.
Excel draws such a series from the values the workbook keeps and offers to update them. LibreOffice and Numbers draw
nothing for a series whose cells are in another workbook, so `ExcelExportOptions.LinkChartSeries = false` gives
those series only their values. A series held as chart data (a Microsoft Chart file's) has only its values.

**Charts and overlays.** Column and bar charts become `barChart`, with the cluster spacing as the gap width and the
overlap as the overlap (100% for a stacked chart); line, area and scatter charts become `lineChart`, `areaChart` and
`scatterChart`; a pie becomes `pieChart` with its first slice's angle and each slice's explosion. The stacked and 100%
options become the grouping. An overlay is written as a second chart in the same plot area. It shares the main
chart's axes when the file says it shares the value axis's scale (spec §16.5: Excel shares it when either chart's
value axis is hidden), and otherwise has axes of its own, drawn where the main chart's are, as Excel 1.x draws them.
A pie cannot share a plot area with another chart, so an overlay on a pie, or a pie overlay, is left out
(`ChartOverlayLeftOut`).

**Axes.** Each axis keeps its tick marks, tick-label position, gridlines, line, font and title, and is deleted when
its line's pattern is none, which is how Chart > Axes hides an axis (spec §16.5). The value axis keeps its fixed
minimum, maximum and units, its logarithmic scale (whose ends the file holds as powers of ten), reverse order and
crossing point; the category axis keeps its reverse order, the categories between tick labels, and where the value
axis crosses it (a category number, the last category, or between categories). An automatic field is left for the
reader to work out. Value labels take the first series' values format, and number or date categories their format
([Display](Display.md)).

**Text.** The chart title and the axis titles keep their text, font, colour, border and fill. An automatic chart title shows
the only series' name, as Excel 1.x's does. Data labels follow Excel's rules ([Display](Display.md#drawing-a-chart)):
the default series format decides between series labels and point labels. A pie's series labels show each slice's
category, and its point labels the value or, where the slice's format says so, the percentage in `0.00%`. An area's
series label shows the series' name in the middle of the series. Other charts' labels show each value, and a label
with text of its own keeps it. The labels sit where Excel 1.x puts them: outside a slice, beyond a column's end,
centred in a stacked column's part, and right of a line or scatter point. Free text and arrows go in a drawing over
the chart, placed by their boxes, which Excel measures in twips up from the chart's bottom. A text box keeps its
text, font, colour, alignment, fill and border; an arrow keeps its weight, colour and head, and a grey or striped
arrow is dashed as a line is below. A chart that has never been drawn has no boxes, so its free text and arrows are
left out (`ChartTextLeftOut`).

**Patterns and colours.** The export takes the look of Excel 1.5 on a colour screen ([Display](Display.md)): an
automatic area takes Excel's pattern and colour of its turn, an automatic line chart of more than one series takes
the colours in turn, and an automatic marker the markers in turn, as the renderer draws them. A pattern becomes the
nearest DrawingML preset (Gray as `pct50`, Diagonal Up as `dkUpDiag`), in the pattern's two colours; a line's grey
patterns become dashes, and its hairline, medium and thick weights 1, 2 and 3 points. The Mac's eight colours are
those of its 8-bit screen.

**In .xls.** The chart sheet holds the same series, chart types, axes, titles, labels, patterns and colours as the
xlsx chart. A pattern becomes the nearest of BIFF8's fill patterns, and a line's grey patterns become its grey line
styles and its other patterns a dash. An overlay with axes of its own is the second axis group. Free text and
arrows, which BIFF8 has no chart record for, are shapes in the chart sheet's drawing ([MS-XLS] 2.4.171, [MS-ODRAW]):
a text box for each text, with its text in a TxO record, and a line for each arrow, placed and drawn as in xlsx.

## What is not exported

Settings later formats have no place for: the workspace, the printer's own settings and the window's position on the
Mac's screen. A chart's shadows, and where Excel 1.x laid out its plot area, legend and titles: later Excel lays them
out again.

## Checks

The tests export every sample sheet in both formats and read each value back, and walk every .xls formula's tokens
to check their sizes and jumps. They export every sample chart, check that its package is complete and that each
chart element's children come in the schema's order, which Excel requires, and read back every series' name and
values.

LibreOffice 26.8 opened every exported worksheet in both formats and saved it again as xlsx. Its formulas read the
same as the export's, apart from how it writes numbers (`1E+020`) and references (`$A$2:$A$2` as `$A$2`, a whole row
of an .xls as `$A1:$IV1`), and apart from two limits of its own .xls reader: it reads every error constant but
`#N/A` as `#REF!`, it does not read Excel 4 macro commands, so the macro sheets could not be checked this way, and
it reads a table's deleted input as a reference to row 65,536. It draws the exported xlsx charts with their series,
labels, axes, text and arrows, and the .xls charts with their series, labels, axes, text and arrows; a series that
refers to another workbook draws only with `LinkChartSeries` off, as above. It reads an xlsx chart sheet's header,
footer, margins and orientation. It takes a chart sheet for landscape unless the file also says that the printer's
defaults apply, which the format leaves out as the default, so the export writes that for an upright page.

Excel 2.2 checks the .xls formulas against Microsoft's own conversion. It opened the distinct sample sheets with
formulas and saved them as BIFF2, which shares BIFF8's tokens and classes apart from their sizes
([BIFF2](Biff2.md#15-how-excel-22-converts-formulas)). Of the 196,687 formulas both files hold, 190,067 have the same
tokens, and every operand has the same class. The other 6,620 differ where BIFF8 or the export differs from BIFF2
on purpose:

- 6,249 call a function that BIFF8 calls with tFuncVar because later releases gave it optional arguments (HLOOKUP,
  VLOOKUP, WEEKDAY, TRUNC and six macro functions), where Excel 2.2 uses tFunc;
- 158 are array formulas whose IF skips Excel 1.00's recalculation cleared to flags `00` (spec §15.2), which BIFF8
  has no form for; the export writes the skips;
- 147 are IF and CHOOSE from Excel 1.00's WKS and Multiplan imports, which have no jump attributes; the export adds
  them;
- 36 refer to Excel 1.x's last row: a whole column, which the export runs to BIFF8's last row, or a cell in row
  16,384, which keeps its row;
- 30 call PRINTER.SETUP, which Excel 2.2 for the Macintosh lacks and saves as its value, and which BIFF8 has.

Excel 2.2 keeps 43 formulas that the export writes as values, copying their bytes: damaged formulas from Multiplan
imports (`=1 ABS(2)`, `=SUM()`), names a SYLK import refers to but the sheet does not have, array constants with
Excel 1.5's element type 255, and a SUM of 20 arguments. It could not convert 3 of the sheets, each for a formula that Excel 1.x itself left broken ([Testing](Testing.md#running-it-in-mame)).

Excel 2.2 also checks the .xls charts. It opened 1,390 of the 1,391 distinct sample charts and saved them as BIFF2,
whose chart records BIFF8 keeps with the same numbers. Compared record by record, 1,058 hold the same chart types
and options, series and references, axes, scales, tick marks, titles, labels, legend and formats as the export.
The others differ where the export differs on purpose:

- Excel 2.2 keeps automatic patterns, colours and markers automatic, where the export writes the ones Excel 1.5
  draws, as the xlsx export does. Where a format is explicit, Excel 2.2 writes a filled marker white on black, an
  area whose two colours are the same with both in that colour, and a white axis line black; the export keeps what
  Excel 1.x draws, a filled marker in its colour, the area's background white and the axis line white.
- An overlay that shares the main chart's value scale shares its axes in the export, as Excel 1.x draws it;
  Excel 2.2 gives it axes of its own. An overlay on a pie, or a pie overlay, is left out, as in xlsx, and an
  overlay with no series is not written.
- A stacked column or bar chart has the overlap 100, where Excel 2.2 copies the file's (0 or −100), which Excel 1.x
  does not use for a stacked chart.
- The export marks a chart as varying by category only where Excel 1.x varies its colours: a pie, or a column or
  area chart of one series. Excel 2.2 copies the flag.
- A column chart's categories sit between its tick marks, a hidden axis has no tick marks, and the default legend
  has its frame.

Every one of the 1,390 charts has the same free text and the same number of arrows in Excel 2.2's save as in the
export. Excel 2.2 keeps them in BIFF2 records that later BIFF dropped: free text as a Text record linked to nothing,
and an arrow as record `0x102D`. Excel 2.2 measures their places in its own window, so they differ from Excel 1.x's
by up to 160 twips, and the comparison does not cover them.

[ECMA-376]: https://ecma-international.org/publications-and-standards/standards/ecma-376/
[MS-ODRAW]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-odraw/
[MS-XLS]: https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/
[MS-CFB]: https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/
