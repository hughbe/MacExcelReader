# MacExcelReader

[![NuGet](https://img.shields.io/nuget/v/MacExcelReader.svg)](https://www.nuget.org/packages/MacExcelReader)
[![CI](https://github.com/hughbe/MacExcelReader/actions/workflows/ci.yml/badge.svg)](https://github.com/hughbe/MacExcelReader/actions/workflows/ci.yml)

A fast .NET library for reading and writing Microsoft Excel 1.x for Macintosh documents, from Excel 1.00 (1985) to
Excel 1.5 (1988): worksheets (Finder type `XLBN`), macro sheets (`XLPG`) and charts (`MCBN`).

The file format was reverse-engineered from the code of Excel 1.00, 1.01, 1.03, 1.04, 1.06 and 1.5, and checked
by running files in Excel itself under an emulator. It is documented in full in the
[format specification](https://github.com/hughbe/MacExcelReader/blob/main/docs/Spec.md).

---

## Install

```sh
dotnet add package MacExcelReader
```

The library targets .NET 10. Its one dependency is [MacOSRoman](https://github.com/hughbe/MacOSRoman), which converts
Mac OS Roman text.

To convert documents without writing code, install the `macexcel` command (see [Converting documents](#converting-documents)):

```sh
dotnet tool install --global MacExcelReader.Tool
```

---

## Features

- **Exact round-trips.** Every sample, the 37 documents from Microsoft's Excel 1.00, 1.03 and 1.5 disks and 147
  files Excel saved in experiments, reads and writes back byte for byte: sheets and charts, version-17 and
  Excel 1.5's version-18 files. Fields the library does not model are kept as they are.
- **Cells.** Integers, numbers, text and formulas with their current values, number formats, alignment, bold
  and italic, borders and protection.
- **Formulas, both ways.** Decompile tokens to A1-style text and compile text back to tokens with
  `ExcelFormula.Parse`, as each release encodes them: token classes, `IF` and `CHOOSE` jumps, array formulas and
  constants, macro commands and dialog-box forms (`RUN?()`), names, external references, and every function
  Excel 1.00–1.5 knows with each release's argument rules. All 1,274 test formulas compile to the bytes Excel
  1.00, 1.03 or 1.5 gave them when re-entering them, except a whole-sheet range that Excel re-entered from
  shortened text, and so do all 206 name definitions in Microsoft's samples.
- **Number formats.** Decompile any format to its text, format values with it as Excel does (dates in the 1904
  date system, General, `###` in a narrow column), and compile text into a new format with
  `ExcelDocument.AddNumberFormat`, byte for byte as Excel 1.00 or 1.5 does.
- **Everything else in the file.** Calculation settings, column widths, fonts, protection and its password
  hash, defined names and macro shortcuts, external documents, windows and selections (frozen panes and
  gridline colours in Excel 1.5), page breaks and Page Setup.
- **Writing.** Create worksheets and macro sheets with Excel's defaults, or edit existing ones; only the cells
  you change are re-encoded. Values are checked as they are set against what a file can hold and what Excel
  itself would store, and defined names are kept in the order Excel searches them.
- **Charts.** Type and options, axes and scales, legend, titles, data labels, free text and arrows, point
  formats, overlay charts and the series data, in Microsoft Chart's 8-byte decimal numbers. Automatic axis
  scales are worked out as Excel 1.00 draws them, to the bit. `ChartDocument.CreateFromRange` charts a range of a
  sheet as Excel 1.00's New does: its series, names, categories, values and formats. `ChartPrinting` gives how
  Excel 1.00 prints a chart: the rectangle of the page it fills, the sizes its fonts print at, and the layout it
  prints with and the one COPY.CHART(2) leaves behind. `ChartRenderer.GetPrintedPicture` records the chart as the
  QuickDraw picture COPY.CHART(2) copies, byte for byte as Excel's, pies, areas and markers included, and
  `GetPrintedPage` the page it prints; `UpdateLayout` writes back what drawing a chart leaves, which gives back all
  406 charts Excel 1.00 saved, pies and overlays among them, byte for byte.
- **Drawing.** `ExcelRenderer` draws a sheet's window as Excel 1.00 shows it, as a one-bit picture or PNG, with
  the bitmap fonts of a System file you supply: headings, gridlines, cells laid out as Excel lays them out,
  borders, manual page breaks, the selection, split panes, Excel 1.5's frozen panes and the scroll bars, and sizes the System has no bitmap for stretched as the Mac Plus
  ROM stretches them, or the 512K Mac's 64K ROM. It matches 76 windows captured from Excel 1.00's screen pixel for pixel, two of them on the 64K ROM, 18 each from Excel 1.01, 1.03, 1.04, 1.06 and 1.5, split windows, page breaks and 24 sheets of random values included, and draws a
  window in about 0.2 ms whatever the sheet's size. `ChartRenderer` draws a chart's window the same way: axes,
  ticks, gridlines, labels, titles, legends, data labels, markers, columns, bars, areas, pies, overlays, drop and
  hi-lo lines, free text and arrows, with QuickDraw's lines, polygons and arcs. It matches all 114 chart windows
  captured from Excel 1.00 pixel for pixel, and all those captured from the later releases: 5 from the French 1.01,
  108 from 1.03, 8 each from 1.04 and 1.06, and 119 from 1.5. `ChartRenderer.RenderColour` draws a chart as Excel 1.5 does on
  a colour screen, its automatic series in Excel's colours in turn, and matches all 18 windows captured from MAME's
  Mac II at 256 colours pixel for pixel. `ExcelRenderer.RenderColour` draws a sheet's window in colour the same way, each value in its number format's colour and the gridlines and headings in the window's, and matches 18 windows captured from the Mac II pixel for pixel, italic in six fonts and a size the System has no bitmap for among them. Both take the screen's
  depth: at 16 colours they match 8 windows in the 4-bit table's colours, and at 4 greys and in black and white 16
  more, which Excel draws in black and white. `ExcelPrintPreview` splits a sheet into printed pages as Excel 1.00
  does and draws its Print Preview window, shrunk or full size: header and footer codes, margins, headings,
  gridlines (their dots placed by the upper left pane's pattern phase), manual breaks, print areas, print titles, text running on, the ImageWriter's papers, orientations
  and 50% reduction, and the LaserWriter's papers, as Excel 1.00, 1.03 and 1.5 each draw it. Each page's QuickDraw picture is the same byte for
  byte as the one Excel records, and the window matches 49 preview pages captured from Excel 1.00, 39 from 1.03 and
  42 from 1.5 pixel for pixel, and 19 from 1.5 on the Mac II's colour screen, 12 of them with the LaserWriter (Excel 1.5 prints every colour black and
  leaves white values out there as on the Mac Plus, and the Mac II's ROM stretches shrunk text, italic too, from its
  own width, at a scale it rounds). `GetPrintedPage` gives the page as the ImageWriter driver spools it when Excel
  prints, the same byte for byte as six pages Excel 1.00 printed. `ExcelTtyPrinter` prints a sheet as text for a TTY printer on a serial port, byte
  for byte as Excel 1.00, 1.03 and 1.5 sent it in 13 prints.
- **Workspaces.** Read and write "Resume Excel" files: the settings and the windows Excel reopens.
- **SYLK export.** `ExportSylk` writes a sheet as SYLK, byte for byte as Excel 1.00's or 1.5's Save As does,
  checked against 178 files the two exported. It allocates nothing per cell.
- **Opening other formats.** `Import` picks the reader as Excel's Open does, from the Finder type and the first bytes,
  and refuses what Excel 1.5 refuses. Every reader follows the release asked for: Excel 1.00, 1.03, 1.04 and 1.5's
  imports of the same 261 files match ours cell for cell, but for Excel's bugs, NOW, RAND and memory it reads, with
  Excel 1.5's Lotus reader (WK1 files, 39 more functions, range names) ported from its code.
- **Text import.** `ImportText` reads a text file as Excel 1.00's Open does: tab-separated fields read as typed, formulas
  compiled and worked out, and every quirk of its quotes, line ends and limits. It matches Excel's import of 54 files,
  Excel's own text exports and probes of each rule among them, cell for cell.
- **SYLK import.** `ImportSylk` reads a SYLK file as Excel 1.00's Open does: R1C1 formulas, arrays, tables, copies,
  number formats, styles, widths, names and links, the table's margin and the errors Excel reports. It matches
  Excel's import of 112 files, its 84 SYLK exports and 28 probes, cell for cell, but for three cells where Excel's
  compiler does something not yet understood and one Excel bug.
- **WKS import.** `ImportWks` reads a Lotus 1-2-3 worksheet as Excel 1.00's Open does: cells, formats, widths,
  protection and range names, and Lotus's formulas translated into Excel's with the parentheses Excel adds, its
  harmless extra ones included, but not the one it can drop, which would change what the formula reads as. It matches
  Excel's import of 36 files, its 11 WKS exports and 25 probes, cell for cell, but for that parenthesis, the cells
  where Excel reads memory past a record, and RAND.
- **Multiplan import.** `ImportMultiplan` reads a Multiplan document as Excel 1.00's Open does: constants, formulas
  translated into Excel's, formats, alignments, widths, names, protection and copies from other documents. With no
  Multiplan file to hand, it was checked against Excel 1.00's import of 38 files built from Excel's code, and 11 of
  them in Excel 1.5, cell for cell, but for two formulas that read an operand left over in memory.
- **Text and WKS export.** `ExportText` and `ExportWks` write a sheet as Excel 1.00's or 1.5's Save As writes text
  and Lotus 1-2-3 WKS, byte for byte, formulas translated into Lotus's (checked against Excel's exports of every
  1.00 and 1.5 function, operator and format).
- **xlsx and xls export.** `ExportXlsx` and `ExportXls` write a sheet as a workbook today's Excel opens: .xlsx (.xlsm
  for a macro sheet) or Excel 97–2003 .xls, with formulas, arrays, tables, formats, names, links, windows and Page
  Setup. `ChartDocument.ExportXlsx` and `ExportXls` write a chart as a chart sheet with its series, axes, labels,
  text and colours, and a sheet's workbook can carry its charts. Of the 196,000 formulas in the samples, all but 122 carry over as formulas. LibreOffice reads the
  exported worksheets back to the same formulas, and the .xls formulas match Excel 2.2's own conversion of the
  samples to BIFF2 wherever BIFF8 allows, as the .xls charts match its conversion of the sample charts.
- **Clipboard.** `CopyToClipboard` makes what Excel 1.00 or 1.5 writes to the Mac's clipboard for copied cells, its
  `TEXT`, `VALU` and `LINK` byte for byte, and `Paste` pastes the Mac's clipboard into a selection as Excel's Paste
  does, cell for cell (checked against the desk scrap and pastes Excel made under MAME).
- **Languages.** `ExcelLanguage` holds the words a translated Excel reads and writes: function names, TRUE and FALSE,
  errors, format letters, R1C1 letters, array punctuation, built-in names and formats, and header codes. The French
  1.01's is built in and checked against its entries, GET.FORMULA and text exports; `FromResources` reads any Excel
  1.0x application's own, and every method that reads or writes text takes one: formulas, values and formats, the
  calculator and macro runner, the sheet and chart renderers, the exports, imports and clipboard. A language can carry
  the Mac's international settings (`ExcelInternational`, read from a System file): the decimal point, separators,
  currency, date order and month names that Excel 1.01 and later type, show and export with, checked against Excel on
  French Systems.
- **Malformed input.** Reading it only ever raises `ExcelFormatException`, checked by fuzzing the samples with
  hundreds of thousands of random corruptions.

---

## Quick start

### Read a sheet

```csharp
using MacExcelReader;

var document = ExcelDocument.Load("Expenses");   // the file's data fork

// Cells are read straight from the file: walking them allocates nothing.
foreach (var cell in document.Cells.NonEmptyCells)
{
    Console.WriteLine($"{cell.Address}: {ExcelValueFormatter.FormatCell(cell, document)}");
}

ExcelValue value = document.Cells["C11"].Value;   // a number, text, TRUE/FALSE, an error, or empty
Console.WriteLine(value);                         // 1000
Console.WriteLine(document.Cells["B19"].Formula?.ToText(document));
```

### Sum a large sheet without allocating

```csharp
double total = 0;
foreach (var cell in document.Cells.NonEmptyCells)
{
    if (cell.TryGetNumber(out double value))
    {
        total += value;
    }
}
```

### Write a sheet

```csharp
var sheet = ExcelDocument.CreateWorksheet();
sheet.Cells["A1"].SetText("Total");
sheet.Cells["A2"].SetValue(1234.5);
sheet.Cells["A2"].NumberFormat = sheet.AddNumberFormat("#,##0.00 \"DM\"");
sheet.Cells["A2"].Bold = true;

var formula = ExcelFormula.Parse("=A2*2");
formula.SetResult(2469);   // the value Excel shows until it recalculates
sheet.Cells["A3"].SetFormula(formula);

sheet.Save("Totals");   // give the file Finder type sheet.FinderType ("XLBN") and creator "XCEL"
```

### Read a chart

```csharp
using MacExcelReader.Charts;

var chart = ChartDocument.Load("Chart1");
Console.WriteLine($"{chart.MainChart.Type}, legend {chart.MainChart.LegendPosition}");
foreach (var series in chart.Series)
{
    Console.WriteLine($"{series.Name}: {string.Join(", ", series.Values)}");
}
```

The [usage guide](https://github.com/hughbe/MacExcelReader/blob/main/docs/Usage.md) covers the whole API.

---

## Documentation

| Document | What it covers |
|----------|----------------|
| [Usage guide](https://github.com/hughbe/MacExcelReader/blob/main/docs/Usage.md) | The library's API, with examples |
| [Format specification](https://github.com/hughbe/MacExcelReader/blob/main/docs/Spec.md) | The file format, byte by byte, with the code of each Excel release it comes from |
| [How Excel 1.x displays a sheet](https://github.com/hughbe/MacExcelReader/blob/main/docs/Display.md) | How Excel formats values, fits them into cells and draws the window, pixel by pixel |
| [How Excel 1.x exports SYLK](https://github.com/hughbe/MacExcelReader/blob/main/docs/Sylk.md) | What Excel's Save As writes for the SYLK type, byte for byte |
| [How Excel 1.x exports text](https://github.com/hughbe/MacExcelReader/blob/main/docs/Text.md) | What Excel's Save As writes for the Text type, byte for byte |
| [How Excel 1.x uses the clipboard](https://github.com/hughbe/MacExcelReader/blob/main/docs/Clipboard.md) | What Copy writes to the Mac's clipboard for other programs, and how Paste reads it back |
| [How Excel 1.x opens other formats](https://github.com/hughbe/MacExcelReader/blob/main/docs/Import.md) | How Excel's Open picks a reader for SYLK, text, WKS and Multiplan files, and what each reader makes of each field, record and byte |
| [Export to xlsx and xls](https://github.com/hughbe/MacExcelReader/blob/main/docs/Export.md) | How a document carries over to Excel's later formats, and what cannot |
| [How Excel 1.x exports WKS](https://github.com/hughbe/MacExcelReader/blob/main/docs/Wks.md) | What Excel's Save As writes for the WKS (Lotus 1-2-3) type: records, formats and formula translation |
| [Testing in a real Excel](https://github.com/hughbe/MacExcelReader/blob/main/docs/Testing.md) | The harness that runs files in Excel, headless under MAME or by hand in Mini vMac, and every experiment's results |
| [Excel bugs and quirks](https://github.com/hughbe/MacExcelReader/blob/main/docs/ExcelBugs.md) | Excel's own bugs and oddities found along the way |
| [Excel 1.x and BIFF2](https://github.com/hughbe/MacExcelReader/blob/main/docs/Biff2.md) | How the format differs from BIFF2, Excel 2.x's format |
| [How Excel 1.x calculates](https://github.com/hughbe/MacExcelReader/blob/main/docs/Calculation.md) | What Excel 1.00 calculates, measured: arithmetic, functions, dates, text and errors |

---

## Performance

Reading is lazy:
- `Read` builds no cell objects; the grid is attached to the file's cell table.
- A cell is created when first accessed, and its text or formula is decoded when first read.
- Saving copies unchanged cells byte for byte, whether or not they were read.
- Reading is thread-safe: many threads can read, format and render one document at once.

Measured with BenchmarkDotNet (`benchmarks/`) on an Apple Silicon Mac with .NET 10. "Large" is a generated 2,000 × 20 sheet: 40,000 cells mixing integers, numbers, text and formulas.

| Operation | Time | Allocated |
|-----------|-----:|----------:|
| Read Expenses (15 KB, 988 cells) | 0.75 µs | 17 KB |
| Read DB.FORM (24 KB, 433 cells, 275 formulas) | 2.1 µs | 30 KB |
| Read large sheet | 36 µs | 849 KB |
| Read large sheet, `copyData: false` | 0.32 µs | 1.8 KB |
| Read large sheet, `copyData: false`, and sum every number via `NonEmptyCells` | 140 µs | 1.8 KB |
| Read large sheet and create every cell object (`GetCell`) | 1.35 ms | 3.5 MB |
| Read and re-save Expenses unchanged | 3.0 µs | 32 KB |
| Read Expenses with `copyData: false` and write it to a stream | 2.3 µs | 1.8 KB |
| Read and re-save the large sheet unchanged | 145 µs | 1.7 MB |
| Read the large sheet, change one cell and re-save it | 0.89 ms | 1.7 MB |
| Read DB.FORM and decompile all 275 formulas | 46 µs | 101 KB |
| Format every DB.FORM cell for display, as strings | 12.5 µs | 20 KB |
| Format every DB.FORM cell for display, into a span (`TryFormatCell`) | 12.7 µs | 0 B |
| Export DB.FORM as SYLK to a stream | 66 µs | 120 B |
| Parse `=IF(A1>0,SUM($A$1:$A$5)*2,-1)` | 0.72 µs | 152 B |
| Parse all 275 DB.FORM formulas from text | 79 µs | 35 KB |

The 849 KB when reading the large sheet is the copy of the input; pass `copyData: false` to avoid it. Parsing allocates only the formula it returns.

Displaying values allocates only the strings it returns, and nothing through the span forms
(`ExcelValueFormatter.TryFormatCell`, `ExcelNumberFormat.TryFormat`, `ExcelValue.TryFormat`,
`ExcelFormula.TryFormatText`): formatting every cell of DB.FORM that way allocates 0 bytes.

Before the lazy design, reading Expenses took 36 µs (192 KB) and the large sheet 3.4 ms (7.6 MB).

Saving a document whose cells are unchanged copies its cell data in one piece only when the data is packed, each
record straight after the one before, as Excel's Open needs (spec §9). Checking that walks the cell table once and
measures a formula's fix-ups only where the next record does not follow its fixed part.

Run them yourself:

```sh
dotnet run -c Release --project benchmarks -- --filter '*'
```

---

## Converting documents

`macexcel convert` converts Excel 1.x documents to workbooks that Excel opens today. A worksheet becomes an .xlsx
workbook, a macro sheet an .xlsm workbook, and a chart a workbook of one chart sheet. With `--format xls` they
become Excel 97–2003 .xls workbooks. It takes files, folders and names with `*` or `?`, writes each workbook
beside its document or to the folder `--output` names, and lists what each conversion could not carry over,
such as a formula written as its value.

It also finds the documents inside the files Mac documents usually arrive in: MacBinary, BinHex and AppleSingle
files, Disk Copy 4.2 and raw HFS or MFS disk images, and StuffIt archives, including a disk image inside an
archive. A document inside one of these is recognised by its contents or by its Finder type. The workbooks from a
disk image or archive go in a folder named for it, which keeps its folders, so `Excel.dsk` gives `Excel/…`.

```sh
macexcel convert Expenses
macexcel convert "Excel 1.04.dsk" Sampler.sit --output Converted
macexcel convert "Old disk" --recursive --output Converted --attach-charts
macexcel convert "Old disk/*" --format xls --report report.csv
```

| Option | What it does |
|--------|--------------|
| `-f`, `--format <xlsx\|xls>` | The format to write: xlsx (the default) or Excel 97–2003 xls |
| `-o`, `--output <folder>` | Writes the workbooks to this folder instead of beside each document |
| `-r`, `--recursive` | Converts the documents in the folders' subfolders too, keeping the subfolders under `--output` |
| `--attach-charts` | Puts each chart into the workbook of the sheet it plots when that sheet is converted too |
| `--no-chart-links` | Gives chart series from other documents only their values, for LibreOffice and Numbers |
| `--overwrite` | Replaces workbooks that already exist; without it, they are kept and the document is not converted |
| `--report <file>` | Writes every document's result and issues to a CSV file |

A workbook takes its document's name with the new extension, so `Expenses` becomes `Expenses.xlsx`; an
extension such as `.xls` that a PC gave the document is replaced. Files in a folder that are not Excel 1.x
documents are skipped. The command exits with 0 when every document was converted, 1 when one or more could not
be (a damaged file, or a workbook that already exists), and 2 when the command line is wrong. The issues are the
ones `ExportXlsx` and `ExportXls` report, described in
[Exporting](https://github.com/hughbe/MacExcelReader/blob/main/docs/Export.md).

---

## Dumper

`dumper` is a command-line tool for inspecting files. It accepts worksheets, macro sheets and charts.

| Command | What it shows |
|---------|---------------|
| `info <file>` | A summary: kind, size, cell counts, names, protection |
| `cells <file> [-r A1:D20] [--all]` | Every non-empty cell with its displayed value, format, style and formula |
| `cell <file> <address>` | Everything about one cell: value, date, formats, flags, formula, result, raw bytes and a token-by-token breakdown |
| `parse <formula> [-f file] [--name] [--array] [--excel 1.5]` | Compile formula text and show the tokens Excel would store |
| `sheet <list> <output> [--split N] [--excel 1.5] [--type]` | Build sheets from a formula list (`tests/Data`), for testing formulas in Excel; `--type` has Excel 1.00 type each formula in A1 text instead |
| `excel-test experiment <files...> -o <dir>` / `pack` / `run` / `check` / `files` | Test files in a real Excel under an emulator (`experiment` and `run`: Excel 1.00 to 1.5, and 2.2, in MAME, headless, with `--excel`; `experiment` packs, runs and checks any number of files and reports each command's result; a `FILE.type` has `run` type formulas into a file as a person would; `files` lists or copies out a floppy image's files): see [Testing in a real Excel](https://github.com/hughbe/MacExcelReader/blob/main/docs/Testing.md) |
| `names <file>` | Defined names, command shortcuts and definitions |
| `export <file> [-o out.csv] [--tsv] [--formulas] [--raw] [-r range]` | The sheet as CSV or TSV: displayed values, raw values or formulas |
| `json <file> [-o out.json] [--empty]` | The whole document as JSON |
| `sylk <file> [-o out.slk] [--excel 1.5]` | The sheet as SYLK, as Excel 1.00 (or 1.5) exports it |
| `convert <file> [-o out.xlsx] [--format xlsx\|xls] [--sheet NAME] [--chart FILE]... [--no-chart-links]` | The sheet as an .xlsx (.xlsm) or .xls workbook, or a chart as an .xlsx workbook, with what it could not carry over |
| `render <file> --system <disk or rsrc> [-o out.png] [--no-frame] [--scale N] [--rom 64K\|MacII] [--colour [--depth 1\|2\|4]]` | The sheet's or chart's window drawn as Excel 1.00 shows it, or with `--colour` as Excel 1.5 shows it on a colour screen (`--depth` its bits a pixel, 8 by default), as a PNG, with the fonts of a System file (Excel 1.00's Data disk image or Excel 1.04's HFS disk works) |
| `render <file> --pages` / `render <file> --preview N --system <disk or rsrc>` | The pages a sheet prints on, or the Print Preview window for page N, as a PNG (`--excel` for the release, `--screen 640x480` for a Mac II) |
| `render <file> --tty [-o FILE]` | The text a TTY printer gets: the lines, or the bytes sent to the serial port |
| `dump <file>` | Everything: header, settings, column widths, external references, names, windows, page breaks, print setup and cells |
| `workspace <file>` | A workspace ("Resume Excel", type XLIN) file: settings and the windows it reopens |
| `layout <file>` | Where each part of the file lies: header, code segments, state block and all eight sections |
| `chart <file>` | A chart file: charts, axes, scales, text objects and series data |
| `newchart <type> <output>` | Build a chart with the library, for testing in Excel |

```sh
dotnet run --project dumper -- cell "tests/Samples/Excel 1.00/REPLACE" B27
dotnet run --project dumper -- export "tests/Samples/Excel 1.00/Expenses" -r A10:D20
dotnet run --project dumper -- parse '=IF(A1>0,SUM(A1:A3),-1)'
```

---

## Limitations

- **Calculation leaves out Excel's bugs.** `ExcelCalculator` works out formulas as Excel 1.x does: of the formulas Excel
  calculated in the samples, 111,540 of 111,586 come out bit for bit, 42,054 random ones and 63,233 of a sweep of every
  function's arguments in Excel 1.00, 1.01, 1.03, 1.04 and 1.5 among them, and the other 46 are Excel's own bugs (lookups that read memory, a byte TEXT
  leaves on the stack, PPMT, SORT, a flag LOGEST leaves set) but one, a CELL that reads the test harness's window. It works out every function of Excel 1.00 and 1.5, array formula, table, link to
  another document and function macro (RAND from Excel's own generator, NOW from a clock you can set, linked
  documents from a resolver you give it). Command macros run with `ExcelMacroRunner` (SELECT, FORMULA,
  DEFINE.NAME, the editing and formatting commands, FONT, COLUMN.WIDTH, PASTE.SPECIAL, DATA.SERIES, CREATE.NAMES, SORT, TABLE, FORMULA.GOTO,
  FORMULA.FIND, the database, file, window and print commands (PRINT handing the host the pages Excel prints, a chart's included), Excel 1.5's SPLIT and FREEZE.PANES, NEW(2) charts, and Excel's settings, UNDO, the control commands, Excel 1.00's macro functions and Excel
  1.5's loops, GET.CELL, GET.DOCUMENT, GET.WINDOW, REFTEXT, TEXTREF, INDIRECT and DIALOG.BOX, answered by the host as INPUT and ALERT are), and the differences are listed in `tests/Data/calc-differences.txt`. A sweep of
  every macro command and macro-sheet function it can run, each argument given 57 values, 5,260 formulas in Excel 1.00
  and 6,535 in 1.5, agrees with what Excel saved but where a run stops at TABLE with one argument, which reads memory, and so do 4,000 random macro commands run one after another, in
  2,000 of each release, but for Excel 1.00's INSERT on hidden columns, which reads memory too
  (`tests/Data/macro-differences.txt`), and a sweep of the chart commands with a chart in front, 1,036 formulas in
  Excel 1.00 and 1,299 in 1.5, agrees in every cell and every chart it saves. Set
  `document.State.RecalculationState = ExcelRecalculationState.Needed` to have Excel recalculate the sheet when
  it opens it.
- **Formulas from pre-release builds.** Of the 1,282 formulas in Microsoft's samples, 1,243 recompile to the
  stored bytes. The other 39 were compiled by builds before the releases (the 1.00 disk's macro sheets and two
  of the 1.5 samples) and encode a few things differently; they still decompile correctly
  ([spec §2.3 and §15.4](https://github.com/hughbe/MacExcelReader/blob/main/docs/Spec.md)).
- **Display.** `ExcelValueFormatter.FormatCell(cell, document)` gives the text Excel turns a value into.
  `FormatCell(cell, document, column)`, `LayoutCell` and `GetRowMetrics` follow how Excel 1.00 and 1.5 draw it
  (pass `ExcelVersion.Excel103` for 1.03's one difference), in
  pixels of the sheet's font at any size, under Excel 1.00's System (every sample uses Geneva 10), where a family
  the System lacks is measured in Geneva as Excel does, or under any System whose fonts you load
  (`ExcelDocument.Fonts`). `LayoutCell` gives each value its number format's colour, and every call takes the
  language and the System's separators to write text with (`ExcelLanguage.WithSystem`).
- **Export to later formats.** Of the 196,000 formulas in the samples, 122 are written as their values, nearly all
  from damaged files and imports: calls with more arguments than the function takes, tokens that do not form one
  expression, references to names that do not exist, and array constants with element types no later format has. An active-sheet reference (`=!A1`) is kept on a macro sheet and written as its value on
  a worksheet. A chart loses an overlay on a pie or a pie overlay, which later formats cannot combine with another
  chart, and the free text and arrows of a chart that has never been drawn, whose places are not known. Later Excel
  lays out the plot area, legend and titles again ([Export](https://github.com/hughbe/MacExcelReader/blob/main/docs/Export.md)).
- **One writer at a time.** Any number of threads can read a document at once, but none of them may change it
  meanwhile, and saving a changed document counts as a change (it sorts the names and sizes the grid).
- **Empty embedded code.** New documents carry empty copies of the code segments every Excel document embeds.
  No released Excel reads them ([spec §4.1](https://github.com/hughbe/MacExcelReader/blob/main/docs/Spec.md)), so this only matters to a build with a
  different code signature reading the file through a link.

Files the library writes have been opened and re-saved in Excel 1.00, 1.03, 1.04, 1.06 and 1.5 in the
[experiments](https://github.com/hughbe/MacExcelReader/blob/main/docs/Testing.md), including charts built from scratch.

---

## Building and testing

```sh
dotnet build
dotnet test
```

The tests run over the samples in `tests/Samples`, in a folder for each release that saved them, and over the
formula and number-format lists in `tests/Data`. Files Excel saved in experiments are named for what they show,
and `tests/ExperimentTests.cs` checks each one.

### Releasing

Push a version tag, such as `v1.0.0`. The Release workflow builds and tests that commit, packs the library and
the `macexcel` tool with the tag as the version and publishes both to nuget.org with NuGet Trusted Publishing.

---

## License

MIT; see [LICENSE](https://github.com/hughbe/MacExcelReader/blob/main/LICENSE).
