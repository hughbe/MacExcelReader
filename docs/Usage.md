# MacExcelReader usage guide

This guide walks through the library's API. For the file format itself, see [Spec.md](Spec.md).

- [Files and Finder types](#files-and-finder-types)
- [Opening a document](#opening-a-document)
- [Reading cells](#reading-cells)
- [Displaying values](#displaying-values)
- [Formulas](#formulas)
- [Names and external references](#names-and-external-references)
- [Sheet settings, protection and printing](#sheet-settings-protection-and-printing)
- [Creating and editing documents](#creating-and-editing-documents)
- [Charts](#charts)
- [Performance](#performance)
- [Errors](#errors)
- [Inspecting files](#inspecting-files)

---

## Files and Finder types

Excel 1.x documents are classic Macintosh files. Everything the library needs is in the **data fork**; the
resource fork is empty. The Finder type says what the file is:

| Finder type | Creator | Contents | Class |
|-------------|---------|----------|-------|
| `XLBN` | `XCEL` | Worksheet | `ExcelDocument` |
| `XLPG` | `XCEL` | Macro sheet | `ExcelDocument` |
| `MCBN` | | Chart | `Charts.ChartDocument` |

The library reads a document's data fork. If your files are inside disk images or archives, the `macexcel` tool
opens them for you; in code, extract the data fork first, for example with
[HfsReader](https://github.com/hughbe/HfsReader), [MfsReader](https://github.com/hughbe/MfsReader),
[StuffItReader](https://github.com/hughbe/StuffItReader), [MacBinaryReader](https://github.com/hughbe/MacBinaryReader),
[BinHexReader](https://github.com/hughbe/BinHexReader) or [AppleSingleReader](https://github.com/hughbe/AppleSingleReader).
The table's codes are named in the library: `ExcelDocument.WorksheetFinderType`, `ExcelDocument.MacroSheetFinderType`,
`ChartDocument.FinderType` and `ExcelDocument.FinderCreator`. When writing, give the file the Finder type from
`ExcelDocument.FinderType` and creator `ExcelDocument.FinderCreator` so the Finder opens it in Excel.

You can tell the two formats apart from the first two bytes: `53 27` for worksheets and macro sheets,
`01 8C` for charts.

Text in the documents is Mac OS Roman. The library converts it with the
[MacOSRoman](https://github.com/hughbe/MacOSRoman) package, using Apple's current table, in which byte 0xDB is the euro
sign. To convert text yourself the same way, pass `ExcelDocument.TextVariant`:

```csharp
string text = MacRoman.GetString(bytes, ExcelDocument.TextVariant);
byte[] encoded = MacRoman.GetBytes(text, ExcelDocument.TextVariant);
```

## Opening a document

```csharp
using MacExcelReader;

var document = ExcelDocument.Load("Expenses");          // from a path
var fromBytes = ExcelDocument.Read(bytes);              // copies the array
var fromStream = ExcelDocument.Read(stream);
var noCopy = ExcelDocument.Read(bytes, copyData: false); // you hand the array over
var later = await ExcelDocument.LoadAsync("Expenses");   // ReadAsync, SaveAsync and WriteAsync too
```

`Read(byte[])` copies the bytes so you can reuse the array. Pass `copyData: false` to skip the copy; the
document reads cells from the array lazily, so you must not change it afterwards.

`document.Kind` is `Worksheet` or `MacroSheet`. `ChartDocument` and `ExcelWorkspace` have the same `Load`, `Read`
(bytes, span or stream), `ReadAsync`, `Save`, `Write` and `WriteAsync` methods.

## Reading cells

The grid is dense: every position inside `Cells.RowCount` × `Cells.ColumnCount` is a cell. Rows and columns
are zero-based; addresses use A1 notation.

```csharp
var cell = document.Cells["B19"];          // same as document.Cells[18, 1]
var maybe = document.Cells.Find("Z99");  // null outside the grid; never grows it

switch (cell.Type)
{
    case ExcelCellType.Integer: ushort i = cell.IntegerValue; break;
    case ExcelCellType.Number:  double d = cell.NumberValue; break;
    case ExcelCellType.Text:    string s = cell.TextValue; break;
    case ExcelCellType.BooleanOrError:
        if (cell.IsError) { ExcelError e = cell.Error; } else { bool b = cell.BooleanValue; }
        break;
    case ExcelCellType.NumericFormula:
    case ExcelCellType.Formula: var f = cell.Formula!; break;
}

ExcelValue value = cell.Value;   // a number, text, TRUE or FALSE, an error, or empty
switch (value.Kind)
{
    case ExcelValueKind.Number:  double n = value.Number; break;
    case ExcelValueKind.Text:    string t = value.Text; break;
    case ExcelValueKind.Boolean: bool b = value.Boolean; break;
    case ExcelValueKind.Error:   ExcelError e = value.Error; break;
}

Console.WriteLine(value);   // as Excel shows it with General: 12.5, TRUE, #N/A
```

`ExcelValue` is a struct, so reading a value does not allocate, apart from decoding text. Numbers, text and TRUE or
FALSE convert to it implicitly, and errors through `ExcelValue.FromError`:

```csharp
cell.SetValue(12.5);
cell.SetValue("Total");
cell.SetValue(ExcelValue.FromError(ExcelError.NotAvailable));
```

`Integer` cells hold whole numbers from 0 to 65535; Excel stores a typed whole number in that range this way to
save space, and a negative one as a number. `BooleanOrError` cells hold a TRUE, FALSE or error typed into the
cell. Use `TryGetNumber` to treat
integers, numbers and numeric formulas alike, without allocating:

```csharp
if (cell.TryGetNumber(out double number)) { ... }
```

Each cell also has its formatting: `NumberFormat` (0–63; 0–18 are built in), `Alignment`, `Bold`, `Italic`,
`LeftBorder`/`RightBorder`/`TopBorder`/`BottomBorder`, and protection flags `IsLocked` and `IsHidden`.

### Iterating

`NonEmptyCells` gives each cell with a value as an `ExcelCellRef`: a lightweight view read straight from the
file, with the cell's address, type, value and formatting. A `foreach` over it allocates nothing; LINQ works too.

```csharp
foreach (var c in document.Cells.NonEmptyCells)
{
    if (c.TryGetNumber(out double v)) total += v;
    ExcelValue value = c.Value;
    ExcelCell full = c.GetCell();   // to change the cell, or read its formula
}

int count = document.Cells.CountNonEmpty();
ExcelCellType type = document.Cells.GetCellType(5, 2);   // without creating the cell

Span<char> buffer = stackalloc char[255];                // text is at most 255 characters
foreach (var c in document.Cells.NonEmptyCells)
{
    if (c.TryGetText(buffer, out int length)) Use(buffer[..length]);   // text without a string
}
```

The indexer `document.Cells[row, column]` takes rows 0–16383 and columns 0–255 and creates the cell; `Find`
returns null outside the grid instead.

## Displaying values

`ExcelValueFormatter` formats values the way Excel shows them, through the tokens of their number format. Pass the
document so it can use the sheet's own formats (index 19 and up). `GetNumberFormat` finds a cell's format as Excel
opens it, renumbering indices from a file that counts other than 19 built-in formats (`GetOpenedFormatIndex`), and
gives null for an index past the document's formats, whose number Excel shows blank. The French Excel 1.01, the only
1.01, has its own built-in currency and date formats, among the rest of its language ([Languages](#languages)); pass
`ExcelVersion.Excel101`, or an `ExcelLanguage`, to `GetNumberFormat`, `ExcelValueFormatter.Format` or the renderers
to show a file as it does:

```csharp
string shown = ExcelValueFormatter.FormatCell(cell, document); // "1/1/84", "$1,000 ", "22-17-023"…
string drawn = ExcelValueFormatter.FormatCell(cell, document, column: 2); // fitted to column C: "1.2E+08", "####"…
ExcelNumberFormat format = document.GetNumberFormat(cell.NumberFormat)!;
string text = format.ToText();                                 // "00-00-000", as the Format Number dialog shows it
string fmt = ExcelNumberFormat.BuiltIn[10].ToText();         // "m/d/yy"
string fr = ExcelLanguage.French.BuiltInFormats[5].ToText();  // "#,##0 $;-#,##0 $", the French 1.01's
string euros = ExcelValueFormatter.Format(-2, 5, document, ExcelVersion.Excel101); // "-2 $"
DateTime date = ExcelValueFormatter.ToDateTime(29220);        // 1984-01-01
double serial = ExcelValueFormatter.ToSerial(DateTime.Today);
```

Each has a `Try` form that writes into a span instead of returning a string, and allocates nothing:
`ExcelValueFormatter.TryFormatCell` and `TryFormat`, `ExcelNumberFormat.TryFormat`, `ExcelValue.TryFormat`,
`ExcelFormula.TryFormatText` and `ExcelDefinedName.TryFormatDefinitionText`. `ExcelValue`, `ExcelCellAddress` and
`ExcelRange` are `ISpanFormattable`, so interpolating them into a span allocates nothing either.

```csharp
Span<char> buffer = stackalloc char[512];
foreach (var c in document.Cells.NonEmptyCells)
{
    if (ExcelValueFormatter.TryFormatCell(c, document, buffer, out int length)) Write(buffer[..length]);
}
```

To draw a sheet as Excel 1.00 did, `LayoutCell` gives each cell's text, where it starts and the stretch of the
row it may cover, in pixels from the left edge of column A ([Display](Display.md)):

```csharp
if (ExcelValueFormatter.LayoutCell(document, row: 0, column: 1) is { } display)
{
    // For "General text spills right" in B1 of a sheet with 75-pixel columns: X 77, Width 121,
    // ClipLeft 75, ClipRight 224 — left aligned, 2 pixels in, running on over a blank C1.
}
```

Cells are measured with the standard font of Excel 1.00's System, whose metrics the library holds; a family that
System lacks is measured in Geneva at the same size, as Excel 1.00 does. To measure as Excel did under another System,
give the document that System's fonts:

```csharp
document.Fonts = MacFontSet.Load("System 3.2.rsrc");   // MacExcelReader.Rendering; Times, Helvetica and so on exactly
```

### Drawing a window

`ExcelRenderer` draws one of a sheet's saved windows as Excel 1.00 shows it: headings, gridlines, every visible
cell, borders, the selection and the scroll bars, with the window's frame if you want it. It needs the System's
bitmap fonts, which the library does not carry: load them from the resource fork of the System file Excel ran
under, such as the one on Excel 1.00's Data disk. The result is a one-bit `MonoBitmap`, which writes itself as a
PNG.

```csharp
var fonts = MacFontSet.Load("System/..namedfork/rsrc");    // or MacFontSet.FromResourceFork(bytes)
MonoBitmap picture = ExcelRenderer.Render(document, fonts, new ExcelRenderOptions { Title = "Expenses" });
File.WriteAllBytes("Expenses.png", picture.ToPng());
```

Only the rows and columns that show are laid out, so a window takes the same time whatever the sheet's size:
about 0.2 ms for `Expenses`, allocating little beyond the bitmap. Text in a size the System has no bitmap for
(Geneva 11, say) is stretched from another size as the Mac Plus's ROM does it. Excel 1.00 also ran on the 512K Mac's
64K ROM, which scales such a size differently (shorter rows in Geneva 11, for one): load the fonts for that ROM, and
measure the sheet with them too, to draw what it showed.

```csharp
var fonts64K = MacFontSet.Load("System/..namedfork/rsrc", MacRom.Rom64K);
document.Fonts = fonts64K;                                  // its rows and text widths
MonoBitmap on512K = ExcelRenderer.Render(document, fonts64K);
```

`RenderColour` draws the window as Excel 1.5 shows it on a colour screen: each value in its number format's colour
and the gridlines, borders and headings in the window's `GridlineColor`. Its `depth` is the Mac II screen's bits a
pixel, 8 (256 colours, `ColourBitmap.DefaultDepth`) by default: at 4 Excel draws the same pixels, which
`ColourBitmap.ScreenRgb(colour, 4)` gives in the 16-colour table's colours, and at 2 and 1 it draws in black and white,
as `Render` does for Excel 1.5. A cell's colour is also in its layout, and a number format gives the colour of the
section a value takes:

```csharp
ColourBitmap colour = ExcelRenderer.RenderColour(document, fonts, new ExcelRenderOptions { Title = "Budget" });
ColourBitmap sixteen = ExcelRenderer.RenderColour(document, fonts, depth: 4);   // sixteen.Depth is 4
ExcelColor? red = ExcelValueFormatter.LayoutCell(document, 1, 2, ExcelVersion.Excel150)?.Color; // [red]-0 on -5
ExcelColor? blue = format.GetColor(1234);          // [blue]#,##0;[red]-#,##0: Blue, and Red for -1234
ExcelColor? text = format.GetTextColor();          // a text section's colour, or null
```

`ChartRenderer` draws a chart's window the same way, at the size it was saved, laid out as Excel saved it:

```csharp
var chart = ChartDocument.Load("Sales Chart");
File.WriteAllBytes("Sales Chart.png", ChartRenderer.Render(chart, fonts, title: "Sales Chart").ToPng());
// As Excel 1.03 draws it under System 3.2: an automatic title in Geneva 10, and a zoom box.
var as103 = ChartRenderer.Render(chart, fonts103, title: "Sales Chart", version: ExcelVersion.Excel103);
// As Excel 1.5 draws it on a Mac II at 256 colours: areas, series, markers, lines and text in their colours, and
// automatic series in Excel's colours in turn. Each pixel is one of the eight ExcelColor values.
ColourBitmap coloured = ChartRenderer.RenderColour(chart, fonts, title: "Sales Chart");
ExcelColor corner = coloured[10, 30];
int rgb = ColourBitmap.ScreenRgb(ExcelColor.Red);                    // 0xDD0000, as the Mac II shows red
File.WriteAllBytes("Sales Chart colour.png", coloured.ToPng());      // an indexed PNG of those eight colours
// At 16 colours (depth 4) the same pixels, red shown as 0xDD0806; at 4 greys or black and white (2, 1) in black and
// white, its PNG of those two colours.
ColourBitmap sixteenColours = ChartRenderer.RenderColour(chart, fonts, title: "Sales Chart", depth: 4);
int red16 = ColourBitmap.ScreenRgb(ExcelColor.Red, sixteenColours.Depth);
// A series format of 19 or more is a user format of the sheet the series come from, and format 63
// (ChartSeries.MixedFormats) each point's own cell's: give that sheet to format labels as Excel does while it is open.
chart.NumberFormatSource = ExcelDocument.Load("BREAKEVEN");
ExcelCellAddress? cell = chart.Series[0].GetPointCell(point: 2);     // the cell point 2's value comes from
bool found = chart.Series[0].TryGetCategoriesRange(out ExcelRange categories);   // R37C2:R37C3 as B37:C37
```

`ExcelPrintPreview` splits a worksheet or macro sheet into printed pages and draws them as Excel 1.00's Print
Preview does, with the sheet's print settings (or Page Setup's defaults and the ImageWriter's US Letter page when
it has none):

```csharp
foreach (ExcelPrintPage page in ExcelPrintPreview.GetPages(document))
{
    // page.Number, page.FirstRow..LastRow, page.FirstColumn..LastColumn, from 0, in the order Excel prints them
}

var options = new ExcelPrintPreviewOptions { Title = "Data:Expenses", Time = new DateTime(1986, 5, 1, 9, 30, 0) };
byte[] pict = ExcelPrintPreview.GetPagePicture(document, page: 1, options);     // a version 1 QuickDraw picture
byte[] printed = ExcelPrintPreview.GetPrintedPage(document, page: 1, options);   // as the ImageWriter spools it
MonoBitmap preview = ExcelPrintPreview.Render(document, fonts, page: 1, options); // the "Preview: Page 1" window
```

`Title` is what the header and footer's `&f` prints (Excel puts the volume in front of a file on another disk) and
`Time` what `&d` and `&t` print. `GetPagePicture` gives the page as Excel records it for Print Preview, in the
printer's dots, the same byte for byte, and needs no fonts; `GetPrintedPage` gives it as the ImageWriter driver
spools it when Excel prints, with fewer clips and nothing the clips hide. `Render` draws the screen from the window's title bar down, 512 × 323 pixels on a Mac Plus:
the page shrunk onto its sheet of paper and the Next and Cancel buttons, or with `FullSizeAt` set to a point on the
paper, the page full size as clicking it there shows it. The sheet's print area and print titles (the `Print_Area`
and `Print_Titles` names) apply. `Version` draws Excel 1.03's or 1.5's preview instead (1.5's has four buttons and gathers
borders into lines, and prints every colour black but leaves white values out); render those with the System 3.2
fonts they ran under. `ScreenWidth` and `ScreenHeight` draw the window on another screen than the Mac Plus's 512 × 342,
such as the Mac II's 640 × 480, where the paper is shrunk less; load the fonts with `MacRom.MacII` there, whose ROM
stretches shrunk text from its own width and starts italic half the descent further left (sheet windows too).

`ExcelTtyPrinter` prints a sheet as Excel does to a TTY printer, a printer on a serial port that Excel sends plain
text: the bytes, in Mac Roman, that go out of the port, with the print record's TTY margins, width, length and
printer message, or Excel's own settings when the sheet has none (docs/Display.md, "Printing to a TTY printer"):

```csharp
IReadOnlyList<ExcelPrintPage> lines = ExcelTtyPrinter.GetPages(document);       // in characters and lines
byte[] text = ExcelTtyPrinter.Print(document, options, copies: 1);               // the message, then every page
```

Lines end with a line feed and a carriage return and pages with a form feed and a carriage return, unless the printer
message chose others. `Version` gives Excel 1.5's output, where text does not run left.

Excel 1.x for Macintosh uses the **1904 date system**: serial 0 is 1 January 1904.

## Formulas

```csharp
var address = ExcelCellAddress.Parse("B20");
var formula = document.Cells[address].Formula!;
string text = formula.ToText(document);     // "=IF(NOT(B19),RETURN())"
ExcelValue result = formula.Result;         // the value Excel last calculated
string shown = formula.ToDisplayText(document, address);
                                            // as the cell shows it with formulas shown: "=RC[-1]+1" in R1C1 style,
                                            // an array formula or table without braces
string a1 = formula.ToDisplayText(document, address, ExcelReferenceStyle.A1);  // in a style of your choosing
```

`ExcelValueFormatter.FormatFormulaView` gives what any cell shows with formulas shown: that text for a formula, a
number in General, anything else as it is. Pass an `ExcelVersion` for Excel 1.5's formula bar, which shows a number in
a date or time format as a date and time (`1/2/1984  1:30:00 PM`); `ExcelValueFormatter.FormatEntry` gives that text
for a number alone.

Passing the document lets the decompiler resolve defined names and external documents. Formulas are stored
as **parsed expressions** (spec §15): reverse-Polish tokens closely related to BIFF2. You can walk them
without allocating:

```csharp
foreach (var token in FormulaTokens.Enumerate(formula.Expression))
{
    Console.WriteLine($"{token.Offset}: {FormulaTokens.GetName(token.Code)} ({token.Length} bytes)");
}
```

Array formulas decompile from the cell that holds the shared formula, as `{=TREND(B1:B5)}`; `IsArrayFormula`,
`IsSharedAnchor`, `SharedAnchor` and `SharedRange` describe the range.

Functions are identified by number (spec Appendix A). `ExcelFunctions.Get(n)` gives the name, argument
counts and types, flags (`IsMacroOnly`, `IsChartOnly` for SERIES, `HasDialogForm`, `IsVolatile`) and the release
that introduced it; `ExcelFunctions.Get(n, ExcelVersion.Excel150)`
gives a particular release's rules, and `ExcelFunctions.TryFindNumber("SUM", out int number)` goes the other way.

### Writing a formula

`ExcelFormula.Parse` compiles formula text into the tokens Excel would store:

```csharp
var formula = ExcelFormula.Parse("=IF(A1>0,SUM($A$1:$A$5)*2,-1)");
formula.SetResult(0);            // the value Excel shows until it recalculates
document.Cells["B1"].SetFormula(formula);
document.State.RecalculationState = ExcelRecalculationState.Needed;   // have Excel recalculate the sheet when it opens it
```

Excel does not recalculate the formulas it loads until something they depend on changes, so set the
recalculation state when you cannot work out the results yourself.

The leading `=` is optional. It supports:

- numbers, strings (`"say ""hi"""`), `TRUE`/`FALSE` and error values (`#N/A`, `#DIV/0!`, …);
- A1 references and areas with `$` for absolute parts, up to `IV16384`;
- the operators `: , % ^ * / + - & = <> < > <= >=`, with Excel's precedence, and parentheses;
- every Excel 1.x function and macro command, with argument counts checked against Excel's function
  table, and dialog-box forms of commands such as `RUN?()`;
- array constants (`{1,2;3,"x"}`);
- defined names and calls to user-defined function macros (`=MYMACRO(1,2)`, `='Other Sheet'!MACRO(1)`);
- external references (`Budget!A1`, `'My Budget'!A1`, `Budget!Total`) and the active sheet (`!A1`), which
  need a matching entry in `document.ExternalDocuments`, with the names used from it in that entry's
  `Names`. Pass `addExternalDocuments: true` to have `Parse` add what is missing, as Excel does when a formula
  naming it is typed (nothing is added if the text does not compile):

  ```csharp
  var formula = ExcelFormula.Parse("='My Budget'!Total*2", document, addExternalDocuments: true);
  ```

**Excel versions.** The encoding differs slightly between releases, and Excel 1.5 adds functions. Pass the
release the file is for; the default, `ExcelVersion.Excel100`, produces formulas every Excel 1.x reads:

```csharp
var formula = ExcelFormula.Parse("=LEFT(A1,3)", document, ExcelVersion.Excel150);
```

A formula that uses a function added after 1.03 raises the document's `FunctionCount`, which tells older
releases they cannot read it.

**Array formulas** cover a range of cells:

```csharp
document.SetArrayFormula(ExcelRange.Parse("C1:C5"), "{=B1:B5*2}");
```

**Tables** work out the formulas above and beside a range with each row's and column's value in the inputs, as the
TABLE command makes them:

```csharp
document.SetTable(ExcelRange.Parse("E11:J16"), rowInput: null, columnInput: ExcelCellAddress.Parse("X1"));
```

Pass the document whenever the formula uses names or external references; otherwise `null` is fine.
Invalid text raises `ExcelFormulaSyntaxException`, whose `Position` is the zero-based offset of the problem. So does
SERIES (`IsChartOnly`), which Excel compiles only in a chart's series formulas, never in a sheet's cells.

Name definitions store their indices inside the tokens, so they have their own entry point. They can also be
unions without parentheses (`=$A$1,$C$3`) and array constants:

```csharp
var name = new ExcelDefinedName("Totals");
name.SetDefinition("=$A$1:$A$5", document);
```

`SetDefinition(bytes, arrayConstants)` copies a definition from its tokens, with the values of the array constants in
it. Setting `Definition` alone clears the constants, which belonged to the definition it replaces.

A relative reference in a name is stored as an offset from the cell that uses the name, so it means something
only against a cell, as in Excel's Define Name dialog, which uses the active cell. Give that cell when setting or
reading such a definition; without one, A1 is used:

```csharp
var above = new ExcelDefinedName("Above");
above.SetDefinition("=B1", new ExcelCellAddress(1, 1), document);   // B2 active: the cell above
Console.WriteLine(above.GetDefinitionText(document, new ExcelCellAddress(9, 3)));   // D9
```

The rules the parser follows (token classes, `IF` and `CHOOSE` jumps, the `SUM` attribute, volatile and
memory-function tokens, and how they differ between releases) are in
[spec §15.4](Spec.md#154-how-excel-compiles-formula-text). To see what it produces:

```sh
dotnet run --project dumper -- parse '=COLUMNS(!DATABASE)' --file "tests/Samples/Excel 1.00/DB.FORM"
dotnet run --project dumper -- parse '=GET.DOCUMENT(1)' --excel 1.5
```

### Building tokens by hand

You can also build an expression yourself. The common tokens:

| Token | Bytes | Meaning |
|-------|-------|---------|
| `0x03`…`0x0E` | 1 | `+ - * / ^ & < <= = >= > <>` |
| `0x17 len text` | 2+ | String constant |
| `0x1E nn nn` | 3 | Integer constant |
| `0x1F` + 8 bytes | 9 | Number constant (big-endian double) |
| `0x23` + 7 bytes | 8 | Defined name; its 1-based index goes in the fix-ups |
| `0x25 r1 r1 r2 r2 c1 c2` | 7 | Area |
| `0x41 ff` | 2 | Function `ff` with its fixed argument count |
| `0x42 nn ff` | 3 | Function `ff` with `nn` arguments |
| `0x44 rr rr cc` | 4 | Cell reference. Row word: bit 15 relative row, bit 14 relative column. |

```csharp
// =AVERAGE($A$1:$A$5)*2: area rows 0–4 of column 0, AVERAGE (5) with 1 argument, integer 2, multiply.
var expression = new byte[] { 0x25, 0x00, 0x00, 0x00, 0x04, 0x00, 0x00, 0x42, 1, 5, 0x1E, 0, 2, 0x05 };
var formula = new ExcelFormula(expression);
```

A formula that uses a defined name passes the name's 1-based index as a fix-up word:
`new ExcelFormula(expression, fixups: [0x00, 0x03])`.

`ExcelFunctions.Get(n)` describes each function: its argument counts, the types it accepts and returns
(`ExcelValueTypes`), and whether it is macro-only, volatile or has a dialog-box form.

## Calculating

`ExcelCalculator` works out formulas as Excel 1.x does ([Calculation](Calculation.md)): the operators give the IEEE
double Excel gives, a result outside the normal double range is #NUM! or 0, and each function follows Excel's rules,
its square root one unit low where Excel's is. `TryEvaluate` works out one formula from the values its cells hold now;
`Recalculate` works out every formula after the cells it depends on and stores the results. Excel itself recalculates
less, and keeps a formula's stored result, even a wrong one, until a change touches it ([What a change
recalculates](Calculation.md#what-a-change-recalculates)): `RecalculateOpened` recalculates what Excel does when it
opens the document (everything when it was saved needing it or `State.FullPrecision` is false, and in Excel 1.5 the
formulas that read their own cell and what depends on them, following the calculator's version), and `Recalculate(changed)` what it does after the given cells change. Each cell of an array
formula gets its own element of the result, and each cell of a table its formula worked out with the table's inputs.
Formulas that refer to each other in a loop, and those that depend on them, keep their stored results unless
`State.Iteration` is on. Then they are worked out over and over, as Excel does, until no number changes by
`State.MaxChange` or more or `State.MaxIterations` have run, and again at each later recalculation ([Recalculation and
iteration](Calculation.md#recalculation-and-iteration)). When `State.FullPrecision` is false each result is rounded to its
cell's format as it is stored ([Precision as displayed](Calculation.md#precision-as-displayed));
`ExcelNumberFormat.RoundAsDisplayed` rounds a number the same way. A formula that refers to another document reads it through `DocumentResolver`, which is given the name in the
external-document table (a file name, or a path) and returns the document, or null to keep the formula's saved
result:

```csharp
calculator.DocumentResolver = name => ExcelDocument.Load(Path.Combine(folder, name[(name.LastIndexOf(':') + 1)..]));
```

A call to a function macro on a macro sheet the resolver gives (`=Macros!Sq(4)`) runs it as Excel does: ARGUMENT,
RESULT, RETURN and GOTO, each formula's result kept in its cell (in the calculator, not the document) for the next
call. When you add a linked document's names yourself (`new ExcelExternalDocument("Macros") { Names = { … } }`), list
them in name order, as Excel looks them up by it.

`ExcelMacroRunner` runs a command macro on documents in memory, changing them as Excel would: `!A1` references in
the macro are to `ActiveDocument`, which starts with the selection its window holds, `FORMULA` reads R1C1 text, FILL,
COPY, CUT, PASTE, INSERT and EDIT.DELETE move references as Excel does, and each change recalculates what it touches, as Excel does.
ACTIVATE and ACTIVATE.NEXT reorder `Windows`, and the scroll commands (VLINE, VPAGE, VSCROLL and the rest) move the
active document's `Windows[0]` record as Excel's window moves.

Tell it what Excel has open, front to back, for WINDOWS, DOCUMENTS and LINKS, and answer ALERT, INPUT and Excel 1.5's
DIALOG.BOX yourself:

```csharp
var runner = new ExcelMacroRunner(macroSheet) { ActiveDocument = sheet, DocumentResolver = Open };
runner.Windows.AddRange(["Budget", "Macros"]);                   // the active document's window first
runner.Alert = (message, type) => true;                          // OK; type is an ExcelAlertType
runner.Input = (prompt, type, title) => "12";                    // type is ExcelValueTypes; or null for Cancel
runner.DialogBox = dialog =>                                     // an ExcelDialogBox: its title, place and items
{
    dialog.Focus!.EditText = "typed";                            // as someone at the dialog would: EditText,
    dialog.Items.First(item => item.Text == "Tick").IsChecked = true;   // IsChecked and Selected (an option
    return dialog.Items.First(item => item.Type == ExcelDialogItemType.DefaultOkButton).Position;   // group's or a
};                                                               // list's); the button's Position, or null for Cancel
runner.WriteFile = (name, bytes) => { File.WriteAllBytes(name, bytes); return true; };   // SAVE, SAVE.AS, CLOSE(TRUE)
runner.DeleteFile = name => { File.Delete(name); return true; };                        // FILE.DELETE; false: #VALUE!
runner.MacroError = error => true;   // a failing command (ExcelMacroError: the Cell and its Kind, Failed for "Macro
                                     // error at cell" or IllegalReference): true continues, false halts; ERROR(FALSE) skips it
runner.TimeProvider = clock;                                      // NOW, and the year FORMULA("31 Jan") takes
ExcelDocument made = runner.DocumentsByTitle["Worksheet2"];      // what NEW and OPEN brought up, by window title
ChartDocument chart = runner.ChartsByTitle["Chart1"];             // NEW(2)'s charts; ActiveChart while in front
runner.Mac.ScreenWidth = 512;                              // the Mac's own facts, for GET.WORKSPACE and GET.DOCUMENT;
runner.Mac.ScreenHeight = 305;                             // the workspace, with no MESSAGE line: NEW.WINDOW, FULL, MESSAGE
runner.Mac.DocumentFolder = name => "Test";
runner.Mac.ListFolder = folder => folder is "" ? [new("Budget"), new("Old", IsFolder: true)] : null;   // FILES (1.5)
runner.Mac.CurrentFolder = path => path is null or ":" ? "Test" : null;                              // DIRECTORY (1.5)
runner.Mac.DefaultPrintRecord = record;                    // the printer driver's default print record, 62 bytes, that
                                                           // COPY.CHART(2) gives a chart with no page setup; the ImageWriter's when null
runner.Printer = workspace.Printer;                        // PRINTER.SETUP's choice, from a workspace; Default otherwise
runner.Print = job =>                                      // PRINT: the pages in range, each copy in turn
{
    if (job.Printer == ExcelPrinterType.Tty)               // a TTY printer chosen: the text for the serial port
    {
        Send(job.GetTtyOutput());                          // the message, then every page of every copy
        return;
    }

    for (int copy = 0; copy < job.Copies; copy++)
        foreach (ExcelPrintPage page in job.Pages)
            Send(job.Chart is null
                ? job.GetPicture(page)                      // the page as the ImageWriter spools it (previewed: as shown)
                : job.GetChartPicture(fonts));              // a chart's one page, drawn in the System's fonts
};                                                         // job.Preview: Excel 1.5's preview argument
bool done = runner.Run("Fill");   // false at a command it does not carry out; what it did before stays done
ExcelCellAddress? at = runner.StoppedAt;   // the cell it stopped at, or null when it ran to the end
Console.WriteLine(runner.ActiveCell);
ExcelValue total = runner.GetMacroValue(ExcelCellAddress.Parse("Y1"));   // a macro cell's last result or SET.VALUE
```

```csharp
var calculator = new ExcelCalculator(document);          // or new ExcelCalculator(document, ExcelVersion.Excel150)
if (calculator.TryEvaluate(ExcelCellAddress.Parse("B27"), out ExcelValue value)) { … }
calculator.TryEvaluate(ExcelFormula.Parse("=2^0.5*2^0.5"), default, out var two); // 1.9999999999999996, as Excel
int recalculated = calculator.Recalculate();
calculator.RecalculateOpened();                          // what opening the file recalculates
calculator.Recalculate([ExcelCellAddress.Parse("D1")]);  // what Excel recalculates after D1 changes
```

`NOW` reads `calculator.TimeProvider` (the system clock unless set; pass a fixed one for repeatable results), and
`RAND` takes the next number from the Macintosh's generator, whose state is `calculator.RandomSeed`: 1 when Excel
starts, carried on from document to document in a session. `NextRandom()` advances it as RAND does.

## Languages

A translated Excel 1.x keeps every word it reads and writes in its resources: its function names, TRUE and FALSE,
the error values, General and the format letters, the R1C1 letters, the punctuation of array constants, the built-in
names and formats, and the codes of print headers. The bytes a document stores are the same in every language, so
only text changes: the French 1.01 shows `=SOMME(L1C1:L2C1)` and `VRAI` where the English releases show
`=SUM(R1C1:R2C1)` and `TRUE`. `ExcelLanguage` holds those words. `ExcelLanguage.For(version)` is a release's own,
French for `ExcelVersion.Excel101` and English for the rest. Every method that reads or writes text takes an optional
`language`, and a null one follows one rule: it is the release's own where the method also takes a version, and English
where it does not. So `ExcelFormula.Parse(text, sheet, ExcelVersion.Excel101)` reads French, while `ToText`,
`GetDefinitionText`, `FormatCell(cell, document)` and `CreateWorksheet()` write English unless given a language; to
read back what `ToText` wrote, pass the same language to both. (An array constant whose separators the language makes the
same character cannot be read back.) The calculator, the macro runner, the renderers, print
preview, charts (`ChartRenderer`, `ChartDocument.LayOut` and `CreateFromRange`), the exports and the clipboard all take
one, for the built-in formats, built-in names and words they show; a runner given a language uses it everywhere:
FORMULA, GET.FORMULA, TEXT, database criteria (`VRAI` typed as a criterion is TRUE), PAGE.SETUP's printer message,
and the query range a WKS export writes from the language's database and criteria names. SYLK is always English, as
Excel writes and reads it, and so are WKS and Multiplan formulas; `ExcelImportOptions.Language` decides how a text
file's formulas read and which built-in names and formats an imported sheet gets (docs/Import.md).

```csharp
var french = ExcelLanguage.French;
var sheet = ExcelDocument.CreateWorksheet(french);                     // Base_de_données, Critères… as its built-in names
var formula = ExcelFormula.Parse("=SI(VRAI,1,2)", sheet, ExcelVersion.Excel101);  // or language: french
string english = formula.ToText(sheet, ExcelLanguage.English);         // "=IF(TRUE,1,2)"
string shown = formula.ToText(sheet, french);                          // "=SI(VRAI,1,2)"
var runner = new ExcelMacroRunner(macros, ExcelVersion.Excel101);      // FORMULA and GET.FORMULA in French
var custom = ExcelLanguage.FromResources(File.ReadAllBytes("Excel.rsrc")); // a translated Excel 1.0x's own words
var mine = ExcelLanguage.English with { General = "Normal" };          // or change one
```

`ExcelLanguage.FromResources` reads the resource fork of any Excel 1.0x application, so a German or Swedish release
works as the French one does; what its resources lack stays English.

### The System's settings

From Excel 1.01 the Mac's international settings matter too: the decimal point, the thousands, list, date and time
separators, the currency symbol and where it goes, the date order and the month and day names (docs/Calculation.md,
"The System's settings"). `ExcelInternational` holds them, `ExcelInternational.UnitedStates` by default, read from a
System file's resource fork with `FromResources` or from its `INTL` 0 and 1 resources with `FromIntl`, or made with
`with`. `language.WithSystem(international, version)` gives a language on that System, applying the release's rules
(Excel 1.00 reads no settings, and the United States, and from later releases Japan, French Canada, Britain and
Australia, keep the comma between arguments); everything that takes a language then follows it: formulas, typed
entry, number formats and their text, General text, the exports, imports and clipboard, and new documents' country
code (`SystemCode`).

```csharp
var system = ExcelInternational.FromResources(File.ReadAllBytes("System.rsrc"));
var french = ExcelLanguage.French.WithSystem(system, ExcelVersion.Excel101);
var formula = ExcelFormula.Parse("=SOMME(1,5;2)", sheet, ExcelVersion.Excel101, language: french); // 1.5 and 2
var format = ExcelNumberFormat.Parse("# ##0,00", ExcelVersion.Excel101, french);
string shown = format.Format(1234.5, french);                                   // "1 234,50" with a space separator
var mine = ExcelInternational.UnitedStates with { DecimalSeparator = ',', ThousandsSeparator = '.', ListSeparator = ';' };
```

## Names and external references

```csharp
foreach (var name in document.Names)
{
    Console.WriteLine($"{name.Name} = {name.GetDefinitionText(document)}");
    if (name.MacroKind == ExcelMacroKind.Command) Console.WriteLine($"  Option-Command-{name.ShortcutKey}");
}
```

Name definitions are parsed expressions too; name tokens inside them refer to other names by 1-based index
into `document.Names`. Excel keeps the names in alphabetical order, ignoring case and accents, and finds a name
typed in a formula by searching that order, so saving sorts names that changed and renumbers the formulas and
definitions that use them. `document.SortNames()` does it on demand. Excel saves no undefined name that nothing
uses, other than its five built-in ones (`ExcelDocument.BuiltInNames`) and any it read from the file that nothing has
used since: `document.RemoveUnusedNames(keep)` drops them and renumbers the rest, keeping the names in `keep`, as the
macro runner does before it saves. A formula the runner enters with a name the document lacks adds the name,
undefined, as Excel does. `document.ExternalDocuments` lists the other documents
the sheet links to; each entry's `Names` are the names the sheet uses from that document.

Excel 1.5 can save **version-18** files (`document.Version` is 18) when a document uses something older
releases cannot read; the library reads and writes them, including their longer number-format and window
records. Setting `document.Version` converts the number formats to that version's form. A window's
`PanesFrozen`, `FrozenRow`, `FrozenColumn` and `GridlineColor` live in the longer window record: setting one on a
window read from a version-17 file extends its record as Excel 1.5 does for a new window, and saving it frozen or
coloured needs `document.Version` 18.

## Sheet settings, protection and printing

```csharp
var state = document.State;
state.CalculationMode;    // ExcelCalculationMode.Automatic, AutomaticExceptTables or Manual
state.FullPrecision;      // false = precision as displayed
state.Iteration; state.MaxIterations; state.MaxChange;
state.GetColumnWidth(0); state.SetColumnWidth(0, 100);   // 0 hides a column
state.GetColumnWidthInCharacters(0);                       // as GET.CELL gives it: (pixels - ColumnPadding) / DigitWidth
state.SetColumnWidthInCharacters(1, 2, 2.5);              // as COLUMN.WIDTH does: B:C 23 pixels in Geneva 10
state.IsColumnWidthInCharacters(300);                     // false: a width COLUMN.WIDTH refuses (over 765 pixels)
state.StandardFont; state.StandardFontSize;
state.DigitWidth; state.BoldDigitWidth; state.CachedRowHeight; state.MaxCharacterWidth;   // cached from the font
state.SetStandardFont(4, 9);    // as FONT does: Monaco 9, its metrics cached and every column rescaled
state.SetStandardFont(20, 12, document.Fonts);   // Times 12, measured with a System's fonts (Geneva without them)

document.Protect("secret");     // as Protect Document does; the password is optional
document.Unprotect("secret");   // false, leaving it protected, for a wrong password
```

`document.Windows` holds the saved windows (position, active cell, selection, display options, splits, each pane's
first and last rows and columns and the last column shown whole, pattern phases, and in Excel 1.5 frozen panes and gridline colours),
`RowPageBreaks` and `ColumnPageBreaks` the manual page breaks (each the row or column before the break, in order),
and `PrintSetup` the header, footer, margins and print options. `ExcelPrintSetup.CreateDefault()` gives Page Setup's
defaults for a document with none, and `UpdatePrintableArea()` stores the printable rectangle new margins leave,
returning false when they leave none. The state's `HasPrintArea`, `PrintAreaIsOneRange`, `PrintAreaRange`,
`PrintTitleColumnsWidth` and `PrintTitleRowCount` are what Excel works out from the `Print_Area` and `Print_Titles`
names; the macro runner keeps them up to date.

## Creating and editing documents

```csharp
var sheet = ExcelDocument.CreateWorksheet();      // or CreateMacroSheet()
sheet.Cells["A1"].SetText("Total");
sheet.Cells["A2"].SetValue(42);                   // stored as Integer
sheet.Cells["A3"].SetValue(3.25);                 // stored as Number
sheet.Cells["A3"].NumberFormat = 2;               // 0.00
sheet.Cells["A4"].SetValue(1234.5);
sheet.Cells["A4"].NumberFormat = sheet.AddNumberFormat("#,##0.00 \"DM\"");   // a user format: index 19
sheet.Cells["A3"].Bold = true;
sheet.Save("Totals");
```

New documents use the defaults Excel 1.03 writes for an empty sheet. The grid grows as you assign cells.

Saving grows a worksheet's cell table to every cell its formulas refer to, as Excel's Open does (spec §6.1).
`CellTableFitsInMemory` is false when that table would be larger than Excel can hold, as for a formula such as
`=IV16384`: Excel 1.x will not open such a sheet.

Editing a file you read is safe: only the cells you touch are re-encoded, and everything the library does not
model (unidentified fields, bytes left over from memory, embedded code) is written back exactly as it was read. A
document read and saved without changes is byte-for-byte identical to the original, with one exception. Excel
reads the cell records one after another in table order (spec §9), so a file whose cell data has bytes no record
covers, or records out of order, will not open in Excel; such a file was changed or damaged after Excel saved it.
`IsCellDataPacked` is false for one, `UnusedCellDataLength` counts the bytes no record covers, and saving writes the
records packed, so Excel opens the result.

## Opening other formats

`Import` reads a file that is not an Excel document as Excel's Open does ([Import](Import.md#1-choosing-a-reader)):
Multiplan for Finder type `MPBN`, SYLK for a file starting `ID`, Lotus 1-2-3 for one starting with a zero word, and
text for anything else. `ImportFormatOf` says which reader that is; Excel 1.5 refuses an Excel 2.x file
(`ExcelImportFormat.Excel2`), and `Import` throws `ExcelFormatException` for it as for any file a reader refuses.
`ExcelImportOptions.Version` picks the release whose rules every reader follows.

```csharp
var document = ExcelDocument.Import(File.ReadAllBytes("BUDGET"), out var errors, finderType: "MPBN",
    options: new ExcelImportOptions { Version = ExcelVersion.Excel150 });
```

## Importing text

`ImportText` reads a text file as Excel's Open does ([Import](Import.md)): fields separated by tabs, a row per
line, each field read as typing it into the cell reads it, so formulas are compiled, numbers, dates and percentages
take the formats their forms imply, and a file whose formulas use a macro-only function becomes a macro sheet. Every
formula is then worked out.

```csharp
var document = ExcelDocument.ImportText(File.ReadAllBytes("Prices.txt"));
var r1c1 = ExcelDocument.ImportText(data, new ExcelImportOptions
{
    Version = ExcelVersion.Excel150,          // the release to follow
    R1C1References = true,                    // formulas in R1C1 style, as Excel reads them in an R1C1 workspace
    TimeProvider = clock,                     // the year a date typed without one falls in
});
```

## Importing SYLK

`ImportSylk` reads a SYLK file as Excel's Open does ([Import](Import.md)): cells, formulas (R1C1, compiled from the
cell they are in), arrays and tables, number formats, styles, column widths, fonts, names, links and settings, then
works out every formula on a worksheet. A file that does not start with `ID` throws `ExcelFormatException`; every
record Excel would report in its "Can't read record" alert comes back as an `ExcelImportError` with the line, and the
cell or name when there is one.

```csharp
var document = ExcelDocument.ImportSylk(File.ReadAllBytes("Budget.slk"), out var errors);
foreach (var error in errors)
{
    Console.WriteLine($"line {error.Line}: {error.Cell?.ToString() ?? error.Name}");
}
```

## Importing WKS

`ImportWks` reads a Lotus 1-2-3 worksheet (WKS, WK1 or Symphony) as Excel's Open does ([Import](Import.md#4-wks)):
cells, Lotus's formulas translated into Excel's (parentheses and all), number formats, protection, column widths and
range names, in the A1 style with gridlines off, then works out every formula. A file that does not start with a BOF
record throws `ExcelFormatException`. A formula Excel cannot translate keeps the value Lotus saved with it and comes
back as an `ExcelImportError` naming its cell, whose `Line` is the record's number.

```csharp
var document = ExcelDocument.ImportWks(File.ReadAllBytes("BUDGET.WKS"), out var errors);
foreach (var error in errors)
{
    Console.WriteLine($"record {error.Line}: {error.Cell?.ToString() ?? error.Name}");
}
```

## Importing Multiplan

`ImportMultiplan` reads a Multiplan document (Finder type `MPBN`) as Excel's Open does
([Import](Import.md#5-multiplan)): constants, Multiplan's formulas translated into Excel's, number formats and
alignments, column widths, names, protection and the copies from other documents, in the R1C1 style, then works out
every formula. A file with neither of Multiplan's magic words throws `ExcelFormatException`, and so does a name Excel
would ask to rename. A formula Excel cannot translate leaves its cell blank with its format and comes back as an
`ExcelImportError` naming the cell, its `Line` 0; a copy Excel cannot make names no cell.

```csharp
var document = ExcelDocument.ImportMultiplan(File.ReadAllBytes("BUDGET"), out var errors);
foreach (var error in errors)
{
    Console.WriteLine(error.Cell?.ToString() ?? "a copy from another document");
}
```

## Exporting SYLK

`ExportSylk` writes a worksheet or macro sheet as SYLK, the text format Excel's Save As offers, with the bytes
Excel 1.00–1.06 write, or Excel 1.5 with `ExcelVersion.Excel150` ([SYLK](Sylk.md)): Mac OS Roman text with carriage returns, R1C1 formulas with their current
values, number formats, styles, column widths, names and links.

```csharp
var document = ExcelDocument.Load("Expenses");
document.ExportSylk("Expenses.slk");          // give it Finder type TEXT
document.ExportSylk("Expenses 1.5.slk", ExcelVersion.Excel150);

var output = new ArrayBufferWriter<byte>();   // or into any IBufferWriter<byte>, without allocating per cell
document.ExportSylk(output);
```

The `O` record carries the document's reference style and calculation mode. These are global settings in Excel,
so its own export shows whatever was in effect when it ran.

## Exporting text and WKS

`ExportText` writes what Save As's text type writes ([Text](Text.md)): each row's values as displayed in their columns, separated by
tabs, rows ending in carriage returns; when the document's first window shows formulas, each cell as it shows there. `ExportWks` writes what its WKS type writes ([WKS](Wks.md)): a Lotus 1-2-3
worksheet, with formulas translated into Lotus's where Lotus has the functions and written as their values where it
does not. It returns false when something could not be written as it is, where Excel warns.

```csharp
var text = new ArrayBufferWriter<byte>();
document.ExportText(text);                    // give it Finder type TEXT
document.ExportText(text, ExcelVersion.Excel150);  // as Excel 1.5 writes it: dates as dates with formulas shown

var wks = new ArrayBufferWriter<byte>();
bool complete = document.ExportWks(wks);      // give it Finder type LWKS; false if a formula became its value,
                                              // a label was cut or a name was left out
document.ExportWks(wks, ExcelVersion.Excel150);    // as Excel 1.5 writes it: its own functions, folding and cursor
```

## Exporting xlsx and xls

`ExportXlsx` writes a worksheet as an Excel workbook of today (.xlsx), and a macro sheet as a macro-enabled one
(.xlsm, its sheet an Excel 4 macro sheet). `ExportXls` writes either as an Excel 97–2003 workbook (.xls). Each
writes one sheet with the cells, values, formulas, array formulas, tables, number formats, fonts, alignments,
borders, protection, names, links, column widths, window settings and Page Setup. The formulas keep their last
results, so the workbook shows them before it recalculates. [Export](Export.md) describes how each part carries over.

```csharp
var document = ExcelDocument.Load("Expenses");
document.ExportXlsx("Expenses.xlsx");         // false if something was not carried over as it is
document.ExportXls("Expenses.xls");

bool complete = document.ExportXlsx(stream, out var issues, new ExcelExportOptions { SheetName = "Expenses" });
foreach (var issue in issues)                 // issue.Kind, and issue.Cell or issue.Name
{
    Console.WriteLine($"{issue.Cell?.ToString() ?? issue.Name}: {issue.Kind}");
}
```

The export reports what it could not carry over as it is (`ExcelExportIssueKind`). A formula the format cannot
express is written as its value. A name is left out, or renamed because the larger grid reads it as a cell (`TAX1`
becomes `_TAX1`), because it holds characters the format does not allow, or because another name would be the same.
Cells past the format's last row or column, such as those of an imported text file wider than 256 columns in .xls, are
left out (`CellLeftOut`). A table whose input cell was deleted is written as its values, and an error code Excel does not
define as the text Excel shows for it.

A link to another document becomes a link to another workbook. By default `Disk:Budget:Expenses` becomes
`Expenses.xlsx` (or `.xls`), sheet `Sheet1`, which is right when every document of a folder is exported with the
default options. `ExcelExportOptions.GetFileName` gives the file
name that default uses, with the characters and names Windows refuses replaced, so name each exported file with it.
`ExcelExportOptions.LinkTarget` maps a document's name to any workbook and sheet. Set
`ExcelExportOptions.Language` for a document from a translated Excel, so that its built-in names
(`Zone_d_impression`) become the print area and titles.

`ChartDocument.ExportXlsx` and `ChartDocument.ExportXls` write a chart as a workbook of one chart sheet, and a
sheet's `ExportXlsx` and `ExportXls` add the charts in `ExcelExportOptions.Charts` as chart sheets after the sheet. Series from the document named by
`ExcelExportOptions.DocumentName` refer to the sheet; series from other documents refer to the workbooks
`LinkTarget` gives, unless `LinkChartSeries` is false, which LibreOffice and Numbers need to draw them. Every series
also keeps its values.

```csharp
var chart = ChartDocument.Load("Sales Chart");
chart.ExportXlsx("Sales Chart.xlsx");          // series refer to Sales.xlsx, Sheet1
chart.ExportXls("Sales Chart.xls");            // series refer to Sales.xls, Sheet1

var options = new ExcelExportOptions { SheetName = "Sales", DocumentName = "Sales" };
options.Charts.Add(new ExcelExportChart(chart, "Sales Chart"));
ExcelDocument.Load("Sales").ExportXlsx("Sales.xlsx", options);   // the chart refers to the Sales sheet
```

The chart export reports an overlay it left out because one of the two charts is a pie (`ChartOverlayLeftOut`), and
free text and arrows it left out because the chart has never been drawn, so their places are not known
(`ChartTextLeftOut`).

## The clipboard

`CopyToClipboard` makes what Excel writes to the Mac's clipboard for copied cells ([Clipboard](Clipboard.md)): `TEXT`,
each cell as displayed in its column, tab-separated with a return after every row; `VALU`, each number in General;
and for Excel 1.5, given the document's name, `LINK`. With the first window showing formulas there is only `TEXT`.
`ToScrap` and `FromScrap` write and read the desk scrap's bytes (type, length, data padded to even). `Paste` pastes
the desk scrap into a selection as Excel's Paste does, `VALU` first, and `PasteText` pastes text alone; both read
each field as typed and recalculate, and say whether the selection's size matched.

```csharp
var area = new ExcelRange(0, 0, 7, 2);                                  // A1:C8
ExcelClipboardData data = document.CopyToClipboard(area, ExcelVersion.Excel150, "Test:Budget");
byte[] scrap = data.ToScrap();                                          // TEXT, VALU, LINK entries

var other = ExcelDocument.CreateWorksheet();
var options = new ExcelImportOptions { Version = ExcelVersion.Excel150 };
ExcelPasteResult result = other.Paste(ExcelClipboardData.FromScrap(scrap), new ExcelRange(0, 0, 0, 0), options);
// Pasted; SizeMismatch when the selection's shape differs (pasted as OK does);
// NotPasted when the document is protected or the text would run off the sheet
```

## Charts

```csharp
using MacExcelReader.Charts;

var chart = ChartDocument.Load("Chart1");
var main = chart.MainChart;
Console.WriteLine($"{main.Type}, stacked: {main.IsStacked}, legend: {main.LegendPosition}");
var scale = main.ValueScale;
Console.WriteLine(scale.AutomaticMaximum ? "auto" : scale.Maximum.ToString());

foreach (var series in chart.Series)
{
    Console.WriteLine($"{series.Name} ({series.CategoriesReference}): {string.Join(", ", series.Values)}");
}

var format = main.DefaultSeriesFormat;      // and main.PointFormats for per-series or per-point overrides
Console.WriteLine($"marker {format.Marker}, pie slices pulled out {format.Explosion}%, point labels {format.PointLabels}");
if (chart.OverlayChart is { } overlay)
{
    Console.WriteLine($"overlay {overlay.Type}, shares the main value axis: {overlay.SharesValueAxisScale}");
}
```

To build a chart, give each series its source document and references, as Excel 1.x always has them:

```csharp
var newChart = ChartDocument.Create(ChartType.ColumnOrBar);
newChart.Series.Add(ChartSeries.Create("Sales", [1, 3, 2], "Data", "R2C1:R2C3", categoriesReference: "R1C1:R1C3"));
newChart.Save("Sales Chart");
```

Or chart a range of a sheet as Excel's New does ([Calculation](Calculation.md), "Command macros"): the range divides
into series along its rows or columns, with names and categories from its labels, each series titled with the
sheet's window title. `SetValueFormat` and `SetCategoryFormat` set a series' number format with its Microsoft Chart
class and sub-code, as Excel saves them:

```csharp
var fromSheet = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:D4"), "Sales");
var as15 = ChartDocument.CreateFromRange(sheet, ExcelRange.Parse("A1:D4"), "Sales", ExcelVersion.Excel150); // 1.5's new chart
fromSheet.Series[0].SetValueFormat(6);   // $#,##0.00: class 4, sub-code 2
```

A scale field marked automatic holds what Excel worked out when it last drew the chart. After changing the data,
`UpdateAutomaticScales` works every automatic field out again as Excel 1.00 does, an overlay's shared scales
included. How many tick labels fit along an axis decides the major unit: from a chart Excel has drawn, the library
works it out from the saved layout and the System's fonts; otherwise give the number, 10 being what a chart at its
usual window size has room for:

```csharp
chart.UpdateAutomaticScales(MacFontSet.Load("System.rsrc"));   // MacExcelReader.Rendering
newChart.UpdateAutomaticScales(labelSpaces: 10);

var (min, max) = chart.GetDataRange(chart.MainChart);                     // the data the value axis shows
var (height, width) = chart.GetTickLabelSize(chart.MainChart, fonts, ChartAxisKind.Category);   // in twips
```

`LayOut` gives the layout Excel draws a chart with (chart area, margins, plot area, tick length, the label counts
and the gap above the plot area the title stands on), including for a chart Excel has not drawn, with its title,
legend and axis titles.

`ChartPrinting` is how Excel 1.00 prints a chart for its page setup ([Display](Display.md), "Printing a chart"), or
with Page Setup's defaults when it has none: the printer, Fit to Page, the rectangle of the page the drawing fills, in
the printer's dots, and the size each font prints at. `LayOut` with it gives the printed layout, and
`LayOutAfterCopyAsPrinted` the layout COPY.CHART(2) leaves and Excel saves:

```csharp
var printing = ChartPrinting.Create(chart, fonts);
var (top, left, bottom, right) = printing.Rectangle;                 // 218, 40, 502, 600 for a 310 by 200 window
int titleSize = printing.FontSize(family: 0, size: 12);               // 19 on the ImageWriter: Chicago 19
var printed = chart.LayOut(chart.MainChart, fonts, printing);
var saved = chart.LayOutAfterCopyAsPrinted(chart.MainChart, fonts, printing);
bool fit = chart.PageSetup?.FitToPage ?? true;                        // Fit to Page, or Screen Size
byte[] picture = ChartRenderer.GetPrintedPicture(chart, fonts, printing);   // COPY.CHART(2)'s QuickDraw picture
MonoBitmap drawn = ChartRenderer.RenderPrinted(chart, fonts, printing);     // the same, a pixel a printer's dot
byte[] page = ChartRenderer.GetPrintedPage(chart, fonts, printing, "Chart1", DateTime.Now);   // with header and footer
```

`UpdateLayout` lays a chart out as Excel 1.00 draws it, on screen or for the printer, and writes back what Excel saves
from the drawing: the areas and margins, the gap above the plot area, the tick lengths, the axes' lines, the
automatic scales, the titles' and legend's boxes, and for a pie the room its labels took (in the axes' `TickLabelsAt`).
A pie plots only its first series, which `GetSeries` gives alone. A chart Excel 1.00 saved comes out byte for byte as
it was:

```csharp
chart.UpdateLayout(fonts);                          // as drawn in its window
chart.UpdateLayout(fonts, printing);                // as drawn for the printer
chart.UpdateLayoutAfterCopyAsPrinted(fonts, printing);   // as COPY.CHART(2) leaves it
chart.MainChart.ValueAxis.TickLength = 40;          // the fields it writes are settable: TickLabelsAt, LineAt,
chart.MainChart.DrawingMargins = (208, 302);        // DrawingMargins (top, left), ChartArea.Box …
```

`ChartAxisKind.Category` is a scatter chart's X axis where a method takes an axis. `GetLabelFont` gives an axis's
font as Excel opens it, from the hidden font or, for charts whose version lacks bit 2, the Microsoft Chart codes
(`OpenedVersion`). Axes, the legend and text objects each have a `ChartFontDescriptor` (`Font`, `LegendFont`)
and `GetFont`/`SetFont`, which writes a font as Excel saves it:

```csharp
main.ValueAxis.SetFont(new ChartFont(Family: 2, Size: 12, Bold: true, Italic: false));   // New York 12 bold
main.SetLegendFont(new ChartFont(3, 9, false, false));
var title = main.Texts[0];
Console.WriteLine($"{title.GetFont()}, at {title.HorizontalPosition}‰ of the drawing");
foreach (var series in chart.Series)
{
    // Number formats as Excel opens them: stored, or derived from Microsoft Chart's classes for older charts.
    Console.WriteLine($"{series.SeriesType}: {series.GetValueFormat(chart.OpenedVersion)}");
}
```

Arrows are text objects with `ArrowTip`, `HeadStyle`, `HeadWidth`, `HeadLength` and `ArrowLine`; a scatter chart's
X scale is `XScale`, which `AddXScale` and `RemoveXScale` add and remove. The window (`WindowTop`, `WindowLeft`,
`WindowHeight`, `WindowWidth`, `ChartWidth`, `ChartHeight`) and `PageSetup` (`ChartPageSetup`: the left and top margins, `PrintWidth` and `PrintHeight`, the
`RightMargin` and `BottomMargin` these leave on the paper, `PaperWidth` and `PaperHeight`, header, footer; `ChartPageSetup.CreateDefault(printRecord)` makes the one Excel gives a chart it first prints) are properties of the document. Each record's bytes are also readable (`Record`, `Header`), read-only.

Patterns, markers, line weights and arrowheads are enums (`ChartPattern`, `ChartMarker`, `ChartLineWeight`,
`ArrowHeadWidth`, `ArrowHeadLength`, `ArrowHeadStyle`) named after Excel 1.00's Patterns dialogs.

The chart area, plot area, legend and text boxes each have a `ChartAreaFormat` (`ChartArea`, `PlotArea`,
`LegendArea`): its `Border`, `BackgroundPattern`, `HasShadow`, `AutomaticSize` and `Box`, and Excel 1.5's
`AutomaticArea` (the Patterns dialog's Automatic), `ForegroundColor` and `BackgroundColor` (`ExcelColor`, the
worksheet's eight colours, of the pattern's set and clear pixels). A line format's `Automatic` is the line's automatic setting and its `Color`
Excel 1.5's colour, and a point format has `AreaForegroundColor` and `AreaBackgroundColor`. Excel 1.5 also gives text a
colour and background in its `ChartFontDescriptor`: `AutomaticColor` (black), `Color` and `Background`
(`ChartTextBackground`: automatic, transparent or white out). On a colour screen,
`ChartTextColours.OnColourScreen(text, chart, meetsPlotArea)` gives the colour Excel 1.5 draws a text object in, the
background colour each line erases with and whether it erases, from the areas behind it. `SeriesLabelTemplate` and `PointLabelTemplate` are copies of the
two built-in text objects data labels are made from; set one back to change the chart. A series' `MultiplanLink` is
Microsoft Chart's mark for a series linked to a Multiplan document, which Excel writes only for a source document
opened from a SYLK or Multiplan file; `ChartSeries.Create` leaves it clear. Excel opens a Microsoft Chart file's
references from that mark and their text rather than the stored kinds: `GetSourceDocument`, `GetCategoriesHeldAs`
and `GetValuesHeldAs` take `OpenedVersion` and give the document and `ChartReferenceKind` Excel uses, `ChartData`
for a series that shows its own data as an array constant.

A chart file stores a copy of the plotted data, so the values are available without the worksheet. Numbers
in chart files use Microsoft's 8-byte decimal format; `MicrosoftDecimal` converts them. `CategoryCount`,
`DrawingMargins`, the area formats' `Box` and the axes' `TickLength`, `TickLabelsAt` and `LineAt` are the layout Excel worked out the
last time it drew the chart; Excel recomputes them, so a writer can leave them as they are. A chart Excel 1.5 saved last
holds the category count as a word instead, which `Excel15CategoryCount` reads. Chart support was
derived from Excel's code and is checked against Microsoft's three sample charts and the charts Excel saved in
experiments, which all read and write back byte for byte.

## Performance

Reading is lazy:

- **Read** parses the header, settings, names and windows, and attaches the grid to the file's cell table.
  It creates no cell objects.
- A **cell** is created the first time you access it; its **text or formula** is decoded the first time you
  read its value. Numbers are read straight from the buffer each time.
- **`NonEmptyCells`** scans the cell table without creating anything.
- **Saving** copies unchanged cells byte-for-byte instead of re-encoding them. Reading a cell does not count as a
  change: a document read and saved without changes is written as it was read.
- **Saving to a file or stream** (`Save`, `Write`, `ExportSylk`) builds the bytes in a buffer rented from the shared
  pool, so only `ToArray` allocates the file's size.
- The **embedded code segments** (`CodeSegment1`, `CodeSegment2`) and **name definitions**
  (`ExcelDefinedName.Definition`) are `ReadOnlyMemory<byte>` over the file's bytes rather than copies.

To get the most out of it: walk `NonEmptyCells` and read `Value` or `TryGetNumber` from the `ExcelCellRef` rather
than calling `GetCell()`, and use `Read(bytes, copyData: false)` when you own the buffer. See [the README](../README.md#performance) for
benchmark numbers.

### Threads

Reading is thread-safe. Any number of threads may read one document at once: its cells, values, formulas and
names, `ExcelValueFormatter`, the renderers and the print layout, and saving it while it is unchanged since it was
read. What reading creates (cell objects, decoded text and formulas, number-format tokens) is
published atomically, so every thread sees the same `ExcelCell` and `ExcelFormula` for a cell. Changing a
document (setting a cell, `SetResult`, the macro runner and calculator, saving once it has changed, which sorts the
names and sizes the grid) needs the document to itself: no other thread may read or change it meanwhile.

## Errors

Every problem with a file's contents is reported as `ExcelFormatException`: a wrong magic number or
version, sections or records that run past the end of the file, unknown formula tokens, and so on. Because
cells are decoded lazily, a damaged cell surfaces when you read it (or when you save the document after changing
it), not from `Read`; a document saved unchanged is written as it was read.
Programming errors such as an out-of-range column, a text value over 255 characters or a number that is
infinite or not a number throw the usual `ArgumentException` family, when the value is set rather than when the
document is saved. The lists you add to, such as a series's `Values` and `CategoryTexts`, are checked when the document
is saved: a text over 255 characters is an `ArgumentException`, and more points than a record has room for an
`InvalidOperationException`. Formula text Excel would refuse, or that compiles to more than 255 bytes, is an
`ExcelFormulaSyntaxException`.

The rest of the library treats a damaged document the same way. Drawing a chart that uses a pattern, colour or
scale Excel does not define throws `ExcelFormatException`. Where Excel itself would carry on, the library does
too:
- A formula whose tokens do not add up, such as an operator with nothing to work on, keeps the value it was saved
  with when the sheet is recalculated, as do the formulas the library cannot work out.
- An error code Excel does not define is kept as it is, so a formula that copies it stores the same code.
- An export leaves out a window's split, frozen panes or selection when they lie off the sheet, and turns
  characters a name or link cannot hold into underscores (reported as `NameRenamed`) or escapes.
- A chart drawn at a size of nothing, or with a scale of no units, draws without the parts that would need them.

The test suite corrupts the sample files at random, then reads, recalculates, formats, draws, prints and exports
each one, and checks that nothing but `ExcelFormatException` is ever thrown.

## Inspecting files

`ExcelFileLayout.Read(bytes)` reports where each part of a file lies (header, code segments, state block,
section table and the eight sections) without parsing them. The `dumper` tool exposes this and much more:

```sh
dotnet run --project dumper -- layout Expenses
dotnet run --project dumper -- cell REPLACE B27     # every field of one cell, with its tokens
dotnet run --project dumper -- parse "=SUM(A1:A5)"   # the tokens for some formula text
```
