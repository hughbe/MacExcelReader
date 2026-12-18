# MacExcelReader

A .NET library that reads and writes Excel 1.x for Macintosh files, and `docs/Spec.md`, the format
specification it is built from. The library is unreleased, so its API can change.

## Layout

- `src/`: the library. `cli/`: the `macexcel` tool, published as `MacExcelReader.Tool`, which converts documents to
  .xlsx and .xls. `dumper/`: the `dumper` command-line tool, including `sheet` (build test sheets) and
  `excel-test` (the harness for running files in a real Excel). `tests/`: xUnit tests over `tests/Samples`.
- `tools/`: `pcode.py`, the p-code disassembler (`python3 -I tools/pcode.py EXCEL.rsrc 18.12` lists a procedure
  from the application's resource fork), `m68k.py`, which lists 68000 code such as a printer driver's with the
  traps named (`python3 tools/m68k.py Imagewriter.rsrc PDEF 1 --base 0x100000`; needs Capstone,
  `python3 -m pip install --user capstone`, so run it without `-I`), `m68k-dasm.lua`, the same listing from MAME's
  debugger where Capstone is missing (docs/Testing.md), and `minivmac/` for running the harness by hand, the backup to
  `excel-test run`, which runs it headless in MAME in every release from 1.00 to 1.5 (`--excel 1.03`), and in Excel 2.2, which saves BIFF2.
- `docs/Spec.md`: the format. `docs/Display.md`: how Excel formats values and draws cells and windows.
  `docs/Calculation.md`: what Excel calculates. `docs/Sylk.md`, `docs/Text.md`, `docs/Wks.md`: Excel's SYLK, text and WKS exports. `docs/ExcelBugs.md`: Excel's
  own bugs and quirks. `docs/Testing.md`: the harness and the results of every experiment run.

## Working on the format

- The spec describes the file format and how it changes across releases: the bytes, what they mean, and the rules
  that decide what Excel writes. What Excel does beyond the bytes goes in a document of its own, not the spec:
  display and drawing in `docs/Display.md`, calculation in `docs/Calculation.md`, the exports in `docs/Sylk.md`, `docs/Text.md` and `docs/Wks.md`,
  and a new document for anything else of that kind. Those documents follow the spec's conventions and cite its
  sections as "spec §7".
- Work from Excel 1.00 first: decompile 1.00's p-code and run experiments in Excel 1.00, then describe what
  1.01, 1.03 and 1.5 changed. The only 1.01 is the French release (`Excel 1.01/` beside the other Excel
  folders); it keeps 1.00's procedure numbers except where it inserts procedures, so give its number only where
  it differs ("`46.06` in 1.00, `46.07` in 1.01").
- Excel 1.04 (English, from WinWorld) sits between 1.03 and 1.5. It inserts segments `0x47` and `0x48`, so 1.03's
  `0x47`–`0x73` are its `0x49`–`0x75`; compare it with 1.03. Excel 1.06 keeps 1.04's numbering and writes the
  same files. Outside the spec, cite code as `segment.procedure` with the release (`46.06` in 1.00), and say what the
  procedure is unless the sentence already does ("FREEZE.PANES, `0f.3e` in 1.5"). Where a fact was read from
  1.03 or 1.5, find the 1.00 counterpart (procedures keep their frame size and opcode sequence across releases,
  only the numbers move) and cite it first: "`47.0b` in 1.00, `45.0c` in 1.03".
- The spec cites no procedures, global names or offsets into Excel's code: where a reader needs the behaviour behind
  a field, it links to the document that describes it, and `docs/Code.md` indexes the procedures each spec section
  was read from. The other documents cite code in place. Name library code for what it does, never after the
  procedure it ports.
- Prefer evidence from Excel to inference: read the code, or run the experiment in Excel (`excel-test run`), rather
  than guess from a few samples. Before writing that Excel always or never does something ("Excel saves 0"),
  check it against every sample. A rule inferred from samples is marked **(inferred)** until the code or an
  experiment settles it, and then rewritten from that.
- The spec states facts plainly. Mark only what is not established: **(inferred)**, **(assumed)** or
  **(unknown)**. Never label things "confirmed".
- List every set of values a field can take (chart types, tick marks, alignments, arrow heads and so on) as a
  value/meaning table under the record table, not inline in a sentence. A field that packs several flags or
  bit fields gets its own table too (a `Bits` column, highest first, or a `Flag` column for masks such as
  `0x04`), and its row in the record table says "(below)". Only a field holding a single bit field describes
  it in its row ("bits 15–12: weight").
- Keep every table in order: record tables by offset, bit tables highest bit first. An unused byte or bit gets
  its own row in its place ("Not used"), not a combined row at the end.
- Bytes Excel copies straight from memory are "left over from memory" (defined in the spec's Conventions); do not
  call them junk, garbage or stale.
- Write version differences from earlier to later ("1.03 adds…"), not the other way round.
- Every file Excel saves in an experiment that shows something goes into `tests/Samples/<release>/`, named for
  what it shows, with a test in `tests/ExperimentTests.cs`. The round-trip and recompile tests then cover it.
- A finding from the decompiled code that the samples can show (a field's value, a byte always 0) also gets a
  test over those samples, in `tests/ExperimentTests.cs` or, for a rule every sample follows, a theory over
  `TestData.AllSheets()` or `AllCharts()`.
- A chart window captured from Excel's screen (`excel-test run --capture`) goes into `tests/Data/Screens` as a PNG
  with a line in `charts.txt`: the sample Excel saved, the window title and the pixels the renderer draws
  differently, 0 once it matches. A known difference keeps its count and an open question in `docs/Display.md`.
  The screen tests pass silently without Excel's fonts, so set `MACEXCEL_SYSTEM` before trusting them.
- When a finding adds a field, expose it in the library and show it in the `dumper` output.
- A later release's code can explain an earlier release's bytes: Excel 1.5 widening a field leaves values that
  1.00 and 1.03 carry along. Check Excel 1.5's code when Excel 1.00 never writes a byte.
- Keep the spec clear and plain: no duplication between sections, the right level of detail, no filler.
  Update §18 (open questions) or the open questions of the document the finding is in, `docs/Testing.md`
  (results table) and the README when findings change them.

## Working on the library

- The API is pre-release: make any breaking change that makes it more correct, complete or faster.
- Every field the spec defines is a typed property (or method) of the class that owns its record: an enum for a set
  of values, a bool for a flag, a typed view such as `ChartFontDescriptor` for a shared sub-record. Nothing outside
  that class (the renderer, the layout, the dumper, the tests) indexes a record's bytes; raw records are public
  only as read-only spans, for diagnostics and for tests of bytes the spec calls unused. Opaque encodings (code
  segments, formula tokens, in-memory blocks Excel copies verbatim) may stay bytes.
- Tests use the public API only; the library has no `InternalsVisibleTo`. A test that needs something internal
  either shows missing public API, which should be added, or should test the behaviour through public calls.
- Write modern, idiomatic C# that is careful with allocations (spans, `stackalloc`, no LINQ on hot paths).
- Name every number Excel defines: function numbers (`FunctionNumber`), the type numbers functions and commands take
  (`WindowInfo.LastColumn`, `ClearType.Formats`), value-type masks (`ExcelValueTypes`), token classes, and sizes such
  as the scroll bar's width (`WindowGeometry.ScrollBar`) or the sheet's columns (`ExcelCellGrid.MaxColumns`). Use an
  enum for a set of codes and a named constant for one value; never `case 9:` or `type & 8`. Name arguments too:
  `var (text, start) = arguments;`, not `arguments[0]`.
- When the API changes, update `docs/Usage.md`; when the format or behaviour changes, update the spec or the
  document it belongs in in the same change, so the docs never lag the code.
- Random tests use stable seeds (`string.GetHashCode` changes with each process), so a failure reproduces.
- Commit and push each finished piece of work; never force-push.

## Commands

```sh
dotnet build
dotnet test
dotnet run --project dumper -- --help
```
