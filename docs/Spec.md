# Microsoft Excel 1.x for Macintosh — document file format

This describes the files Microsoft Excel 1.00 to 1.5 for the Macintosh save: worksheets, macro sheets and
charts. It was reverse-engineered from the applications' code and checked against every sample file available.

It covers the bytes a file holds and how they change between releases. What Excel does with them has documents
of its own: [how it displays a sheet](Display.md), from formatting a value to drawing the window; [how it
calculates](Calculation.md); [how it exports SYLK](Sylk.md); and [its bugs and quirks](ExcelBugs.md).

## Background: how Excel 1.x runs

Most of the format follows from how Excel 1.x was built, so this is worth knowing first. [Excel's code](Code.md)
describes the code itself and where each part of the spec was read from.

**P-code.** Excel 1.x is mostly not 68000 machine code. Microsoft compiled it to **p-code** ("pseudo-code"), a
compact byte code for an imaginary stack machine, which let a large program fit a 512K Macintosh. A 68000
interpreter in the application runs it. An instruction pushes a constant, loads a variable, does arithmetic or
calls a procedure; a procedure can also drop into 68000 code for speed or to call the Macintosh Toolbox. The
machine's pointers are 8086-style segment:offset pairs (§1.3): an address is a segment word times 16 plus an
offset.

**Memory and the file.** Excel keeps a document in memory as a handful of blocks: the cell table, the cell data,
the names, the windows and so on. Save mostly writes each block out as it is in memory, one section after another
(§3), and Open reads them back. That is why a file holds things that only made sense in memory: pointers, the
interpreter's housekeeping, bytes that were never cleared (all "left over from memory", §1), and even two of
Excel's own code segments (§4.1). Excel writes through its own 512-byte buffered file stream and records where
each section starts as a position in that stream (§1.2).

**Where the rules come from.** Each rule in the spec comes from reading the procedure that writes or reads the
bytes (Save, Open, the formula compiler and so on), from the samples, or from having Excel itself change a file
and comparing the bytes ([Testing in a real Excel](Testing.md)).

## Sources

**Code.** The applications' code, disassembled with `tools/pcode.py`: Excel 1.00 (the "Excel Program" disk),
the French 1.01, 1.03, 1.04, 1.06 and 1.5. [Excel's code](Code.md) describes how the code is organised and
indexes the procedures each section was read from.

**Samples.** 37 documents and one workspace file from Microsoft's disks, and 87 files Excel saved in
experiments. A reader built from this spec reads all of them, and a writer rebuilds them byte for byte.

| Source | Files |
|--------|-------|
| Excel 1.00 data disk | `Expenses`, `CLOCK.WS` (worksheets); `COMMANDS`, `DB.FORM`, `REPLACE`, `MATRIX`, `CLOCK.MS` (macro sheets); `CLOCK.CH` (chart). Both copies of the disk hold the same bytes. |
| Excel 1.00 program disk | `Resume Excel`, a workspace file (Appendix B) |
| Excel 1.03 disk | `Worksheet1` (empty worksheet). The disk's other samples are byte-identical to the 1.00 disk's. |
| Excel 1.04 disk | `Expenses`, `COMMANDS`, `DB.FORM` and `REPLACE`, byte-identical to the 1.00 disk's, and a `Resume Excel` with no windows. |
| Excel 1.06 disk | `COMMANDS`, `DB.FORM` and `REPLACE`, byte-identical to the 1.00 disk's. |
| Excel 1.5 sampler | 26 worksheets and macro sheets, including one version-18 file (`SIMUL EQUATIONS`), and 2 charts (`BREAK CHART`, `PROFIT CHART`) |
| Experiments | Files Excel 1.00, 1.01, 1.03, 1.04, 1.06 and 1.5 saved in the test harness (docs/Testing.md), each named for what it shows, such as `Literals`, `Errors`, `Column Widths`, `Table Deleted Input`, `Arrow Heads` and `Legend`. They are in `tests/Samples`, next to the release that saved them. |

Microsoft's samples hold 1,282 formulas and 206 name definitions. §2.3 explains how to tell which build saved
each file.

Everything else is read from code, seen in the samples, or shown by Excel itself (docs/Testing.md). The rest
is marked:

* **(inferred)**: a conclusion from indirect evidence, such as dialog item order or consistency with later
  formats;
* **(assumed)**: a rule chosen because nothing contradicts it, with no evidence for it;
* **(unknown)**: not identified.

§18 lists everything that is still open. [Excel bugs and quirks](ExcelBugs.md) lists how Excel itself
misbehaves, for example with a file that breaks a rule given here.

---

## Contents

1. [Conventions](#1-conventions)
2. [Versions](#2-versions)
3. [Overall layout](#3-overall-layout)
4. [File header (24 bytes)](#4-file-header-24-bytes)
5. [Data area preamble](#5-data-area-preamble)
6. [Sheet state block (630 bytes)](#6-sheet-state-block-630-bytes)
7. [Section 0 — number formats](#7-section-0--number-formats)
8. [Section 1 — external documents and row index](#8-section-1--external-documents-and-row-index)
9. [Section 2 — cell table](#9-section-2--cell-table)
10. [Section 3 — external names](#10-section-3--external-names)
11. [Section 4 — defined names](#11-section-4--defined-names)
12. [Section 5 — cell data](#12-section-5--cell-data)
13. [Section 6 — windows](#13-section-6--windows)
14. [Section 7 — page breaks and print settings](#14-section-7--page-breaks-and-print-settings)
15. [Parsed expressions](#15-parsed-expressions)
16. [Chart files](#16-chart-files)
17. [Recipes](#17-recipes)
18. [Open questions](#18-open-questions)
* [Appendix A. Functions](#appendix-a-functions)
* [Appendix B. Workspace files](#appendix-b-workspace-files)

---

## 1. Conventions

* All multi-byte integers are **big-endian**.
* `byte` = 8 bits, `word` = 16 bits, `long` = 32 bits, `double` = IEEE 754 64-bit.
* *Pascal string* = one length byte followed by that many characters (Mac Roman).
* **Mac Roman** is read with Apple's current table. Excel 1.00's System fonts have no character at `0xDB`,
  `0xDE`, `0xDF` or `0xF0`, and draw the missing-character box there (`Roman Glyphs` on screen), so the table
  of the time gives them no meaning; Apple later made `0xDB` the euro sign.
* *Rectangle* = four words, top, left, bottom, right: the Macintosh Toolbox's (QuickDraw's) `Rect`, in pixels
  unless a field says otherwise.
* Bits are numbered from 0, the least significant: bit 15 is the top bit of a word. A field that packs several
  flags or bit fields has its own table under the record table: a **Bits** column (highest first) where the
  spec numbers bits, or a **Flag** column where Excel's code tests masks (`0x04`). A field holding one bit
  field says so in its row: "bits 15–12: weight".
* Rows and columns are **zero-based** on disk. Row limit 16,384 (14 bits), column limit 256.
* The whole document lives in the **data fork**. The resource fork is empty.
* **Left over from memory.** Excel saves many structures by copying them straight out of memory, so some bytes
  in a file are whatever they held while Excel was running, often a pointer into Excel's memory. They mean
  nothing on disk: Open ignores them or rebuilds them, and a writer should write zeros.

### 1.1 Finder types

| Type   | Creator | Meaning                         |
|--------|---------|---------------------------------|
| `XLBN` | `XCEL`  | Worksheet                       |
| `XLPG` | `XCEL`  | Macro sheet                     |
| `XLIN` | `XCEL`  | Workspace file ("Resume Excel"): the settings and open windows Excel restores. Not a document; see Appendix B. |
| `MCBN` |         | Chart, saved in Microsoft Chart format (§16) |

Save dispatches on the document kind: charts go to the chart writer; otherwise the file type is `XLPG` when
the document kind byte (§5) is `0x40`, else `XLBN`.

### 1.2 Stream positions

Several fields say where something starts in the file: the section table (§5) above all. Excel's Save does not
write straight to the disk but through its own buffer of 512 bytes, the size of a Macintosh disk block, and
records each position as its stream knows it. A stream position is stored as a long made of two words,
**(block number, offset within block)**:

```
absolute offset = hi_word * 512 + lo_word
```

e.g. `00 02 01 F0` → 2 × 512 + 0x1F0 = 0x5F0.

The offset runs from 1 to 512, not 0 to 511: the buffer is written out only when the next byte arrives, so a
position on a block boundary is stored as the end of the block before it. Section 2 of Excel 1.5's `Frozen
Panes` starts at 0x600 and is stored as `00 02 02 00`, not `00 03 00 00`. Only position 0 has offset 0.

### 1.3 Packed pointers ("seg:off")

Excel's p-code machine follows the 8086 (see Background), so its pointers are 8086-style
**segment:offset** pairs of words, which the interpreter turns into Macintosh addresses: `address = seg * 16 +
off`, with `off` in 0…15 once normalised. Here "segment" means a 16-byte unit of memory, not a code segment.
Several structures were saved from memory with such pointers still in them. They are left over
from memory (above), except in the cell table, where the writer replaces them with section-relative offsets
(§9).

---

## 2. Versions

Six releases of Excel 1.x are covered, from 1.00 in 1985 to 1.5 in 1988. All of them read and write
essentially the same format. Two numbers in a file tell them apart: the **format version** (header word 2),
which changes only when old releases could not read a file, and the code embedded in each document, which
identifies the exact build that saved it (§2.3). Between them the releases mostly added functions, which a
file records with the function count (§5).

### 2.1 Releases

| Release | Format versions it writes | Functions | What changed |
|---------|--------------------------|-----------|--------------|
| 1.00 (September 1985) | 17 | 0–207 | — |
| 1.01 | 17 | 0–207 | Adds a one-byte extra header (§5) and drops the extra function names (§14), keeping the function-count flag in state word `0x01C` instead (§5, §6). Takes the argument separator and other characters from the system's international settings (§15.4), and moves its words into resources so that it can be translated: function names (§15.3), the built-in names of a new sheet (§11), built-in number formats and format letters (§7), and the workspace file's name (Appendix B). Its code asks for a string by number: below `0x2000` the `STR` resource with that ID, from `0x2000` up item number − `0x2000`, counting from 0, of `STR#` 256. Function table and tokens identical to 1.00's. Its saves of 148 of the 1.00 samples hold what 1.00's did, with its own five names added (§11; the `… 1.01` samples). |
| 1.03 | 17 | 0–207 | Writes a zero-length name for an external entry that refers to the document itself (§8), and makes its in-memory external entries 16 bytes (§8). Function table and tokens identical to 1.01's. |
| 1.04 | 17 | 0–208 | Adds CHANGE.LINK (208, a command with up to two text arguments) and a third argument to OPEN, matching the Read Only box its Open dialog gains (Appendix A). Its Save writes the function count as one more than the highest function number a formula uses (§5): 209 for a sheet calling CHANGE.LINK, and 208 for one that calls nothing newer even when the file it opened said 209 (`Changes 1.04`, `No New Functions 1.04` samples). It keeps a document's file reference between saves and flushes the volume after saving, which does not change the bytes written. Embedded code differs from 1.03's only in the import word (§2.3). Compiler and tokens identical to 1.03's. Its saves of 148 of the 1.00 samples are 1.03's but for that code and bytes left over from memory (the `… 1.04` samples). |
| 1.06 (December 1987) | 17 | 0–208 | Writes the same files as 1.04, with byte-identical embedded code, so its files cannot be told from 1.04's (§2.3): its saves of 148 of the 1.00 samples are 1.04's byte for byte for every chart, and for the sheets but for a few bytes left over from memory (the `… 1.06` samples); compiler, function table and tokens unchanged (`Changes 1.06` and `No New Functions 1.06` samples). Its other changes are inside the application: a `SIZE` resource for MultiFinder, one routine for all its checks for pending events, and no longer reserving master pointers around Open. |
| 1.5 (May 1988) | 17, or 18 when needed | 0–291 | Adds functions 209–291 (tokens `0x39`, `0x3A` for 256 and up, §15.2). Changes the argument rules of eleven more functions (Appendix A; OPEN's had changed in 1.04). Marks charts with more than 102 categories as chart version 1, which earlier releases refuse (§16.2). Adds frozen panes and gridline colours to windows (§13) and text sections, scaling by trailing commas, `@` and colours to number formats (§7). |

The format version is header word 2 (§4). Excel 1.00's Open accepts only version 17, and so do
1.01's, 1.03's, 1.04's and 1.06's. Excel 1.5 writes 17 unless the
document needs something only it can read, then 18 and the warning "This file will only be readable by Excel
1.5 or greater". Save starts at 17 and switches to 18 when one of the document's windows has frozen
panes or a gridline and heading colour other than automatic (state bytes 121 and 127, §13), or when the
number-format check flags a user-defined format. The check turns each format back into text, section by
section, and raises a flag when the format has any of:

| Feature | Example |
|---------|---------|
| A text section that is not General and is not the positive section's bytes | `0;-0;0;"t"` |
| A trailing thousands separator, which scales the number by 1000 (number header `c` below `b`, §7) | `#,##0,` |
| `@` (token `23`) | `@` |
| A colour (token `24`) | `[RED]0.00` |

A format using only what earlier releases read saves as 17 (`Format Two Sections`). `SIMUL EQUATIONS`, the one
version-18 file among Microsoft's samples, has none of these: the released 1.5 opens it and saves it as version
17 without the warning (`SIMUL EQUATIONS Saved`). The rule depends only on what the file keeps: Save checks
the state of each window on the document, the same bytes it writes for that window, and every entry of the
format list, all of which it writes. A pre-release build saved it: its Finder dates show it last saved on 2 May
1988, with ten other sampler files, all version 17, 17 days before the released application was built (19 May
1988), and its embedded code is already the released 1.5's (§2.3). Its window is a new window's (no frozen panes,
automatic gridlines), and of all the samples it alone has the user format `General;` (number 21), General with an
empty negative section, which the released check passes.

A version-17 document can also need a later release without changing its version, because it uses a function
the reader lacks. The function count at the start of the data area (§5) records that, and Excel 1.5 warns
"readable by Excel 1.04 or greater" for function 208 and "1.5 or greater" for 209 and up.

### 2.2 Function numbers across releases

Function numbers in files are stable: 0–207 mean the same in every release, and later releases only add
numbers. Excel 1.5 renumbered its functions internally (into the order BIFF later used: PV is 56 internally
but 58 in files), and translates in both directions on Save and Open with a sorted table of 279 (internal
number, file number) pairs. Appendix A lists every file number.

### 2.3 Identifying the build that saved a file

Each document embeds a copy of part of the saving build's code (§4.1), so the code fingerprints the build. The
segment's import word, which names the host procedure in the saving build's own segment numbering, tells the
builds apart even where the lengths agree:

| Segment 1 length | Import | Matches | Samples |
|-----------------:|-------:|---------|---------|
| `0x038A` | `0x720A` | A build earlier than 1.00, without the p-code compiler's shared-sequence optimisation | `Expenses` |
| `0x0326` | `0x730A` | Excel 1.00 or 1.01: byte-identical to segment `0x70` of both. A 1.01 file has the one-byte extra header (§5), a 1.00 file none. | the other six sheets of the 1.00 disk |
| `0x0326` | `0x720A` | Excel 1.03: byte-identical to its segment `0x6F` | `Worksheet1` |
| `0x0326` | `0x740A` | Excel 1.04 or 1.06: segment `0x71` of both, byte-identical, which differs from 1.03's only in the import word and one byte near the end | `Changes 1.04`, `No New Functions 1.04`, `Changes 1.06`, `No New Functions 1.06` |
| `0x032A` | `0x7A0A` | Excel 1.5: byte-identical to the 1.5 application's code | ten of the 1.5 samples |
| `0x03FC` | `0x7C0A` | Another Excel 1.5 build, encoding formulas exactly as the 1.5 application's code does | `ACCOUNTS MACROS`, `COMMISSION MACROS` |
| `0x032A` | `0x7C0A` | A pre-release Excel 1.5 build (different bytes) | the other 14 of the 1.5 samples |

Charts cannot be dated this way: their embedded code (§16.2) is the same in every release. `CLOCK.CH` is
format version 3, which no released build writes (§16.2), so it comes from a build before 1.00.

The pre-release build differs from the released one in one respect the samples show: it writes FORMULA with
one argument in the variable-count form (`42 01 39`), where the released 1.5 keeps the fixed-count form (`41
39`, §15.4). It treats ACTIVATE like the released 1.5.

---

## 3. Overall layout

A document file has three parts. A short header says where the data starts. Two segments of Excel's own code
follow it, which a reader can skip (§4.1). The data area comes last: a fixed preamble with the sheet's settings
(§5, §6), then eight **sections**. Each section is one of Excel's in-memory structures, written out in turn by
Save: number formats, external documents, the cell table, external names, defined names, cell data, windows,
and page breaks with print settings. A chart is written in a different format (§16).

```
+0x00  File header                     24 bytes
+0x18  Embedded p-code segment 1       header.len1 bytes
       Embedded p-code segment 2       header.len2 bytes
       Function count                  2 bytes          <- header.dataOffset
       Sheet state block               630 bytes
       Document flags                  1 byte
       Section table                   8 longs (32 bytes)
       Extra-header length             word
       Extra header                    that many bytes
       Section 0  Number formats
       Section 1  External documents + row index
       Section 2  Cell table
       Section 3  External names
       Section 4  Defined names
       Section 5  Cell data
       Section 6  Windows
       Section 7  Page breaks and print settings
```

Sections are contiguous and in this order; the section table gives the start of each.

---

## 4. File header (24 bytes)

The header identifies the file as an Excel 1.x document and gives where the data area starts.

| Offset | Size | Value in samples | Meaning |
|-------:|-----:|------------------|---------|
| 0  | word | `0x5327` | Magic. Open rejects anything else. |
| 2  | word | 17, or 18 | Format version (§2.1). Open rejects anything but 17 before Excel 1.5. |
| 4  | word | `0xAB27` | Code signature of the writing build (see §4.1). |
| 6  | 3 words | 0, 0, 0 | Written as zero; never read. |
| 12 | word | 2 | Number of embedded code segments. Always 2; Open does not read it (see below). |
| 14 | word | `0x0326`, `0x032A`, … | Length of segment 1; identifies the saving build (§2.3). |
| 16 | word | `0x0018` | Offset of segment 1 (always 24). |
| 18 | word | `0x0016` | Length of segment 2. |
| 20 | word | 24 + len1 | Offset of segment 2. |
| 22 | word | 24 + len1 + len2 | **Offset of the data area.** |

Open checks the magic and the version, then seeks to offset 22 and reads the data offset from there. It
ignores the segment count and the segment table. So the header is always 24 bytes. A writer that has no code
to embed must still write two segment entries (Excel's own layout, with lengths of 0 and offsets of 24), so
that the data offset lands at offset 22.

### 4.1 Embedded p-code segments

Each Excel 1.x document carries two segments of the application's own interpreted code, copied verbatim out of
memory: segments `0x70` and `0x71` in Excel 1.00, which 1.03 renumbers `0x6F` and `0x70`.

They exist for **external references to closed documents**. When Excel needs a value from a file it has not
opened, the link reader looks at header word 4:

* `0xAB27` (same build) → use the application's own copy of the segment (`0x70` in 1.00).
* `0x13E8`, or any other `0xABxx` → load segment 1 *from the file*, patch its single import to point back at
  the host (segment `0x73`, procedure `0x0A` in 1.00; `0x72` in 1.03), and call its procedure 0 with message
  25 to fetch the value.

So a document is readable for linking by Excel builds that do not otherwise know its exact layout. A reader
that only wants the data can **skip both segments**.

Segment image layout:

| Offset | Size | Meaning |
|-------:|-----:|---------|
| 0 | word | Offset of the constant/import table end (`2 × nProcs + 8`: exactly one import word precedes it) |
| 2 | word | The p-code interpreter's least-recently-used stamp for the segment, which it uses to choose which code segments to unload when memory runs short. Left over from memory. |
| 4 | word | Number of procedures (3 in segment 1, 1 in segment 2) |
| 6 | word × n | Offset of each procedure |
| … | word | Import: the host procedure, in the saving build's numbering: `0x730A` (segment `0x73`, procedure `0x0A`) in 1.00, `0x720A` in 1.03 (§2.3) |
| … | | p-code |
| last 10 bytes | | Header of whatever heap block followed in memory: left over from memory |

The stored length is the heap block size, which includes a 10-byte block header that is *not* written, so each
image over-runs 10 bytes into the next block.

The segment is a copy of the saving build's own code, so its length and bytes identify that build (§2.3). The
0x38A-byte segment in `Expenses` holds the same three procedures as 1.00's 0x326-byte one, with the same
logic, but without the p-code compiler's shared-sequence opcodes that fold repeated instruction runs. So
`Expenses` was saved by an earlier build compiled without that size optimisation, which nevertheless used the
same code signature `0xAB27`. Chart files carry signature `0x13E8` (§16.2).

---

## 5. Data area preamble

The data area opens with the fields Open needs before it can read the sections: the function count, which says
whether this Excel knows every function the formulas use; the sheet's settings (§6); whether the document is a
worksheet or a macro sheet; and where each section starts. At `header.dataOffset`:

| Offset | Size | Meaning |
|-------:|-----:|---------|
| 0 | word | **Function count**: one more than the highest function number the document may use (below) |
| 2 | 630 bytes | Sheet state block (§6) |
| 632 | byte | **Document kind** (below) |
| 633 | 8 longs | Section table: stream positions (§1.2) of sections 0…7. Written last, by seeking back. Open *skips* this table and reads sequentially; it is redundant but reliable. |
| 665 | word | `n` = number of extra header bytes that follow: 0 from Excel 1.00, 1 from 1.01 and later. Excel 1.00's Open reads `n` and skips that many bytes, so it reads later files' extra header without trouble. |
| 667 | n bytes | Extra header. Byte 0, when present, is the System's country: the high byte of the version word of its `INTL` 0 resource, 0 in the United States and 1 in France (0 in every sample but those saved on a French System, `Intl Probe Sheet`, and in the French 1.01's own data); from 1.01 on, Open warns with alert 0x106 if it differs from the reader's ("All predefined output formats for this foreign file will be converted"; a macro that has turned alerts off with `ERROR(FALSE)` sees nothing). Excel 1.00 neither checks nor keeps it: it saves no extra header. 1.01 and later save their own System's code whatever the file had (`System Code 1` samples). Open skips any further bytes, so this is the format's forward-compatibility hook: a sheet with a 3-byte extra header, its section table left two bytes short, opens in Excel 1.00, 1.01 and 1.03 and saves as the same sheet with a 1-byte header does. |

Document kind:

| Value | Kind |
|---:|---|
| `0x10` | Worksheet |
| `0x20` | Chart: the in-memory kind only, since charts never reach this writer (§16) |
| `0x40` | Macro sheet |

Section 0 begins immediately after the extra header.

**Function count.** Open refuses a file whose count is larger than its function table (208 entries in
1.00–1.03), since its formulas could use numbers the reader lacks: Excel 1.00 gives "File is not a saved
worksheet" (alert `0x0159`). Excel 1.00 also has a base count fixed at start-up, and its Save writes
the table length if a global flag is set, and otherwise the base count; the formula compiler sets the flag
when a formula uses a number at or above the base count, and Open sets it after reading a file with extra
functions. Between the base count and the count, 1.00's files hold the names of the extra functions at the
start of section 7 (§14). In released 1.00 the base count and the table length are both 208, so it always
writes 208 and never a name. Excel 1.01 keeps the flag per document, in state word `0x01C` (§6), and drops
the names; 1.03 does the same. Excel 1.04's Save and 1.5's write 208, or one more
than the highest function number any formula uses if that is higher. Every sample has 208 except
`INVOICE MACROS` (GET.DOCUMENT, 238, so 239), `Changes 1.04` and `Changes 1.06` (CHANGE.LINK, 208, so 209) and
`Functions 256 And Up` (292).

---

## 6. Sheet state block (630 bytes)

The document's settings: calculation options, the grid size, column widths, the protection password, the
standard font and print titles, together with values Excel works out from them. In memory these are a run of
consecutive global variables for the active document, and Save writes the whole run as it is, so some fields
are only pointers left over from memory. Offsets are relative to the start of the block. The first 20 bytes,
0x000–0x013, are Excel's calculation settings rather than the sheet's (**Calculation settings**, after the
table).

| Offset | Size | Samples | Meaning |
|-------:|-----:|---------|---------|
| 0x000 | word | 100 | Maximum iterations (Calculation dialog; 1…32767) |
| 0x002 | word | 1 | Calculation mode (values below; `CALCULATION(2)` saves −1, `CALCULATION(3)` saves 0) |
| 0x004 | word | 1 | Precision: 0 = precision as displayed (results are rounded through the cell format), 1 = full precision |
| 0x006 | word | 1 | Reference style: 0 = R1C1 (`A1.R1C1(FALSE)` saves it), 1 = A1. It is saved and restored around formula parsing. |
| 0x008 | word | 0 | Unused: no code in the application reads or writes it |
| 0x00A | double | 0.001 | Maximum change (iteration) |
| 0x012 | word | 0 | Iteration enabled (0 / 1) |
| 0x014 | word | | **Last row** of the grid; see §6.1 |
| 0x016 | word | 255 | Index of the last column whose width is not zero. Starts at 255; the column-width routine lowers it when the last such column is set to width 0 and raises it when a higher column is given a width. (A column width of 0 is how a column is hidden.) |
| 0x018 | word | 0 / 1 | Recalculation state: 0 clean, 1 needs recalculation, 2 a pending state the code never lowers to 1. Open loads it as it is and the recalculation driver acts on it, so Excel recalculates a file saved with 1 or 2 as soon as it opens it (`Recalculated` sample), and the document counts as changed from then on (GET.DOCUMENT(4) is TRUE, `Macro Get`). With 0 it keeps the stored results, even after CALCULATE.NOW, until something they depend on changes. The external-link reader checks it before trusting a closed file's stored values; when it marks the sheet for recalculation, 1.01 and later leave a 2 as it is where 1.00 sets 1. |
| 0x01A | word | 0 | Pending-work flag. Excel 1.00 never sets it: a new sheet starts with 0, so only a file can. When it is set, Open's caller runs a range routine over the whole sheet (rows 0–16383, columns 0–255) with operation code `0xD01F` and clears the word. Operation 31 does nothing to a cell; the flag bits make the routine rescan each row, checking for each cell whether its neighbours are empty and whether they are Fill-aligned: what Excel needs to draw text that spills into the next cells. Excel 1.00 works that out as it draws anyway, so the word has no visible effect: sheets with overflowing text and with runs of Fill-aligned cells look the same saved with 0 or 1, and Excel saves them back with 0. |
| 0x01C | word | 0 | Set to 1 by the formula compiler when a formula uses a function at or above the base function count. It selects which count Save writes at the start of the data area (§5). Cleared for a new sheet. |
| 0x01E | word | 0 / 1 | **Document protected.** Selects the "Protect Document…" / "Unprotect Document…" menu text and is checked by ~50 editing routines. 1 only in `DB.FORM`. |
| 0x020 | word | 0 / 1 | Which form 0x014 and 0x274 are in: 0 = counts, 1 = last indices (§6.1) |
| 0x022 | word | | Number of defined names that have a definition (0 for a new sheet, 6 in `REPLACE`). Define Name counts it up; Open and Save carry it through unchanged, so a file written with 0 keeps 0 when Excel re-saves it. Every sample has the true count. |
| 0x024 | word | | Number of names whose definition is a reference (flag `0x04`, §11; 5 in `REPLACE`). Excel recomputes it when it saves. |
| 0x026 | word | `FFFF` | Head of the list of formulas waiting to be recalculated (segment `0x27`, §12.3): the segment word of a pointer, `FFFF` when the list is empty, as it is in every sample with no formula waiting. Open resets it (below) and rebuilds the list. |
| 0x028 | word | | Recalculation flags: Open sets `0x40` when it puts a formula on the list above and `0x80` for a table waiting to be calculated. Open keeps the file's value and adds to it. |
| 0x02A | long | | Head of the in-memory name list. Open resets it. |
| 0x02E | word | | Pointer, used by the name code. Open resets it. |
| 0x030 | word | | Used by the name code only. Open keeps the file's value. |
| 0x032 | long | `FFFF…` | Head of a list of tables waiting to be calculated (§12.6). Open resets it. |
| 0x036 | long | `FFFF…` | Head of a second list of tables, used by recalculation. Open resets it. |
| 0x03A | word | `FFFF` | Head of the list of all tables (§12.6). Open resets it and links every table it reads. |
| 0x03C | word | | Used when a table is unlinked only. Open keeps the file's value. |
| 0x03E | word | 0 / 1 / 2 | 1-based position of the active-sheet external entry (the one named `\0`, §8), or 0 if there is none. Link refresh skips that entry. Excel 1.00 and 1.03 recompute it when they save. |
| 0x040 | word | 1 | Window counter for the document: set to 1 for a new sheet and updated as windows are opened and closed |
| 0x042 | 256 words | 75 | **Column widths** in pixels, columns 0…255. Default 75, at most 765. COLUMN.WIDTH(*w*) stores *w* × the width of `0` in the standard font (`0x254`, 7), rounded half up, + 5: 1 → 12, 2.5 → 23, 1.4 → 15, 10 → 75, 20 → 145; a width that rounds to 0 stores 0, which hides the column, and one over 765 is refused (`Column Widths`, `Format Commands`). Changing the standard font rescales every width but 0 to the new width of `0`: (*w* − 5) × new ÷ old, rounded half up (in whole numbers: ((*w* − 5) × new + old ÷ 2) ÷ old, each division truncating), + 5, at most 765. Geneva 10 to Monaco 9 (7 to 6) makes 75 65 and 15 14 (`Font Monaco 9`, `Font Geneva 12`). |
| 0x242 | word | 0 | **Protection password hash**; 0 = none. Unprotect hashes the typed password and refuses on mismatch. See §6.2. |
| 0x244 | word | 3 | Standard font number (passed to `TextFont`; 3 = Geneva) |
| 0x246 | word | 10 | Standard font size (passed to `TextSize`) |
| 0x248 | word | 5 | Cached: half the font ascent, rounded down |
| 0x24A | word | 12 | Cached: ascent + descent |
| 0x24C | word | 13 | Cached: row height in pixels, ascent + descent + 1, but at least (the screen's width + 2) ÷ 64: 8 on the Mac Plus, which Geneva 5 reaches (ascent 5, descent 1: `Font Geneva 5`) |
| 0x24E | word | 10 | Cached: font ascent |
| 0x250 | word | 3320 | Cached: the widest character's width × 255 + the half ascent (`0x248`). The width is QuickDraw's `widMax` for the font in bold italic: its widest character plus bold's pixel, the sum scaled to the nearest pixel (halves up) for a size the System has no bitmap for. Geneva 10 is 13 × 255 + 5; Monaco 18, drawn from Monaco 9 (widest 6) doubled, is 14. Every sample follows this but `Expenses`, saved by a build before 1.00, whose 12 leaves out bold's pixel (`Fonts`). |
| 0x252 | word | 8 | Cached: width of `0` in bold, a pixel more for a size the System has no bitmap for |
| 0x254 | word | 7 | Cached: width of `0` in plain, a pixel more for a size the System has no bitmap for |
| 0x256 | long | | Pointer into the document's own record (its offset 38), set by Open and read throughout the application. Open sets it. |
| 0x25A | long | 0 | Head of the row page-break list in memory (rebuilt from §14) |
| 0x25E | long | 0 | Head of the column page-break list in memory (rebuilt from §14) |
| 0x262 | word | 0 | Cached: 1 if `Print_Area` refers to cells |
| 0x264 | word | 0 | Cached: width of the print-title columns, the sum of the widths of `Print_Titles`'s whole columns: in pixels, or with a TTY printer chosen when it was worked out, in characters, ⌊(*w* + ⌊*d*/2⌋ − 5) / *d*⌋ + 1 for a column *w* pixels wide, *d* the digit width at 0x254 (`Tty Print Titles`) |
| 0x266 | long | | Pointer used by the print-title and print code. Open resets it. |
| 0x26A | word | 0 | Cached: number of print-title rows, those of `Print_Titles`'s whole rows |
| 0x26C | word | 0 | Cached: 1 if the print area is one range |
| 0x26E | 6 bytes | 0 | Cached: that range (first row word, last row word, first column byte, last column byte); a print area of several ranges leaves the last one-range area's here |
| 0x274 | word | | **Last column** of the grid; see §6.1 |

Calculation mode (`0x002`):

| Value | Meaning |
|---:|---|
| −1 | Automatic except tables |
| 0 | Manual |
| 1 | Automatic |

Offsets 0x262–0x273 are all derived from the `Print_Area` and `Print_Titles` names by one routine, which is
re-run whenever a name, a column width or the print area or titles change, and after an edit that moves references
([Calculation](Calculation.md), "Command macros"); a writer can leave them zero. It reads the names in the third and
fourth slots of the name table, where a new sheet's built-in names put them, whatever they are called. Print titles
that are not whole rows, whole columns or one of each count as none. Open does not re-run it: it keeps the file's
values until then (only New clears them).

**Calculation settings.** Offsets 0x000–0x013 (maximum iterations, calculation mode, precision, reference
style, maximum change and iteration) are settings of Excel as a whole, not of a sheet. Save writes the ones in
effect. Open takes them from the file only when no other document is open; otherwise it reads those 20 bytes
into a scratch buffer and drops them, and Excel carries on with its current settings. A sheet saved
with iteration on and 5 iterations, opened after another document, does not iterate, and is saved back with
Excel's settings (docs/Calculation.md).

**What Open keeps.** Open reads the whole block into the application's globals for the document, then calls the
document initialiser, which resets the in-memory fields: the list heads at 0x026,
0x032, 0x036 and 0x03A to `FFFF` (empty), 0x02A, 0x02E, 0x03E, 0x25A, 0x25E and 0x266 to 0, and 0x256 to a pointer
into the document's record. It also recomputes the font metrics at 0x248–0x254. Every other word keeps
the file's value, including 0x028, 0x030, 0x03C and the print-title values. A file with junk in all the reset
fields and the font metrics opens and saves back normally in Excel 1.00, and samples with junk in every
field the junk test fills open and save back normally in Excel 1.03 and 1.5 too (`excel-test junk`,
docs/Testing.md).

The cached font values at 0x248–0x254 are recomputed from the font number and size by a single routine
(`GetFontInfo` / `CharWidth`); a writer can copy them from a sample.

### 6.1 Grid dimensions

The cell table (§9) is a full rectangle of entries, so its size has to be known before it can be read. It is
not stored directly; it comes from three state words:

```
nRows = word[0x014] + word[0x020]
nCols = word[0x274] + word[0x020]
```

These size the row index (§8) and the cell table (§9). Excel itself uses only rows `0 … word[0x014] − 1` and
columns `0 … word[0x274] − 1`, so in the last-index form (0x020 = 1) the table's last row and column are a
**blank margin**. Every sample in that form has no values there, and a writer using it must leave one blank
row and column after the last value: Excel 1.03 loses, misdraws or hangs on values in the margin ([Excel bugs
and quirks](ExcelBugs.md#files-that-break-the-cell-table-margin-excel-103)). A new sheet starts with all three
words 0, so 0x014 and 0x274 hold the row and column counts. The first time the grid grows, the grid-sizing
routine converts them: it sets 0x020 to 1 and subtracts 1 from both, so they hold the last row and
column index from then on. Most samples are in the second form; `CLOCK.WS`, `CLOCK.MS` (1.00) and `LOAN1`
(1.5) are in the first. An empty sheet has `nRows = nCols = 0`.

The margin is kept even at the edge of the sheet. A value in row 16384 makes the table 16385 rows long and a
value in column IV makes it 257 columns wide, so the margin is a row or column past the last one a sheet can
use: Excel 1.00 saves a value in A16384 with 0x014 = 16384, and values in IV1 and IV2 with 0x274 = 256, and
reads both back. The table is a full rectangle in memory too, so a sheet using both the last row and the last
column needs about 25 MB: Excel 1.00 reports "Out of memory" instead.

A worksheet's table covers not only its cells but every cell its formulas refer to. Open grows the table to
them, with the margin, and typing a formula grows it to the formula's cells; so Excel saves a sheet whose only
formula is `=D20` in A1 with a 21 × 5 table (last-index form) whatever size the file gave. What counts:

* every cell or area reference in a cell's formula, except that an area running to row 16384 (`C:D`,
  `B2:B16384`) does not count for rows and one running to column IV (`1:3`, `B2:IV2`) not for columns;
* the definition of every name a formula uses, followed through the names it uses in turn, with relative rows
  and columns taken from the cell that uses the name (§11). A name no formula uses does not count;
* not a reference to another document (§10). Typing such a formula grows the other document instead, if it is a
  worksheet open in Excel, by this same rule: `=SUM('Other'!A1:G12)` and `='Other'!J20` typed on one sheet leave
  `Other` with a 21 × 11 table, a union's areas count (`=SUM(('Other'!A1:A2,'Other'!A14,'Other'!I2))` makes it
  15 × 10), and a volatile formula's references do not (`=AREAS(('Other'!A1:A2,'Other'!A30))` adds nothing), in
  Excel 1.00 and 1.5 alike (`Other Sheet Ranges`, `Other Sheet Union`, `Other Sheet Areas`, each saved with the
  sheet typed on, `… Typed`, whose own table stays as it was);
* nothing in a volatile formula (one starting `19 01`, §15.2: INDEX, RAND, NOW, AREAS, ROWS, COLUMNS and Excel
  1.5's CELL), which Excel recalculates every time rather than through its dependencies: `=D20+NOW()`,
  `=AREAS(D20)`, `=INDEX(D20:D21,1)` and `=CELL("width",D20)` leave the table as it is, while `=ROW(D20)`,
  `=ISREF(D20)` and `=D20` in a hidden column grow it (the `Grow` samples, Excel 1.00 and 1.5).

Excel 1.00 saved `Referenced Cells`, whose formulas in A1:A7 are `=D20`, `=SUM(50:51)`, `=SUM(F:G)`,
`=SUM(B2:B16384)`, `=SUM(B2:IV2)`, `=Far` (a name for `$Z$90`) and `=Other!K99`, with a 91 × 27 table, from a
file with an 8 × 2 one. A macro sheet's table is not grown (`Referenced Cells Macro`, the same formulas, stays
8 × 2), and neither is a table in the count form when a formula is typed: in a new sheet, `=Down` in C5 for
`F25` gives a 25 × 6 count-form table with no margin (`Name Relative Down`). If the grown table would not fit in
memory, Excel refuses the sheet or the formula: OPEN gives `#VALUE!` for a file with a formula referring to both
the last row and the last column (`Open Refused`: the formula list's first part, with `=IV16384`, and any part of it
holding `=IV16384` or `=$IV$16384`), and so does FORMULA for a formula referring to `IU16382`
(`Name Relative Off`).

Formatting grows the table too. The format commands (number format, alignment, font style, borders and cell
protection) first take each range of the selection into the rows and columns in use, then format the cells of each
range within them and the margin after them. A range of whole columns adds no rows and one of whole rows no columns,
so formatting whole rows or columns formats the margin's cells of them as well, which is how Excel's files come to
carry formatting in their margin. Excel 1.00 saved a sheet that used A1:B4 as 5 rows × 4 columns after unlocking a
blank C4, and as 11 × 6 after unlocking a blank E10 (`Unlocked Cells`).

However the table grows while a sheet is open, each row Excel adds takes the formats of the table's last row, and each
column those of its last column. A sheet whose blank margin row is formatted `0.00` has that format in every row added
below it (`Grow Styles`, Excel 1.00 and 1.5).

In Excel 1.00 to 1.04, so does a union or intersection that a macro works out on a worksheet: the table grows to
take in the areas it gives, by the same rule. `=AREAS((!A1:A2,!E1:E2))` in a macro leaves the active sheet's table
6 columns wide, and `=AREAS(!A1:C1 !B1:E1)`, whose areas are B1:C1, 4; `=SELECT((!A1,!10:10),!A1)` adds rows to
row 10 and no columns, and `=SELECT((!A1,!D:D),!A1)` columns to D and no rows. A single range does not count:
`=SELECT(!C1:C2)` and `=SUM(!A1:H1)` leave the table as it is, as does selecting a range anywhere. A macro's union of
its own macro sheet's cells does not grow the macro sheet: `=AREAS(($Z$300,$AA$310))` left one 4 × 5 in Excel 1.00
(`Macro Sheet Union`). Excel 1.5 grows the table for none of these (`Union Growth`, in each release).

### 6.2 Password hash

A protected document stores a 16-bit hash of its password, not the password, in state word `0x242`. The
algorithm is from the password dialog's handler. For a password of `n` characters
`c[1…n]`:

```
h = 0
if n > 0:
    for b in c[n], c[n-1], …, c[1], n:        # characters last to first, then the length
        h = ((h << 1) & 0x7FFF) | ((h >> 14) & 1)   # rotate left within 15 bits
        h = h ^ b
    h = h ^ 0xCE4B
```

An empty password gives 0. This is the same hash later Excel versions use for sheet protection.

---

## 7. Section 0 — number formats

A number format, such as `#,##0.00` or `d-mmm-yy`, controls how a cell's value is shown. Excel has 19 built in,
and a document stores any others its cells use, compiled from the text the user typed into a list of tokens.
A cell refers to its format by number (§9). The section starts:

| Size | Meaning |
|-----:|---------|
| byte | Number of built-in formats in the writing build (19 in all samples). If this differs from the reader's, Open renumbers cell format indices (below). |
| byte | `n` = number of user-defined formats |
| n × … | User-defined format entries |

User-defined formats are numbered from 19, in this order; a cell's format index (§9) refers to them.

A file whose count of built-in formats is not the reader's 19 has its cells' indices renumbered as Open reads
them. For a file that counts `c` built-in formats, an index below `c` stays as it is if the reader has that
built-in format, and becomes 0 (General) if not; any other index `i` becomes `i − c + 19`, so the user-defined
formats keep their places. Sheets claiming 17 and 21 built-in formats came back from Excel 1.00 renumbered this
way (`Format Count 17`, `Format Count 21`). An index past the document's formats is kept as it is, and Excel
draws its number blank ([Display](Display.md#drawing-cells); `Format Missing`); a file with several such indices
far past the list can crash Excel ([Excel bugs](ExcelBugs.md)). Twenty of
the Excel 1.5 samples have between one and five.

Each entry is a descriptor and a tokenised body. A format has a section for negative numbers, one for zero and
one for positive numbers, in that order; version-18 files add a fourth, for text:

| Size (v17) | Size (v18) | Meaning |
|-----------:|-----------:|---------|
| 3 bytes | 4 bytes | Offset of each section within the body: negative, zero, positive (, text) |
| 3 bytes | 4 bytes | Length of each section |
| byte | byte | 1 when the format has a single section (every slot is the same bytes at offset 0), else 0 |
| n bytes | n bytes | Body, `n = max(offset[i] + length[i])` |

Sections can share bytes: `$#,##0 ;($#,##0)` (built-in 5) has offsets `0C 00 00` and lengths `0E 0C 0C`, so
zero and positive both use the 12 bytes at offset 0 and negative the 14 at offset 12. A section of length 0
displays nothing (`INVOICE LIST`: `$#,##0.00 ;($#,##0.00);` hides zeros). A format given without a text section
gets `01` (General) there, as in Microsoft's version-18 sample; `0;-0;0;"t"` stores `09 01 74` (`Format Text
Section`). Excel 1.5 writes the 3-slot form to version-17 files.

**Format text.** The Format Number dialog, SYLK export and the version check turn a format back into text: the
positive section first, then the others after `;`. Which sections are written differs by release:

* Excel 1.00–1.06 write the negative section unless the single-section byte is 1, and the
  zero section unless its offset and length equal the positive section's, even when both are empty. So `;;`,
  whose three sections are empty at offset 0, comes back as `;`, while `0.0;;` keeps both separators.
* Excel 1.5 leaves out a negative or zero section only when it repeats a non-empty positive section
  (a zero section is written only after a negative one), and writes the text section unless it is the General
  the compiler appended. `;;` comes back as `;;`. A format whose text section comes before its number sections,
  `@` alone or `"pre"@"post"`, is written as the text section alone (unless Save is recompiling it).

Excel 1.5 also marks literals. A literal character (`02`) gets a backslash unless it is one of
characters 6–14 of the format-character string, `, : / space - + ( ) .`, or the `E` before an exponent's sign:
`#,##0.00\_)`. In its export form, which the converters use (SYLK, [SYLK export](Sylk.md)), every
literal gets a backslash and the currency symbol is quoted: `"$"#,##0\ ;\("$"#,##0\)`, `m\/d\/yy`.

Excel 1.00's and 1.5's SYLK exports of `Format Compiler` and `Format Compiler 1.5` give every format this way.

Built-in formats are not stored in documents; they live in the application's `FRMT` 256 resource in the same
descriptor-plus-body form. Total formats are capped at 64. The 19 built-ins, by index, in Excel 1.00. A file
stores only the index, so a translated Excel shows its own built-ins. The French 1.01's `FRMT` 256 has 1.00's
descriptors and all but four of its bodies: 5 and 6 are `#,##0 $;-#,##0 $` and `#,##0.00 $;-#,##0.00 $`, the
currency token after a space and a minus sign for negatives, and 10 and 18 are `d/m/yy` and `d/m/yy h:mm`. The
currency token shows the System's symbol: `$` under an English System. From 1.01 the format compiler also takes the section separator and the format letters from a table
of characters, so a translated Excel reads and shows its own
letters for the same tokens: the French 1.01's `STR` 484 is `;#0.%,:/ -+()/\*amjhmsE/"` where its `STR` 485 has
the English `…ymdhmsE…`, so `a` is its year and `j` its day, and its General is `Standard` (`STR#` 261). It reads
`A/P` and `AM/PM` before its year letter: `h a/p` and `aa a/p` show the hour or year and `a` or `p`, while `a` alone
is refused (`French Formats`). Excel 1.00's
compiler takes as a literal only a separator (space, `(`, `)`, `+`, `,`, `-`, `/`, `:`) and refuses any other
character outside quotes; Excel 1.01 and later take any character that is not part of a format as a literal (`0 kg`;
`Text Formats Plain`), and take a comma as thousands only when a digit follows it, so the comma ending `#,##0,` is a
literal and 1234.567 shows as `1,235,` where Excel 1.00 shows `1,235` (`TEXT Formats 1.5` imported by 1.01, 1.03 and
1.04).

| # | Format | # | Format |
|--:|--------|--:|--------|
| 0 | `General` | 10 | `m/d/yy` |
| 1 | `0` | 11 | `d-mmm-yy` |
| 2 | `0.00` | 12 | `d-mmm` |
| 3 | `#,##0` | 13 | `mmm-yy` |
| 4 | `#,##0.00` | 14 | `h:mm AM/PM` |
| 5 | `$#,##0 ;($#,##0)` | 15 | `h:mm:ss AM/PM` |
| 6 | `$#,##0.00 ;($#,##0.00)` | 16 | `h:mm` |
| 7 | `0%` | 17 | `h:mm:ss` |
| 8 | `0.00%` | 18 | `m/d/yy h:mm` |
| 9 | `0.00E+00` | | |

The format names above are the standard Excel 1.x list (they are not stored as text anywhere). The token
meanings below come from the routine that turns a tokenised format back into text for the Format Number dialog.
They agree with every built-in body and decode all 51 user formats in the
samples, from `00-00-000"E"` to `0.000 "mgal"` and `mmmm-yy`. Letters and separators are taken from an
international character table at run time, so the ones shown are the US defaults.

| Token | Operands | Text produced |
|------:|----------|---------------|
| `01` | | `General` |
| `02` | 1 byte `c` | Literal character `c`. A backslash is written before it unless it is one of the characters that may appear unescaped. |
| `03` | 3 bytes `a b c` | Starts a number section; produces no text. `a` = number of integer digit positions (drives thousands-separator placement), `b` = decimal places, `c` = `b` plus two per percent sign. `c − b` is worked out in 8 bits, as a signed byte: `(c − b) / 2` = number of percent signs. Excel 1.5: when it is negative, `(b − c) / 3` is the number of trailing thousands separators, each dividing the number by 1000 (`#,##0,` is `03 04 00 FD`, `Format Scaling`). A format with 128 or more decimal places has `b` and `c` of `0x80` or more and no percent signs or scaling: Excel 1.00 compiles `0.` and 200 zeros to `03 01 C8 C8` and shows plain decimals (`Many Decimals`). |
| `04` | 1 byte `n` | `n` × `#` |
| `05` | | Decimal point; digit runs after it are written without separators |
| `06` | 1 byte `n` | `n` × `0` |
| `07` | | Turns on the thousands separator, inserted every three integer positions |
| `08`, `1B` | | Reserved. The format compiler never emits them and the routines that read formats skip them. |
| `09` | 1 byte `n`, `n` chars | Quoted string `"…"` |
| `0A` | 1 byte `c` | `*c`: fill the cell with `c`. Excel 1.00 compiles `*-0` to `03 01 00 00 0A 2D 06 01`, and `\-0` to `… 02 2D …` (`Fill Format`). The `*` comes from the international table. |
| `0B`–`0E` | | `d`, `dd`, `ddd`, `dddd` |
| `0F`–`12` | | `m`, `mm`, `mmm`, `mmmm` (month) |
| `13`, `14` | | `h`, `hh` (24-hour) |
| `15`, `16` | | `m`, `mm` (minutes) |
| `17`, `18` | | `s`, `ss` |
| `19`, `1A` | | `yy`, `yyyy` |
| `1C` | 3 bytes | Starts a scientific section, with the same operands as `03` |
| `1D`, `1E` | 1 byte | Exponent sign `+` / `-`; the byte is the exponent digit count |
| `1F`, `20` | | `h`, `hh` (12-hour; used when the section has an AM/PM token) |
| `21` | 2 bytes `n1 n2`, `n1` chars, `n2` chars | AM/PM designator, written as the two strings joined by `/` (`AM/PM`, `A/P`) |
| `22` | | Currency symbol |
| `23` | | Excel 1.5: `@`, the text placeholder. The character is the 28th of the format-character string (below). |
| `24` | 1 byte `n` | Excel 1.5: a colour, written `[name]` with the name `n` from `STR#` 263 (`black`, `white`, `red`, `green`, `blue`, `yellow`, `magenta`, `cyan`, from 0). For example, `[RED]0.00` holds `24 02`, and `[BLUE]#,##0;[RED]-#,##0` holds `24 04` and `24 02`. |

A format that uses `23` or `24`, a text section or trailing-comma scaling makes Excel 1.5 save the file as
version 18 (§2.1).

From 1.01 Excel reads its format characters at startup, from `STR` 484 (`STR` 485 in English mode, for SYLK); Excel 1.5
from `STR` 479, `;#0.%,:/ -+().\*ymdhmsE/"[]@` (or the identical `STR` 480). It then replaces the decimal point
(character 4), thousands separator (6), time separator (7) and date separator (8) with those of `INTL` 0, and reads
each character of format text as what its first place in the string says (docs/Calculation.md, "The System's
settings"). Excel 1.00 has the American characters built in. The decompiler takes
`;` from character 1, the fill `*` from 16, the brackets of a colour from 26 and 27, and `@` from 28.

So `#,##0` is `03 04 00 00 | 07 | 04 03 | 06 01`: header, thousands on, `###`, `0`. Literals and strings sit
wherever they print: `0.0" S"` is `03 01 01 01 | 06 01 | 05 | 06 01 | 09 02 " S"`, and `### ##0.00` uses `02
20` for the space.

**Compiling format text.** Excel 1.00 compiles a section at a time, up to the next `;`:

| Text | Tokens |
|------|--------|
| space `( ) + , - / :` | Literal `02 c` |
| `\c` | Literal `02 c`, for any character |
| `"text"` | `09`; an unclosed quote is an error |
| `#…`, `0…` | A run of the same character is one `04 n` or `06 n`. The first run inserts the header `03 a b c` at the start of the section. A comma inside a run in the integer part turns on thousands: `07` after the header. |
| `.` | `05`; later runs are decimals |
| `%` | Literal `02 25`, and two more in the header's `c` |
| `E+`, `E-` | Turns the header into `1C`, then literal `E`, `1D` or `1E`, and a byte for the exponent's digit count; `E` without a header or a sign is an error |
| `$` | `22` |
| `*c` | Fill `0A c`, once per section |
| `d` to `dddd`, `m` to `mmmm` | `0B`–`0E`, `0F`–`12`; `m` is minutes (`15`, `16`) while an hour is waiting for its minutes |
| `h`, `hh`, `s`, `ss` | `13`, `14`, `17`, `18` |
| `yy`, `yyyy` | `19`, `1A`; a lone `y` is an error |
| `AM/PM`, `A/P` | `21` with the letters as typed; the last hour token before it gets 12 added (`1F`, `20`), and other hours stay 24-hour |
| `General` | `01`, before any number or date |

Letters are matched in either case. Any other character is an error, and so is mixing digits with dates or
General. At the end of the section the header gets the integer positions, the decimals, and decimals plus two
per `%`. A format with thousands and fewer than four integer positions is padded with `#` to four, so `#,0`
compiles as `#,##0`: the first integer run grows if it is `#`, and otherwise a `04` run is inserted before it.
The exponent's digit count is written after that, where its byte was before the insertion, so in a scientific
format whose first run is `0` it lands two bytes early, on the `E` literal's character, and the count byte keeps
what was in the buffer: `0,00E-00` is `1C 04 00 00 07 04 01 06 03 02 02 1E 00 06 02`, a literal character 2
and a count of 0 (0 in five of six formats Excel 1.00 compiled, 1 in the sixth). A comma after
the digits only turns thousands on. The assembler stores the
positive section, then the negative, then the zero: with one section the others share its bytes and the
single-section byte is 1, with two the zero section shares the positive one's, and a fourth section is an
error. A format compiles to at most 255 bytes.

Excel 1.5's compiler classifies characters by their place in its format-character string and
checks the keywords `General`, `AM/PM`, `A/P` and the currency symbol first. It differs from 1.00 in this:

* Commas straight after the digits scale the number, three less in `c` for each, and cannot be combined with `%`,
  where 1.01 to 1.04 keep them as literals.
* `[colour]` adds `24 n` after the number header (or first), once per section; a section with only a colour
  gets General.
* `@` gives `23`, in a section without numbers or dates. That section is the text section and must be the last.
  A positive section that is only General (and a colour) doubles as the text section. Otherwise General (`01`)
  is appended as the text section: every version-18 format has one. A format of only a text section, such as
  `@`, gets General appended as its number sections, after the text section.
* For a version-17 file, Save recompiles each format and keeps the first three slots.

Every format in the samples and in the test lists compiles to Excel's own bytes (`Format Compiler` in Excel 1.00,
`Format Compiler 1.5`).

How Excel shows a number in a format, General included, is in [How Excel 1.x displays a sheet](Display.md).
---

## 8. Section 1 — external documents and row index

This section holds two unrelated things. The external-document table lists the other documents this sheet's
formulas refer to (links such as `=Budget!A1`). The row index is a size hint for Excel's recalculation
structures.

**External document table**

| Size | Meaning |
|-----:|---------|
| word | 0 if the sheet has no external-document table. Otherwise `n × 12 + 8`: the size of Excel 1.00's in-memory table, an 8-byte header and 12-byte entries, whose first 4 bytes 1.00 writes as they are. Excel 1.03 makes the entries 16 bytes but still computes and writes the 1.00 value. |
| word | `n` = number of external documents (present only if the previous word is non-zero) |
| n × … | One entry per external document |

Entry:

| Size | Meaning |
|-----:|---------|
| 6 bytes | Not used; 0. These are the first 6 bytes of Excel 1.00's 12-byte in-memory entry. Excel clears them when it makes an entry, Open reads them into the entry and Save writes them back, and nothing else reads or writes them. The rest of the entry is a pointer to the document's name (offset 6), which Save writes out as the string below, and a pointer into the list of formulas that use the link (offset 9), which Open rebuilds. |
| Pascal string | Document name: usually a file name (`CASHBUDGET`, `GREAT BRITAIN`), but it can be a full path (`::sampler files - current 1/13:Files:DATA`). Excel 1.00's Save always writes the entry's name; Excel 1.03's writes a zero-length name for an entry that refers to this document itself. An entry named with the single character `0x00` stands for whichever sheet is active: `DB.FORM`'s macros use it as `!DATABASE` and `!FORM`, Excel 1.03 makes one for `=!A1` (`Links` sample), and the test harness's `GET.FORMULA(!B4)` reads B4 of the active document. |

An external reference names its document by the entry's 1-based position in this table (§15.2, token `1A`).

The name is the document as a formula writes it. Excel 1.00 and 1.01 keep it as typed. Excel 1.03 and 1.04 drop the
colon of a file in the current folder written as a partial path, so `':DATA'!A1` is `DATA`, and keep `'::DATA'` and
`':a b:DATA'`. Excel 1.5 resolves every partial path against the folder the document is in, so the name depends on
where the file is: with the document at the top of its disk, `'::DATA'` and `'::::DATA'` are `DATA` and `'::a
b:DATA'` is `:a b:DATA` (`T Ext Paths`, `S Ext Paths` in the `Imports` samples).

**Row index.** Immediately after, `nRows` words, one per row. Mostly zero; 35 rows across the samples have a
small non-zero value.

In memory each row has a 4-byte slot that may point at a per-row auxiliary table. Save writes that table's
entry count (low 15 bits of its first word), or 0 if the row has none. Open, for a value greater than 2,
allocates an *empty* table with that capacity (`2n + 2` bytes) and does not read any contents. So the word is
only a size hint for a structure Excel rebuilds at run time; a writer can emit 0 and a reader can ignore it.
Excel trusts the hint, though: a large value costs memory. With `A5 A5` in every row (about 84 KB per row) of
three files opened and closed one after another, and junk in other fields too, Excel 1.00 ran out of memory and
hung saving the next large sheet; with the same files and `01 01` in the row index it did not
(docs/Testing.md). Write 0, or the true count.

The structure is the recalculation dependency index. A row's slot records which rows hold formulas that refer
to cells in this row; its top two bits tag the form: 1 for a single row held inline, 2 for an inline pair, 3
for a pointer to a table (count word, capacity word, then row numbers whose own top two bits are flags). Open
rebuilds it by calling the dependency routine once per formula as the cell data is read. The transient bits
12–6 of cell word 2 (§9) belong to the same machinery: the routine that walks dependents tests bits 12, 11,
10, 9 and 8 of each cell as it goes.

---

## 9. Section 2 — cell table

A dense, row-major grid: `nRows × nCols` entries of 6 bytes. The entry for (row, col) is at index `row × nCols
+ col`. Row and column are therefore implicit.

| Field | Meaning |
|-------|---------|
| word 0 | Value or offset, depending on type |
| word 1, bits 15–12 | Low 4 bits of the data offset (types 2, 3, 5, 6) |
| word 1, bits 11–9 | **Cell type** |
| word 1, bits 8–6 | Alignment (values below; from the importer's mapping of alignment letters C, G, L, R, X to 2, 0, 1, 3, 4; all five occur in the samples). |
| word 1, bits 5–0 | Number format index: 0–18 built in, 19 onwards the user formats of §7 in order |
| word 2, bit 15 | Hidden (CELL.PROTECTION) |
| word 2, bit 14 | Locked (CELL.PROTECTION) |
| word 2, bit 13 | **Formula uses an array-valued function.** The parser sets it when the formula calls a function whose table entry is marked as returning an array — LINEST, TREND, LOGEST, GROWTH, TRANSPOSE, WINDOWS, DOCUMENTS, LINKS — or ROW or COLUMN in the parser's array mode, or a name whose flags byte has `0x20`. Preserved by Open. |
| word 2, bits 12–6 | Transient dependency and recalculation marks; Open clears them (`AND 0xE03F`) in rows 0 to the last row − 1, every column, but not in the margin row (§6.1), so write them as 0 |
| word 2, bit 5 | Bottom border |
| word 2, bit 4 | Top border |
| word 2, bit 3 | Right border |
| word 2, bit 2 | Left border |
| word 2, bit 1 | Italic |
| word 2, bit 0 | Bold |

Alignment:

| Value | Meaning |
|---:|---|
| 0 | General |
| 1 | Left |
| 2 | Centre |
| 3 | Right |
| 4 | Fill |

The importer gives the style and border bits: it maps the letters D, I, L, R, T, B to bits 0, 1, 2, 3, 4, 5
respectively.

Cell types:

| Type | Meaning | word 0 / data |
|-----:|---------|---------------|
| 0 | Empty (formatting only) | word 0 is a pointer left over from memory; ignore it |
| 1 | Integer | word 0 = **unsigned** 16-bit value, 0–65535, stored inline. Bits 15–12 of word 1 are not meaningful (`0xD` in one sample, 1 in others). |
| 2 | Number | 8-byte double in cell data |
| 3 | Text | Pascal string in cell data |
| 4 | TRUE, FALSE or an error | word 0: high byte 0 for TRUE or FALSE, 1 for an error; low byte the value (1 TRUE, 0 FALSE) or the error code (§12.4). No cell data; bits 15–12 of word 1 are not meaningful. |
| 5 | Formula, numeric result | Formula record in cell data (§12) |
| 6 | Formula, non-numeric result | Formula record in cell data (§12) |
| 7 | Not used | No Excel 1.00 code writes it. All 14 switches on the cell type handle 0–6 only; Open reads cell data for types 2–6 and Save treats 0, 1 and 4 as having none. A reader can reject it. |

Excel picks the type when a constant is typed or entered with FORMULA (Excel 1.00 and 1.5 alike, `Constant
Cells` and `Constant Cells 1.5` samples). A whole number from 0 to 65535 is an integer: 40000 is `9C 40`, and
Excel shows it as 40000. Any other number, −7 included, is type 2. TRUE is `00 01`, FALSE `00 00` and `#REF!`
`01 17`, all type 4: the same parts as BIFF2's BOOLERR record, a value and a Boolean-or-error flag.

For types 2, 3, 5 and 6 the cell's data is at

```
section5_start + (word0 << 4) + (word1 >> 12)
```

Data records appear in section 5 in the same order as their cells appear in the table, with no gaps, so the
offsets are strictly increasing. Save writes them that way, working out each cell's offset as it goes from the
lengths of the records before it. Open does not use the offsets: it reads each cell's record straight after the
one before, and reads the windows (§13) straight after the last. A file whose records lie in another order, or
with bytes before, between or after them, does not open in Excel 1.00, 1.03, 1.5 or 2.2: depending on the bytes
Excel reads in place of the records, OPEN gives `#VALUE!` or Excel stops with a system error ([Testing](Testing.md#lost-sectors)).

Dates are serial numbers in the **1904 system**: Excel 1.00 gives `DATE(1984,1,1)` as 29220 (`Literals`).

---

## 10. Section 3 — external names

The names this sheet uses from each external document. There is one list per entry of the external-document
table (§8), in the same order. Each list holds:

| Size | Meaning |
|-----:|---------|
| Pascal strings | The names used from that document, one per name (never empty) |
| byte | `0x00`, ending the list |

Save lists only the names that some formula or definition actually uses. It numbers them from 1 within the
list, and that number is the index a name token inside an external reference holds (§12.5, §11). The entry for
this document itself (zero-length name, §8) always gets an empty list: a single `0x00`. With no
external-document table the section is empty.

Excel keeps each list in name order, as section 4, and finds a name in it by that order: given a list out of order,
Excel 1.5 found some of the names and gave #NAME? for calls to the rest, and the same list sorted worked
(`Function Macros`). Write each list sorted.

`DB.FORM` has one external document, the active sheet, so section 3 is one list: `08 "DATABASE" 04 "FORM" 00`.
Its formulas refer to these as `!DATABASE` (index 1) and `!FORM` (index 2).

---

## 11. Section 4 — defined names

The defined names, then the data of the array constants their definitions contain.

**Names.** A sequence of entries in alphabetical order, ending with a `0x00` byte. A name's 1-based position is
the index `0x23` tokens use, so Save numbers the names in this order.

A name cannot read as a reference in A1 or R1C1 style (`R2`, `r`, `C3`, `R1C1`): Excel 1.5 refuses one as a name to
set, so a macro's FOR or SET.NAME of `r` does nothing (`Macro Open Items`). A writer should not define one. A formula
typed in A1 style may use a name that reads as an R1C1 reference only once it is defined (`=SUM(r)` after
`ARGUMENT("r")`, `FM saved`), and a name must start with a letter: Excel will not compile `=r`, `=R1C24`, `=_x` or
`=$5` otherwise, where `=Q1x`, `=IW1` and `=A0` are names (`Names` in the `Imports` samples, [Import](Import.md)).

A name a macro gives a value (FOR's counter, SET.NAME) holds it as a number constant (§15.2): `1E` for a whole
number from 0 to 65535 worked out from whole numbers, `1F` otherwise, even when whole: a counter stepped by 0.5
that ends at 3 is `1F 40 08 00 00 00 00 00 00`, and one that ends at −2 is `1F C0 00 …`, where the text `=3` and
`=-2` compiles to `1E 00 03` and a negation (`Macro Loops`).

Excel compares names letter by letter, ignoring case and accents: the French 1.01 puts `Critères` before
`Criteria`. Three letters stand for two or for a plain one, and the rest of Mac OS Roman cannot be in a name
(`DEFINE.NAME` with each character from `0x80` to `0xFF`, `tests/Data/name-characters-1.00.txt`):

| Characters | Compared as |
|---|---|
| `Ä` `Å` `á` `à` `â` `ä` `ã` `å` `À` `Ã` | A |
| `Æ` `æ` | AE |
| `Ç` `ç` | C |
| `É` `é` `è` `ê` `ë` | E |
| `í` `ì` `î` `ï` | I |
| `Ñ` `ñ` | N |
| `Ö` `ó` `ò` `ô` `ö` `õ` `Ø` `ø` `Õ` | O |
| `Œ` `œ` | OE |
| `Ü` `ú` `ù` `û` `ü` | U |
| `ÿ` | Y |
| Every other character from `0x80` up: `ß`, symbols, and the capitals `0xE5`–`0xF4` (`Â`, `Ê`, `Á` …) that later Systems added | Not allowed: `DEFINE.NAME` gives an error |

A name with no definition is saved while a formula or another name's definition uses it; the five built-in names
(below) always are. One that has been used goes with its last use, the other names renumbered: a name typed in a
formula and the formula cleared, a name only a deleted definition used, and a name DELETE.NAME left undefined that
nothing uses are not saved (`Name Removal`, `Name Removal 2`, `Name Removal 3`). An undefined name Excel read from the
file and nothing has used since is saved as it was (`Orphan` in `Name Removal 2`).

Names that compare equal are one name: defining `aéx` when `aex` exists redefines it and renames it `aéx`, in
its place (`Name Equivalents`, where `aæx`, as AAEX, comes before `AÄX`, as AAX).

Excel finds a name typed in a formula by searching this order, and keeps the order by inserting each new name in
its place; it never sorts the names it reads. In `Names Unsorted` the library wrote `Zeta` and `Alpha` after the
built-in names: formulas already holding their indices calculated, `=Zeta*10` typed afterwards found `Zeta`, but
`=Alpha*10` gave `#NAME?` and added a second, undefined `Alpha` in its alphabetical place. A writer must sort the
names and number the tokens to match.

| Size | Meaning |
|-----:|---------|
| byte | `cch` = name length (never 0; 0 is the terminator) |
| byte | `cce` = definition length |
| byte | Flags (below) |
| 2 bytes | Only if flag `0x40`: the shortcut key (the character typed with Option-Command; 0 for none), then the **macro kind** (below) |
| cce bytes | Definition, a parsed expression (§15) |
| byte | Copy of `cce` |
| cch bytes | Name characters |

Name flags:

| Flag | Meaning |
|-----:|---------|
| `0x04` | The definition is a reference: one cell or area token (`2C`, `2D`) or a union in its definition form (`2E`). Every such name in the samples has it, on worksheets and macro sheets alike, and no other name does. Excel sets it when it saves, so macro names, which point at a cell, have it too. |
| `0x20` | The definition is array-valued, so formulas using the name get cell word 2 bit 13 (§9). |
| `0x40` | A macro, function or command; two more bytes follow. |

Open keeps only `0x64`, so the `0x01`, `0x02` and `0x80` some samples have are in-memory marks that Save
writes out and Open discards.

Macro kind:

| Flag | Meaning |
|-----:|---------|
| `0x40` | Command macro, listed in Macro > Run |
| `0x80` | Function macro, called from formulas |

Open keeps those two bits and discards the low nibble (left over from memory in the samples: `0x40`–`0x4E`,
`0x80`–`0x8A`). For example, `DEFINE.NAME("Cmd",…,2,"q")` gives flags `0x44`, key `q`, kind `0x44`, and
`DEFINE.NAME("Fn",…,1)` gives flags `0x44`, key 0, kind `0x80`. In the samples, `MATRIX`'s INV and MULT and
`BEARINGS`'s Coordinates are function macros; every other macro is a command.

Definitions differ from cell formulas:

* Fix-ups are applied **in place**. A `0x23` token's first two operand bytes hold the name index; a `0x1A`
  token's last three operand bytes are `00 00 <document index>`; and a name token inside an external reference
  holds the index in that document's list in section 3 (§10).
* Token classes follow the rules for array formulas (§15.4).
* A **relative** row or column in a cell or area reference (`2C`, `2D`) is an **offset** from the cell the name
  is used in, not a cell index: 14-bit two's complement in the row word, a signed byte for the column. An
  absolute row or column is an index, as in a cell formula. DEFINE.NAME takes the offsets from the active cell.
  With D5 active, `DEFINE.NAME("Up3","=R[-3]C[-2]")` stores `2C FF FD FE` (row −3 and column −2, both
  relative), and `=Up3` gives B2 in D5 and B3 in D6; `"=R[-1]C2"` stores `2C BF FF 01` and `"=R5C[-2]"` stores
  `2C 40 04 FE` (Excel 1.00 and 1.5, `Relative Names` and `Relative Names 1.5` samples). So a definition
  written as `=B2` means different cells for different active cells; one whose references are all absolute, as
  in every one of Microsoft's samples, means the same cells everywhere.
  An offset that runs off the sheet wraps round it: one row up from row 1 is row 16384, and one column left of
  column A is IV (`Name Relative Wrap Row` and `Name Relative Wrap Column`, whose tables Excel 1.00 grew to
  16384 rows and 256 columns for them, §6.1).

A new worksheet always has five names with empty definitions: `Criteria`, `Database`, `Print_Area`,
`Print_Titles`, `Recorder`. From 1.01 on they are items 30–34 of the string list `STR#` 256, so a translated
Excel gives its own: the French 1.01's are `Critères`, `Base_de_données`, `Zone_d_impression`,
`Impression_des_titres` and `Enregistrement` (`New Sheet French` sample). Excel adds its five names to any
sheet it opens that lacks them, so a sheet with English names saved by the French Excel has both sets
(`Formulas French`).

Example (`Expenses`): `08 07 04 | 2D 00 09 00 FF 00 03 | 07 | "Database"`, the area rows 9–255, columns 0–3.

**Array data.** After the terminator come the data blocks (§12.5) of every array constant (`0x20` token) in
the definitions, name by name in the order above. `MATRIX` defines `col.tmp` as `={0;2;-3;1;0;0}`: its
definition is `60 01 00 06 77 E4 04` (array constant, one column, six rows, three bytes left over from
memory), and its block, `01 00 06` followed by six elements, follows the names.

---

## 12. Section 5 — cell data

The cell table (§9) holds integers, TRUE, FALSE and errors itself. Every other value lives here: numbers,
text and formulas, one record per cell, in the order of the cell table. A cell's entry gives the offset of
its record (§9). Records carry no type of their own; the cell type says how to read each one.

### 12.1 Number (type 2)

8 bytes, IEEE double.

Excel never stores an infinity or a NaN: a formula that overflows gives `#NUM!` (`=1E300*1E300`, `Huge
Constants`). It keeps one it finds in a file and calculates with it, reading the exponent field `0x7FF` as a number
([Calculation](Calculation.md): `=A1+1` of +infinity is +infinity, `=A1*1` #NUM!; a NaN equals itself), and its
decimal conversion reads the exponent field the same way: General
shows ±infinity as `±1.7976931348623E+308` and a NaN of either sign as `-2.6965397022935E+308`; any other format
shows a row of `#` (`NaN Cells`, `NaN Wide`).

### 12.2 Text (type 3)

Pascal string (up to 255 characters).

### 12.3 Formula record (types 5 and 6)

A formula is stored compiled, as the tokens of §15, with the value it last calculated so that Excel can show
the sheet without recalculating it. Formula text is not stored; Excel decompiles the tokens to show it.

| Offset | Size | Meaning |
|-------:|-----:|---------|
| 0  | 8 bytes | Current value (below) |
| 8  | 3 bytes | **Link in the list of formulas waiting to be recalculated** (head at state 0x026, §6; segment `0x27`). In memory it points to the next formula on the list, with a segment word of `FFFF` for the last; `00 00` means the formula is not on the list, and `FF FE` that it was taken off. Open puts every formula whose first word is neither `00 00` nor `FF FE` back on the list, so Excel recalculates it as soon as the file is open, even when state word 0x018 is 0: a formula saved with a wrong value is corrected with `FF FF` or `12 34` there and kept with `00 00` or `FF FE` (`Dirty` experiment). The samples' `FF FF`, `77 F2` and similar are formulas that were waiting when the file was saved. Write `00 00 00` to keep the stored value. |
| 11 | byte | Column |
| 12 | word | Row and two marks (below) |
| 14 | byte | `cce` = length of the parsed expression |
| 15 | cce bytes | Parsed expression (§15) |
| … | Pascal string | Present only if the value is a string |
| … | | Trailing fix-ups (§12.5) |

Row word (offset 12):

| Bits | Meaning |
|-----:|---------|
| 15 | A transient "needs fix-up" mark, set while importing and cleared by a later pass; 0 in the samples |
| 14 | Mirrors "alignment is Fill" for the cell, set from bit 2 of the alignment code whenever alignment is applied; 0 in the samples |
| 13–0 | Row |

### 12.4 Current value

The first 8 bytes of a formula record hold its last result: a number, or a marker followed by text, a logical
value or an error.

* If bytes 0–1 are **not** `FF FF`: an IEEE double (cell type 5).
* If bytes 0–1 are `FF FF` (cell type 6), byte 2 selects:

| Byte 2 | Meaning | Where the value is |
|-------:|---------|--------------------|
| 0 | String | Bytes 4–7 are a pointer left over from memory. The string follows the expression as a Pascal string. |
| 1 | Boolean | Byte 4: 0 = FALSE, 1 = TRUE |
| 2 | Error | Byte 4 = error code, the same as the later BIFF codes (below; the `Errors` sample has all seven) |

Error codes:

| Code | Error |
|---:|---|
| 0 (`0x00`) | #NULL! |
| 7 (`0x07`) | #DIV/0! |
| 15 (`0x0F`) | #VALUE! |
| 23 (`0x17`) | #REF! |
| 29 (`0x1D`) | #NAME? |
| 36 (`0x24`) | #NUM! |
| 42 (`0x2A`) | #N/A |

### 12.5 Trailing fix-ups

In memory, some tokens hold pointers. Save writes the expression unchanged (pointer bytes and all) and then
appends replacements, in token order:

| Token | Appended | Meaning |
|-------|----------|---------|
| `0x1A` external sheet | word | 1-based index of the external document in §8. An entry named `\0` stands for the active sheet, written `!A1` (§8) |
| `0x20` array constant | array block (below) | The constant's elements |
| `0x23` name | word | 1-based index of the name in section 4. Inside an external reference (between `1A` and `1B`) it is instead the 1-based index in that document's list in section 3. |
| `0x26` memory area | word `n`, then `n` × 6-byte areas (first row word, last row word, first column byte, last column byte) | The areas the wrapped union or intersection stands for, as the compiler worked them out (§15.4). |

Array block: byte column count (0 means 256), word row count, then the `rows × cols` elements row by row, each
a type byte and a value: type 1 is a number (a double), type 2 a string (a Pascal string), type 4 TRUE or
FALSE and type 16 an error. Types 4 and 16 have 8 bytes: 0, then the value (1 TRUE, 0 FALSE) or the error code
(§12.4), then six bytes left over from memory (`Constant Cells`, `Array Constant Types`). These are BIFF's
element types and values. The same blocks hold the array constants of name definitions (§11). For example, in `MATRIX`, `{0,1,3;2,-1,2;-3,2,-2}` is `09 00 01` and nine type-1 elements.

### 12.6 Array formulas and tables

If the first token of the expression is `0x01` (array formula) or `0x02` (TABLE), the cell does not own its
expression: the token's three operand bytes are a pointer to a shared record, left over from memory, and the
trailer replaces the fix-ups of §12.5. Every cell of the range carries the token; the top-left cell, the
*anchor*, holds the shared record. Array formulas occur in `MATRIX`, `SIMUL EQUATIONS` and `ACCOUNTS DATA`;
tables in the experiment samples `Table`, `Table Row Input`, `Table One Argument`, `Table Deleted Input` and
`Table Relinked`.

*Anchor cell* of an array formula:

| Size | Meaning |
|-----:|---------|
| word | `0x4000`, a marker that cannot be a row number |
| byte | 0 |
| 10 bytes | Shared record header: first row word, last row word, first column, last column, three bytes left over from memory, then (offset 9) the length `n` of the shared expression |
| n bytes | The shared expression |
| … | Its fix-ups, as in §12.5 |

*Anchor cell* of a table: the marker word and byte, then the table's 18-byte in-memory record, which Open
reads as it is and the TABLE command builds:

| Offset | Size | Meaning |
|-------:|-----:|---------|
| 0 | word | First row of the table's cells |
| 2 | word | Last row |
| 4 | byte | First column |
| 5 | byte | Last column |
| 6 | 3 bytes | Memory pointer linking the record into one of Excel's table lists, or 0. A table waiting to be calculated goes on a list that the table calculation takes and empties, and removing a table unlinks its record. Open reads the saved value: when it is not 0, Open links the table into a list again. A table saved with a non-zero value in Excel 1.00 was not calculated on Open and was saved back with 0. Tables saved straight after the TABLE command made them keep the pointers they had (`Tables`: `FF FF 04`, `00 00 0A`, `FE B1 0E`); write 0, as a table saved after Open has. |
| 9 | byte | Column of the first input cell |
| 10 | word | Row of the first input cell, with two flags (input word, below) |
| 12 | word | With bits 5–0 of byte 14, a pointer linking the record into Excel's list of all tables; Open links every table it reads. Left over from memory: `FF FF` at the end of the list, which is every table saved after Open, while `Tables`, saved straight after TABLE made four, links each to the one made before (`00 04`, `FE B1`, `FE 71`). |
| 14 | byte | Input flags and the top of the pointer at offset 12 (below) |
| 15 | byte | Column of the second input cell |
| 16 | word | Row of the second input cell, with the same flags as offset 10 |

Input word (offsets 10 and 16):

| Bits | Meaning |
|-----:|---------|
| 15–2 | Row of the input cell |
| 1 | The input was deleted by the last command, which can still be undone. The move and delete code sets bits 1 and 0 together and keeps the old record for Undo; Undo clears bit 0 of an input with bit 1 set, and the next command clears bit 1. 0 in every saved file seen, `Table Deleted Input` included. |
| 0 | The input cell has been deleted, and the formula shows `#REF!` in its place |

Byte 14:

| Bits | Meaning |
|-----:|---------|
| 7 | There is a second input, the column input |
| 6 | The first input is the row input (without it, the column input) |
| 5–0 | The top of the pointer at offset 12, left over from memory, so they differ between saves of the same table (`C0`, `C6`, `C8`, `CE`) |

`TABLE(Y7,X5)` on B2:C3 is `00 01 00 02 01 02 00 00 00 18 00 18 FF FF C0 17 00 10`. `TABLE(,X1)` has X1 as its
first input and byte 14 = 0; `TABLE(Y7,)` has Y7 as its first input and byte 14 = `40`, and bytes 15–17 are
left over from memory. The macro command `TABLE(Y7)`, with one argument, also sets bit 7 and takes a second
input from memory it never set ([Excel bugs and quirks](ExcelBugs.md)).

GET.FORMULA gives the inputs as absolute references, `=TABLE(R7C25,R5C24)`, and a deleted one as `#REF!`:
`=TABLE(#REF!,R5C24)` after Y7 is deleted.

*Any other cell* of the range:

| Size | Meaning |
|-----:|---------|
| word | Anchor row |
| byte | Anchor column |

Example (`SIMUL EQUATIONS` B3, `{=SET.VALUE(solution,data)}`): the cell's expression is `01 77 51 0A`, and its
trailer `40 00 00 | 00 02 00 04 01 01 … 0A | 23 … 63 … 42 02 C2`, a range of rows 2–4 in column B. The shared
expression follows the array-formula class rules of §15.4.

---

## 13. Section 6 — windows

Excel saves the windows that were open on a document, so that opening it brings them back with the same
position, scrolling, selection and display options. A document can have several windows. One record per
open window on the document, front to back, terminated by a `0x00` byte.

| Size | Meaning |
|-----:|---------|
| byte | `0xFF` marker |
| 4 words | Window rectangle, in global (screen) coordinates |
| 41 bytes (v17), 129 bytes (v18) | Window state, copied from offsets 183–223 (v17) or 183–311 (v18) of the window record |
| word | `n` = number of selected areas |
| n × 6 bytes | Each: first row word, last row word, first column byte, last column byte |

On Open the rectangle is first adjusted to fit the current screen.

Window state block, by offset within the 41 bytes. Taken from the routine that initialises a new window, the
one that stores the cursor, and the DISPLAY command:

| Offset | Size | New window | Meaning |
|-------:|-----:|-----------|---------|
| 0 | byte | 0 | **Active cell column** |
| 1 | byte | | Width of the row-heading strip in pixels, capped at 255. Used as the left offset when headings are shown. Excel sets it from the standard font and the digits of the last row number showing, at least three: 29 in Geneva 10, 32 in Geneva 11 and 12, 26 in New York 10 and Monaco 9; 37 and 45 in Geneva 10 with four and five digits ([Display](Display.md)). |
| 2 | byte | 0 | **Active pane** (0–3); it indexes the per-pane bytes at offset 19 |
| 3 | word | 0 | Top row, upper panes |
| 5 | word | 0 | Top row, lower panes |
| 7 | word | rows − 2 | Bottom row, upper panes: the last row they show, even in part |
| 9 | word | rows − 2 | Bottom row, lower panes |
| 11 | byte | 0 | Left column, left panes |
| 12 | byte | 0 | Left column, right panes |
| 13 | byte | cols − 1 | Right column, left panes: the last column they show, even in part |
| 14 | byte | cols − 1 | Right column, right panes |
| 15 | word | cols − 1 | Last column the left panes show whole, its right gridline aside: offset 13, or one less when that column is cut off. Compared against the last-non-hidden-column bound (§6, 0x016) when drawing |
| 17 | word | cols − 1 | Last column the right panes show whole |
| 19 | 4 bytes | 0 | One byte per pane, upper left, upper right, lower left and lower right: the pattern phase (0–7). Excel rotates its 8-byte QuickDraw pattern by this many bytes before drawing in the pane, so that patterned drawing stays aligned as the pane scrolls: the gridlines' dots follow it, and the upper left pane's phase places the printed gridlines' dots too ([Display](Display.md)). Excel 1.00 saves 0 in a new window in Geneva 10, 5 in Geneva 11 and 12, and 3 in New York 10 and Monaco 9, but 0 in a window NEW.WINDOW opens in any of them (`Window Commands` P04, P06). Scrolling changes it, from 0 in each pane of a newly split window: scrolling the right panes 84 columns of 75 pixels added 4 (6,300 mod 8) to both right panes, and scrolling the lower panes 6,396 rows of 13 pixels (from row 9 to row 6405, by dragging the thumb) added 7 to both lower panes, so the lower right pane has 4 + 7 − 8 = 3. Scrolling down subtracts the distance in pixels and scrolling right adds it, modulo 8, but a scroll beyond 32,767 pixels adds 7 whichever way ([Display](Display.md)). |
| 23 | 3 bytes | | Pointer to the selection list, left over from memory |
| 26 | byte | 1 on a macro sheet | **Display formulas** |
| 27 | byte | 1 | **Display gridlines** |
| 28 | byte | 1 | **Display row and column headings** |
| 29 | 3 bytes | | Pointer to the document, left over from memory |
| 32 | byte | | Padding, never initialised or read: left over from memory |
| 33 | word | 0 | **Index of the active area** within the selection list that follows (the area containing the active cell) |
| 35 | word | 0 | **Active cell row** |
| 37 | word | 0 | Vertical pixel position of the horizontal split (between upper and lower panes); 0 = not split, negative = hidden (below) |
| 39 | word | 0 | Horizontal pixel position of the vertical split (between left and right panes); 0 = not split, negative = hidden (below) |

"rows" and "cols" are the counts the standard window for the sheet holds, the cols counting the column cut off at
its right ([Calculation](Calculation.md), NEW.WINDOW): 20 and 7 in Geneva 10 on a Mac Plus. A new window's lower
and right panes keep them, while its upper left pane's are worked out for where the window goes and what it shows,
so a window placed 12 pixels lower than the standard one shows a row fewer. A row counts as shown when more than its
top gridline shows. A window behind another has no scroll bars, so the rows and columns saved for it are those it
shows without them: 21 rows behind and 19 in front for the same window (`Window Commands` N04, `Three Windows`).
A window has up to four panes: the
first value of each pair describes the upper (or left) panes, the second the lower (or right) panes. This
comes from the print code, which builds a temporary window and stores the title rows in offsets 3 and 7, the
body rows in 5 and 9, and the boundary in 37, and does the same for columns with 11/13, 12/14 and 39.

Dragging a split box splits the window: Excel saves the split two pixels before where the button was let go
(dragged to y = 120, the horizontal split is 118), and starts the second panes at the row or column the split
cuts through, the last the first panes show, so that row or column shows in part on both sides (`Render Split`
samples: rows 8 and 6 in Geneva 10 and 12, columns C and B). In a window that is not split the second values
are those it was made with or left over from an earlier split (for example bottom rows 17 and 20 in
`Expenses`). A split that leaves the lower or right panes too little room in the window (no more than the split
bar and scroll bar, 19 pixels) is saved negated: it makes no pane, the second values stay as they were, and it shows
again when the window grows to fit it (`Split Panes`; [Calculation](Calculation.md), SPLIT). When formulas are displayed, columns are drawn at double width, which is why the macro sheets
show a right column of 2.

Check against `Worksheet1`: offset 0 is 3 and offset 35 is 4, and its single selection is row 4, column 3.
Microsoft's samples all have one window. A document can have more: after NEW.WINDOW twice, Excel 1.00 saves
three records, the newest window first, each with its own rectangle, selection and display options (`Three
Windows`). The rectangle is the window's content area: MOVE(40,60) and SIZE(200,150) give left 39, top 77,
right 239 and bottom 209.

**Version 18.** Excel 1.5's window record is longer, and version-18 files save 88 more bytes of it after the
41, giving a 129-byte state. By state offset (window-record offset − 183):

| Offset | Size | New window | Meaning |
|-------:|-----:|-----------|---------|
| 41 | 80 bytes | 0 | **Rows waiting to be redrawn**, one byte per row on screen. Excel 1.5 marks a row in every window of the document that shows it (native code); the redraw draws the marked rows and clears the marks, and scrolling shifts the bytes with the rows. They are 0 in every sample. |
| 121 | byte | 0 | **Panes frozen.** FREEZE.PANES sets and clears it; SPLIT is refused while it is set. While it is set each split lies a pixel above or left of the frozen row's or column's edge and the lower or right panes start a pixel past it, not 4. |
| 122 | byte | | Not used: never written, so left over from memory |
| 123 | word | | **Row of the frozen split**: the first row of the lower panes, counting from 0. FREEZE.PANES stores it, and while the panes are frozen scrolling stops there. Left over from memory until the window's panes are first frozen. |
| 125 | word | | **Column of the frozen split**: the first column of the right panes, counting from 0, stored and used the same way |
| 127 | byte | 1 | **Gridline and heading colour is automatic** (the DISPLAY dialog shows "automatic" when it is set) |
| 128 | byte | 0 | Gridline and heading colour, used when offset 127 is 0: 0–7 in the order of `STR#` 263 (§7). DISPLAY's colour argument counts from 1: `DISPLAY(FALSE,TRUE,TRUE,TRUE,3)` saves 2, red. |

`SPLIT(1,2)` then `FREEZE.PANES(TRUE)` saves 1, 2 and 1 at offsets 121, 123 and 125 (`Frozen Panes`). A window
with panes frozen (121) or a colour that is not automatic (127 = 0) makes Excel 1.5 save version 18 (§2.1),
since a version-17 file cannot hold either. With several windows each has its own 129-byte state: after two
NEW.WINDOW commands, one window frozen with SPLIT(2,1) and FREEZE.PANES and another given red gridlines, Excel 1.5
saves version 18 with 1, 2 and 1 at offsets 121, 123 and 125 of the frozen window only, colour 2 with offset 127
at 0 in the red one only, and leftover values at 123–126 of the windows never frozen (`Three Windows 1.5`).

---

## 14. Section 7 — page breaks and print settings

Three parts, each self-terminating. Only the `Page Breaks` and `Render Page Break` experiment samples have page breaks; three of
Microsoft's samples have a print record (`MATRIX`, `BEARINGS`, `JAPAN`) and the rest a single `0x00` for it.

**Excel 1.00: extra function names.** In a file without an extra header (§5, `n = 0`), when the function count
is above the reader's base count, section 7 starts with one Pascal string per function from the base count up
to the function count. Excel 1.00's Save writes one name per table entry from its base count to the end of its
table, and Open reads them before the page breaks and compares each with its own table entry for
that number, refusing the file ("File error", alert `0x2038`) on any difference. So a build
whose table holds functions beyond its base set checks that a file numbers them the same way. Released
1.00's base count and table length are both 208, so it never writes the list, and it refuses a file whose count
is above 208 before reaching it (§5): a sheet the library wrote with count 209 and one name gets "File is not a
saved worksheet", and the same sheet with count 208 opens. To see the list, a copy of Excel 1.00 was patched to
a base count of 200 (the start-up code computes it as the length of a 208-byte table; the patch shortens that by
8). Entering `=FULL()` (function 202) in a macro sheet and saving gave count 208 and, at the start of section 7,
`04 "MOVE" 04 "SIZE" 04 "FULL" 01 "8" 01 "9" 0B "CANCEL.COPY" 0D "UNLOCKED.NEXT" 0D "UNLOCKED.PREV"`, then
`00 00 00` for no page breaks and no print record. The same patched Excel opens that file quietly; with one name
changed it shows "File error" but leaves the document open. The file does not say which base count wrote it,
so a reader with a different one, released 1.00 included, takes the names for page breaks. Excel 1.01 dropped
the list in both Save and Open, and later files carry no names even when their count
is higher.

1. **Column page breaks**: a sequence of chunks, each a count byte `n` (1…5) followed by `n` bytes, one column
   number per byte. Terminated by `0x00`.
2. **Row page breaks**: a sequence of chunks, each a count byte `n` (1…5) followed by `n` words, one row
   number per word. Terminated by `0x00`.

   In memory both are linked lists of 14-byte nodes holding five word slots; every node but the last is full,
   which is why a chunk never exceeds five. That the byte-sized list is columns and the word-sized list is
   rows follows from the value ranges. `SET.PAGE.BREAK` with C5 selected saves column break 1 and row break 3:
   each number is the 0-based index of the last column or row **before** the break.
3. **Print record**: `0x00` if the document has none. Otherwise `0xFF`, then a 122-byte page-setup structure,
   then three strings, each either `0x00` (absent) or a Pascal string.

   The three strings are, in order, the **page header**, the **page footer** and the **printer message** (the
   set-up string sent to a serial "TTY" printer). Default header and footer are `&f` and `Page &p`.

   The 122-byte structure is Excel's Page Setup record:

   | Offset | Size | Meaning |
   |-------:|-----:|---------|
   | 0 | 62 bytes | The first 62 bytes of the Toolbox print record (`TPrint`: version, `TPrInfo`, paper rectangle, `TPrStl`, `prInfoPT`, `TPrXInfo`), copied in and out around the system print dialogs |
   | 62 | 4 doubles | Left, right, top and bottom margins in inches (Excel's defaults 0.75, 0.75, 1, 1 in the 1.5 samples; 0.25 all round in `MATRIX`) |
   | 94 | 3 bytes | Pointer to the page header, left over from memory |
   | 97 | byte | Print row and column headings |
   | 98 | 3 bytes | Pointer to the page footer, left over from memory |
   | 101 | byte | Print gridlines |
   | 102 | 4 words | Printable-area rectangle; Excel derives print width and rows per page from it |
   | 110 | word | TTY left margin, in characters (0…256) |
   | 112 | word | TTY print width, in characters |
   | 114 | word | TTY top margin, in lines |
   | 116 | word | TTY print length, in lines |
   | 118 | 3 bytes | Pointer to the printer message, left over from memory |
   | 121 | byte | Padding after the 3-byte pointer, bringing the record to an even 122 bytes |

   Offsets 97, 101, 110–118 and the three pointers are read directly from the dialog code (dialog items "Print
   Row & Column Headings", "Page Header", "Left Margin", "Print Width", "Top Margin", "Print Length", "Printer
   Message"). The samples agree: TTY settings 9, 80, 4 and 57, printable rectangles such as (42, 23, 510,
   707), header `&f` and footer `Page &p` (or all three strings absent in `MATRIX`), and `TPrint` versions 2
   (1.00) and 3 (1.5). The record is the chosen printer driver's, its device type in `wDev`'s high byte: the
   ImageWriter's (1) in most samples, the LaserWriter's (3, 72 × 72 dots per inch) in Microsoft's `BEARINGS` and
   `JAPAN` and the `Print Laser` samples.

   How Excel prints with these settings, and its defaults for a document with no print record, are in
   [Display](Display.md), "Printing and Print Preview", and for a TTY printer, whose defaults with no record are a
   left margin of 10 rather than 9, "Printing to a TTY printer".

The file ends after this section.

---

## 15. Parsed expressions

Excel compiles every formula, and every name's definition, into a sequence of tokens it can evaluate directly,
and stores only that (§11, §12.3). The tokens are in reverse Polish order, operands before their operator:
`=A1+2` is a reference to A1, the number 2, then the addition token. Recalculation runs the tokens on a
stack. To show a formula, Excel turns the tokens back into text, so a reader that wants the text must do the
same. §15.4 covers the other direction, compiling text as Excel does.

The token stream is the direct ancestor of the BIFF2 `ptg` encoding: token numbers and operand sizes coincide wherever they could be checked ([Excel 1.x and BIFF2](Biff2.md#6-formulas) compares them).

Tokens `0x01`–`0x1F` are plain bytes. Tokens from `0x20` up carry a **class** in bits 6–5:

| Bits 6–5 | Class | Example |
|---------:|-------|---------|
| `01` | Reference: the operand is used as a reference | `0x24` |
| `10` | Value: the operand's value is used | `0x44` |
| `11` | Array: the operand is used as an array | `0x64` |

The application normalises a token byte with: *if bit 6 is set, set bit 5; keep the low 6 bits*. So `0x24`,
`0x44` and `0x64` are all the cell-reference token `0x24`, and this spec names tokens by that normalised
value. §15.4 says which class the compiler chooses.

### 15.1 Tokens with no operands (`0x03`–`0x16`)

All occur in Microsoft's samples except `07`, `0F`, `12` and `14`, which Excel compiled in experiments. `01`
and `02` are described in §12.6. The binary operators come from Excel's own operator table
([Excel's code](Code.md#tables-in-the-application)), which pairs tokens `03 04 0B 0D 07 06 05 08 11 09 10 0E 0A
0C 0F` with the characters `+ - = > ^ / * & : < , < < >` and space (the second character of `<>`, `<=` and
`>=` comes from elsewhere). So `07` is `^` and `0F` is the space, Excel's intersection operator. Excel
compiles `=2^3` to `07`, `=A1:B2 B1:C3` to `0F`, `=+A1` to `12` and `=A1%` to `14`, the same meanings as in
BIFF.

Excel 1.00's operator-character table holds `+-^*/,&:<>=!`; Excel 1.01's, 1.03's and 1.5's hold `+-^*/,&:<>=
(){};!`. The difference is in the table only: Excel 1.00 compiles `=R1C1 R1C2` (an intersection) and
`={1,2;3,4}` like 1.03 does (`Literals` and `Array Constants` samples).

| Token | Meaning | Token | Meaning |
|------:|---------|------:|---------|
| 03 | add | 0D | greater than |
| 04 | subtract | 0E | not equal |
| 05 | multiply | 0F | intersection |
| 06 | divide | 10 | union |
| 07 | power | 11 | range |
| 08 | concatenate | 12 | unary plus |
| 09 | less than | 13 | unary minus |
| 0A | less or equal | 14 | percent |
| 0B | equal | 15 | parentheses |
| 0C | greater or equal | 16 | missing argument |

### 15.2 Tokens with operands

Operand sizes for `0x19`–`0x37` come from the applications' size tables and were verified by walking every
formula in the samples; `0x38`–`0x3A` are Excel 1.5's. Tokens not listed (`0x00`, `0x18`, `0x3B` and up) do
not exist.

| Token | Operand bytes | Meaning |
|------:|--------------:|---------|
| 17 | 1 + n | String constant: length byte, characters |
| 19 | 2 (+ n + 1) | Attribute: flags byte, data byte; see the table below. If flag `0x04` is set, `data + 1` further bytes follow. |
| 1A | 7 | External sheet reference start. In a cell formula all seven bytes are left over from memory and the 1-based external-document index is in the fix-ups (§12.5). In a name definition bytes 5–6 are `00 00` and byte 7 is the index (§11). |
| 1B | 3 | External sheet reference end. The three bytes are left over from memory. |
| 1C | 1 | Error constant |
| 1D | 1 | Boolean constant |
| 1E | 2 | Integer constant (word) |
| 1F | 8 | Number constant (double) |
| 20 | 6 | Array constant: column count, row count (word), three bytes left over from memory. The elements follow in the fix-ups of a cell formula (§12.5) or after the names for a definition (§11). |
| 21 | 1 | Function, fixed argument count: function number |
| 22 | 2 | Function, variable argument count: argument count, function number. Bit 7 of the count marks a command's dialog-box form (`RUN?()`, `42 80 91`) |
| 23 | 7 | Name. In a cell formula all seven bytes are left over from memory (the first three look like a pointer) and the index is in the fix-ups (§12.5). In a name definition the first two bytes are the 1-based name index (§11) and the other five are left over. |
| 24 | 3 | Cell reference: row word, column byte |
| 25 | 6 | Area reference: first row word, last row word, first column byte, last column byte |
| 26 | 4 | Memory area: three bytes left over from memory, then the length in bytes of the subexpression that follows. Wraps a union or intersection of plain cell references; the areas it stands for are in the fix-ups (§12.5, §15.4). Recalculation takes the areas from the fix-ups and skips the subexpression: a `26` whose list is empty is a reference to no cells, #VALUE! where a value is needed (`Recalculated`, saved by a build that wrote `26` for `=A1 B1`; the compiler writes `27` with #NULL! for it, `Calc Intersections`). At recalculation Excel rewrites a memory token by its result: `26` when the areas were worked out, `27` when the expression gave an error, `28` when there was no memory to hold the list. |
| 27, 28 | 4 | Memory error and memory with no memory: forms of `26` that the compiler and recalculation write (§15.4). Operand bytes: 0, the error code (§12.4), a byte left over from memory, then the length as in `26`. The compiler writes `27` in place of a memory area that does not stand for exactly one area when a single value is needed: #NULL! (`00`) for no area, #VALUE! (`0F`) for more than one. Recalculation writes `28` when it cannot get memory for the area list. |
| 29 | 1 | Memory function: the length in bytes of the subexpression that follows. Wraps a range or union that involves a function result or a name (§15.4). |
| 2A | 3 | Deleted cell reference. The bytes look like the former row word and column (`2A 00 84 02`); nothing reads them. |
| 2B | 6 | Deleted area reference. Deleting the cells keeps the former area's bytes (`2B C0 02 C0 04 02 02`, `Array Editing`); nothing reads them. |
| 2C | 3 | Cell reference inside a name definition. Relative parts are offsets from the cell the name is used in (§11). |
| 2D | 6 | Area reference inside a name definition, with offsets as in `2C` |
| 2E | 1 | Memory function inside a name definition (the definition form of `29`; `INVOICE TEMPLATE`) |
| 2F | 1 | Memory function with no memory, in a name definition: what `2E` becomes when recalculation runs out of memory while evaluating it. The evaluator rewrites the token's low five bits to `0F`, as it turns `26`–`28` into `28`, and Open turns `2F` back into `2E` so that it is evaluated again. |
| 30 | 7 | Marked copy of `23` (name) |
| 31 | 3 | Marked copy of `24` (cell reference) |
| 32 | 6 | Marked copy of `25` (area reference) |
| 33, 34, 35 | 4 | Marked copies of `26`, `27`, `28` |
| 36 | 1 | Marked copy of `29` |
| 37 | 3 | Second marked copy of `24` |
| 38 | 2 | Excel 1.5's in-memory form of a call with an argument count to a function it numbers internally from 178. Its Save translates it; it does not appear in files. |
| 39 | 1 | Excel 1.5: function with a fixed argument count, numbered 256 or more: the number minus 256 (Save, `47`) |
| 3A | 2 | Excel 1.5: function with an argument count, numbered 256 or more: argument count, then the number minus 256 |

**Attributes** (token `19`). The flags byte says which kind:

| Flags | Name | Data byte and what follows |
|------:|------|----------------------------|
| `01` | Volatile | First token of a formula that calls a volatile function. Data byte is left over from memory. |
| `02` | IF jump | Follows IF's condition. Data = bytes to skip when the condition is false (§15.4). |
| `04` | CHOOSE jump table | Follows CHOOSE's index. Data = `n`, the number of choices; `n + 1` offset bytes follow (§15.4). |
| `08` | Skip | Follows each IF branch and each CHOOSE choice. Data = bytes to skip, minus 1, to reach the end of the IF or CHOOSE token. |
| `10` | SUM | Replaces the function token of `SUM` with one argument. Data byte is left over from memory. |

All five occur in the samples. The compiler writes `08` after each IF branch in an array formula too, but Excel
1.00's recalculation of an array formula whose IF condition is a range or array rewrites those skips to flags `00`
in place, an attribute that skips nothing, so every branch is worked out; they stay so in the saved file, and the
IF jump keeps `02` (`Array Formulas`, `Array Formulas 2`). A cell formula whose IF condition is an array constant is
rewritten the same way (`Calc Sweep`: `=IF({1,2,3},1,2)`). With a single-cell condition they stay `08`. A reader that only wants the formula text can ignore every attribute except
`10`, which stands for `SUM(…)`.

Tokens `30`–`37` are working forms. While references are being adjusted, a routine adds 13 to tokens `23`–`29`
that involve a relative reference (and 19 to a cell reference whose column falls outside a given range, giving
`37`); the matching pass subtracts the same amount to restore them. They have the same operands as the token
they stand for and are not expected in a saved file.

Row words in references:

| Bits | Meaning |
|-----:|---------|
| 15 | The row is relative |
| 14 | The column is relative |
| 13–0 | Row |

`C0 12` is relative row 18 with a relative column.

### 15.3 Function numbers

A function token holds the function's number in one byte. Appendix A lists every number with its name,
argument rules and the release that introduced it; §2.2 explains why the numbers are stable across releases.
Numbers 0–55 agree with later BIFF; from 56 on they do not (Excel 1.x inserts COLUMN.WIDTH and FORMULA at
56–57). Function 255 calls a user-defined function (§15.4).

**Names.** Excel 1.00 keeps the names as Pascal strings in its code; Excel 1.01 and later move the list to
`STR#` 257, so a translated release has its own names (the French 1.01's begin `VRAI`, `FAUX`). The numbers do
not change, so a file opens the same in any language. With `list` the list, zero-based, in 1.00–1.03:

```
number 0…33   -> list[number + 2]     (COUNT, IF, ISNA, … VALUE)
number 34, 35 -> TRUE, FALSE          (list[0], list[1])
number 36…    -> list[number]         (AND, OR, NOT, … )
```

Excel 1.5's list (280 entries) uses the same mapping for its *internal* numbers, which differ from file
numbers from 56 on; its translation table (§2.2) maps between them. Functions 176, 203 and 204 are named just
`7`, `8` and `9`, and Excel 1.5 gives them no file number.

**Function table.** Each release has a table of 10-byte entries, one per function
([Excel's code](Code.md#tables-in-the-application)): 208 entries in 1.00 and 1.03, in file order, with identical
argument rules, and in internal order in 1.5.

| Byte | Meaning |
|-----:|---------|
| 0–1 | Word: name offset and flags (below) |
| 2 | Low nibble = minimum arguments; high nibble − 1 = maximum arguments |
| 3 | Return type |
| 4 | Type the first argument accepts |
| 5 | Type the other arguments accept |
| 6–9 | How the function is implemented. Byte 7 selects a family of routines (`0x1C` for commands, `0x11` for SUM-like aggregates, `0x12` for IF and CHOOSE, `0x16` for date and financial functions, the same in 1.00 and 1.03); byte 6 is an argument to it; for commands bytes 8–9 are the segment and procedure that carry them out, in that release's numbering ([Excel's code](Code.md)). Excel 1.5's families are renumbered (`0x28` for commands). |

Bytes 0–1:

| Bits | Meaning |
|-----:|---------|
| 15–4 | The offset of the function's name in the name list. In Excel 1.00 the list is a run of Pascal strings in the application's code (COUNT is at `0x00B`, TRUE at 0); Save's function-name list (§14) reads names this way. Excel 1.03 and 1.5 build the list at start-up and use the same field as an offset into it, with different values. |
| 3–0 | Flags (below) |

Function flags:

| Flag | Meaning |
|-----:|---------|
| `0x01` | Macro sheets only: the compiler takes the function only in a macro sheet's formulas, so FORMULA of `=DOCUMENTS()` on a worksheet gives #VALUE! (`Uncompilable Text` samples) |
| `0x02` | Charts only: set on SERIES and on the unnamed placeholders 176, 203 and 204. The compiler takes a function only when this flag matches whether the active document is a chart, so these compile only in a chart's series formulas and no other function compiles there; Excel 1.00's FORMULA would not enter `=SERIES("a",R1C1,R1C2,1)` in a macro-sheet cell (`Empty Arguments` sample). Paste Function leaves them out. |
| `0x04` | Has a dialog-box form: the compiler accepts `NAME?(…)` only for functions with this flag |
| `0x08` | Volatile: set on INDEX, RAND, NOW, AREAS, ROWS and COLUMNS; formulas that call these start with `19 01` |

Type bytes are bit masks:

| Flag | Meaning |
|-----:|---------|
| `0x01` | Number |
| `0x02` | Text |
| `0x04` | Logical |
| `0x08` | Reference |
| `0x10` | Error |
| `0x20` | Command |
| `0x40` | Array |
| `0x80` | An empty argument means "not given" |

The compiler accepts an empty argument anywhere (`=ROUND(1,)` is `1E 00 01 16 41 1B`). Where the argument's
type has `0x80`, the function is told the argument was not given; elsewhere it sees 0. In Excel 1.00
`=DCOUNT(D1:D4,,F1:F2)` counts the matching records, as with no field, while `=DCOUNT(D1:D4,0,F1:F2)` gives
#VALUE! (`DCount Empty Field` sample); and `=ROUND(1,)` gives 1 and `=MID("abc",,1)` gives #VALUE!, as with 0
(`Empty Arguments` sample). The bit is on the arguments of the commands whose omitted arguments mean "leave
unchanged" or "use the dialog's setting" (STYLE, BORDER, FONT, PAGE.SETUP, CALCULATION, SORT…), OPEN's second,
INPUT's later ones and DCOUNT's field.

### 15.4 How Excel compiles formula text

A writer that wants Excel's exact bytes must follow these rules. Rules read from Excel's formula compiler
 are marked *(code)*; the others come from the function tables and the
samples. They were checked by decompiling every cell formula (including array formulas) and name definition in
the samples, Microsoft's and the ones Excel saved in experiments, and compiling the text again for the release
that saved each file (§2.3): the tokens match byte for byte, apart from the bytes §15.2 describes as left over
from memory, in every case except the pre-release 1.5 build's FORMULA calls (§2.3) and the few formulas the
unit tests list as exceptions, which Excel kept from an earlier version of the library or which A1 text cannot
express. The A1 rules were also checked against text typed into Excel 1.00 as a person types it (the `Typed`
samples, docs/Testing.md): the library compiles each text to Excel's tokens and refuses the ones Excel refuses.

Excel 1.01's compiler (identical to 1.03's) produces the same tokens as 1.00's; the two
differ only in reading text. 1.00 always separates arguments and array elements with a comma (character 44 in
its tokeniser). From 1.01 on Excel copies the system's international settings (`INTL` resource 0) at start-up
and uses their list separator (byte 2) instead: in the compiler, in the formula text it writes back (the
separator replaces the comma in its operator-character table) and in TABLE's text. 1.01 forces a
comma when the settings' country code is 0, the United States; 1.03 reads its exceptions
from a string resource instead. So the French 1.01 on a French system shows `=SOMME(A1;B1)`
for the same tokens as `=SUM(A1,B1)`. On an English system it keeps the comma, and GET.FORMULA in the French
1.01 gives `=SOMME(L[-3]C[2],L[-2]C[2])`, with `L` for row in R1C1 references, and `={1.2;3.4}` for
`{1,2;3,4}`, a full stop between array columns (`Driver French` sample); the tokens are unchanged. Its own
`INTL` 256, which the chart code loads while it works, has `.`, `,` and `;`.

**Token classes.** For a reference, area or name operand:

* Reference class (`0x2x`) when it is:
  * an operand of a range (`:`) or union (`,`) operator;
  * the whole of a name definition;
  * the macro in a call to a user-defined function;
  * a function argument whose accepted type includes reference (`0x08`).
* Value class (`0x4x`) anywhere else, including the whole of a cell formula and the operands of other
  operators.

For a function call:

* Reference class when it is in one of the first three places above.
* Array class (`0x6x`) when it is an argument that accepts arrays and the function returns an array.
* Reference class when it is an argument that accepts references and the function can return a reference.
* Value class everywhere else.

The arguments of `IF` and `CHOOSE` follow these rules like any other: `=IF(A1,NOW())` is `… 41 4C …` and
`=IF(A1,IF(B1,1))` gives the inner IF reference class (`22 02 01`), since IF's branches accept references and IF
can return one, while an IF in the condition gets value class (`If Classes`, Excel 1.00, typed and through
FORMULA alike; `formulas-1.5`, Excel 1.5). The macro sheets of the 1.00 disk (`COMMANDS`, `DB.FORM`, `REPLACE`,
`MATRIX`, `CLOCK.MS`) instead have reference class for every function call directly inside IF or CHOOSE,
`=IF(ISERROR(A2),GOTO(A15))` as `… 21 03 … 21 35 …`. Excel never recompiles a formula when it opens a file, and
1.00's compiler gives value class there, so those tokens were compiled by another build than the one that saved
them; a reader decompiles both the same way.

An argument that accepts arrays and nothing else (type `0x40`: MDETERM, MINVERSE and MMULT, Excel 1.5) takes a
reference in array class wherever it is: Excel 1.5 compiles `=MDETERM(F1:G2)` as `65 … 41 E5` and
`=INDEX(MINVERSE(F1:G2),1,1)` with the area in array class too, where TRANSPOSE's argument (`0x47`) keeps value
class (`Matrices Typed 1.5`, typed into Excel).

**Array formulas and name definitions.** In a name definition, operands of operators and arguments that accept
arrays (type bit `0x40`) take array class where the rules above give value class. In the shared expression of
an array formula (§12.6), arguments that accept arrays do too, and operands of operators only where the
operator is itself inside such an argument: Excel 1.00 and 1.5 compile `{=A1:A2*2}` with the area in value
class (`45 …`) but `{=SUM(A1:A2*B1:B2)}` with both areas in array class (`Array Formula Classes`, `Formulas 1.5
Sheet 2`). The expression as a
whole keeps the class the rules give.
`{=AVERAGE(D4-B9:B18)}` is `64 C0 03 03  65 C0 08 C0 11 01 01  04  42 01 05` (both operands of the subtraction
in array class, AVERAGE itself in value class); the definition `rads = PI()/180` is `61 13  1E 00 B4  06`.

**Function tokens** *(code)*. `21 fn` when the function's minimum and maximum argument counts are equal and it
is not written in its dialog-box form; otherwise `22 argc fn`. Functions numbered 256 and up use `39 fn` and
`3A argc fn`, with *fn* the number minus 256 (Excel 1.5's Save, `47`). The counts are those of the release
saving the file, with one exception: Excel 1.5 gave FORMULA, ACTIVATE, CLOSE, VSCROLL, HSCROLL, FORMULA.ARRAY
and FORMULA.FILL an optional argument, but its Save writes a call with only the old minimum number of
arguments in the fixed-count form, so older releases can still read it. `FORMULA(A1)` is `41 39` in every
release and `FORMULA(A1,B1)` is `42 02 39`, readable only by 1.5 (Save warns, and records that in the function
count, §5). Its Save also warns for DISPLAY with four or more arguments, PRINT with six or more, and OPEN with
three or more (Excel 1.04 already accepts a third OPEN argument; 1.03 and earlier do not). The pre-release 1.5
build in the samples lacks the exception (§2.3). Excel 1.5's Save also writes every call of a
function whose minimum and maximum argument counts are equal in the fixed-count form, whatever its argument
count byte holds, so it drops the dialog-box bit: `DATA.DELETE?()`, the only dialog-box function with a fixed
count, is `42 80 82` from Excel 1.00 and `41 82` from 1.5 (`Formulas 1.5 Sheet 5`).

**Dialog-box forms** *(code)*. A `?` directly after a function name, as in `RUN?()`, sets bit 7 of the
argument count. That forces the `22` form: `RUN?()` is `42 80 91`. It is a syntax error unless the function
has table flag `0x04`.

**SUM with one argument** *(code and samples)*. The argument, then `19 10 xx` in place of the function token.
`=SUM(A1:A3)` is `25 C0 00 C0 02 00 00  19 10 00`. SUM with any other number of arguments is an ordinary `22
argc 04`.

**IF** *(code and samples)*. In order:

1. the condition, then `19 02 n`;
2. the true branch, then `19 08 m`;
3. if there is one, the false branch, then `19 08 m`;
4. the `IF` token, `22 argc 01`.

*n* is the number of bytes from just after the `19 02 n` to the start of the false branch, or to the `IF`
token when there is no false branch. Each *m* is the number of bytes from just after that `19 08 m` to the end
of the `IF` token, minus 1. The last *m* is therefore always 2. `=IF(A1,1,2)` is:

```
44 C0 00 00   19 02 06   1E 00 01   19 08 08   1E 00 02   19 08 02   42 03 01
condition     jump       true       skip       false      skip       IF
```

**CHOOSE** *(code and samples)*. In order:

1. the index, then `19 04 n` and a table of `n + 1` bytes, where *n* is the number of choices;
2. each choice, then `19 08 m` with *m* as for `IF`;
3. the `CHOOSE` token, `22 argc B4`.

Table entry *k* is the offset of the start of choice *k* + 1, counted from the first byte of the table. The
last entry is the offset of the `CHOOSE` token, so the first entry is always `n + 1`. The compiler refuses a
CHOOSE whose code would be longer than 255 bytes. `=CHOOSE(A1,1,2)` is:

```
44 C0 00 00   19 04 02   03 09 0F   1E 00 01   19 08 08   1E 00 02   19 08 02   42 03 B4
index         jump       table      choice 1   skip       choice 2   skip       CHOOSE
```

**Numbers.** Whole numbers 0–65535 are `1E` words; other numbers are `1F` doubles (`=65535` is `1E FF FF`,
`=65536` a double, `Literals`). A minus sign directly on a number constant is folded into it: `-1` is `1F BF
F0 00 00 00 00 00 00`, not `1E 00 01 13`. A minus sign on anything else is `13`. Excel reads a constant's text to 14 significant digits and drops the
rest without rounding: `=0.12345678901234567` stores 0.12345678901234 and `=123456789012345678`
123456789012340000, each the nearest double to those digits (`Typed Numbers`, 75 constants). Excel 1.00 shows a number
constant, on its own or in an array constant, as the General format does (§7) in 21 characters: at most 14 significant
digits, rounded, with a tie at the 14th digit rounding down, and an exponent only when the number is longer than that
(`=100000000000000000000` but `=1E+21`, `Constant Texts`). GET.FORMULA gives `=0.12345678901235` for `=0.12345678901234567`, `=99999999999999` for
`=99999999999999.5` and `=1.2345678901235E-20` for `=1.2345678901234567E-20`, and SYLK writes the same text. Text with more digits therefore comes back shorter, and entering the shorter text again can give a
slightly different double: `CORRECT MACROS` defines `Tb` as a time that shows as `0.71097222222222`, whose
double differs from the stored one in the last bit.

Excel 1.00 takes a constant other than 0 only from 1E-307 up to, but not including, 1E+306, judged by its value
and not by how it is written: `=9.99999E305`, `=100E-309` and `=0.01E-305` compile, while `=0.1E307`, `=10E305`,
`=9.9E-308` and `=1E-400` are not formulas (`Constant Limits`, `Constant Range`, `Constant Edges`). The same
number typed as a constant on its own is taken as text (`1E306`, `1E-308`). Tokens from a file are not checked:
`Calc 1` holds `=1E+308*10`, which Excel calculates to `#NUM!`.

**Whole rows and columns.** Excel 1.00 shows an area that spans every column (A to IV) as rows, `=$1:$16384` or
`=1:2`, and one that spans every row (1 to 16384) as columns, `=A:B`, and accepts both forms when typed. A row
area keeps its columns absolute and a column area its rows. Typed A1 text compiles each pair to one area token,
whatever its `$` signs: `=D:E`, `=$D:E`, `=E:$E`, `=30:31` and `=$31:31` are `45` and six bytes (`Typed Columns`,
`Typed Rows`, Excel 1.00). Each operand of a range is shown this way on its own, so `=1:1:16384:16384` is a range
of two whole-row areas, `46 … 0F 25… 25… 11`, wrapped in a memory area like any range whose operands are not both
single cells; typed `=D:D:E:E` is the same. Whole rows can follow a space as the right operand of an
intersection, `=30:32 31:33`. R1C1 text, which FORMULA and the other macro commands read, compiles whole rows or
columns with a relative end differently ([Excel bugs and quirks](ExcelBugs.md#getformulas-whole-row-text-does-not-compile-back-the-same-excel-100-103)).

**Ranges.** Two cell references with `:` between them are one area token, and Excel pairs them before it
applies `:` to anything else: `=B$2:$C3:B2:C3` is the areas `B$2:$C3` and `B2:C3` joined by `11`, and
`=(A1:B2,C3):B2:C3` ends with the area `B2:C3`, not with `B2` and `C3` as two ranges (Excel 1.00's own
compilation of both through `--recompile`). `=A1:B2:C3` is the area `A1:B2` and the reference `C3`.

**Reference operands.** The operands of `:`, intersection and union, and an argument whose accepted type is
reference alone (ROW, COLUMN, AREAS), must be references: a cell, an area, a name, one of these in parentheses,
a range, union or intersection, or a call to a function that can return a reference (IF, CHOOSE, INDEX and the
others whose returned types include it, Appendix A) or to a user-defined function. Anything else is a syntax
error, so Excel 1.00 never writes it: `=A1:""`, `=SUM(A1):B2`, `=(A1+0):B2`, `=A1 SUM(B2)`, `=(A1,SUM(B2))`,
`=ROW(SUM(A1))` and `=COLUMN(NOW())` are refused, while `=IF(TRUE,A1):B2`, `=CHOOSE(1,A1):B2`,
`=INDEX(A1:C3,1,1):B2`, `=ROW(IF(TRUE,A1))` and `=ROWS(SUM(A1))` (ROWS also takes an array) compile. A minus
sign binds less tightly than `:`, so `=-A1:B2` is the negated area; `=A1:-B2` crashes Excel
([Excel bugs and quirks](ExcelBugs.md#some-refused-ranges-crash-the-compiler-excel-100)).

**Unions.** Outside a function's argument list, at the top of a formula or in parentheses, a comma is the union
operator, and it binds more tightly than every operator but range and intersection: Excel 1.00 compiles typed
`=D30:E31,F32` as a union with no parentheses, `=1+D30,E31` as `1+(D30,E31)`, `=D30,E31=1` as `(D30,E31)=1`,
`=-D30,E31` as `-(D30,E31)` and `=D30,E31%` as `(D30,E31)%` (`Typed Unions`, `Typed Ranges`). Its operands must be
references, so `=D30,1`, `=1,D30`, `=D30,-E31` and `=SUM(D30),F32` are refused. Directly in a function's
arguments the comma separates them. The same holds in a name definition, `=$C$9,$E$9,$C$10` (`INVOICE
TEMPLATE`).

**Signs on whole rows.** A sign written against digits makes a signed number before `:` is read, so typed
`=-30:31`, `=+30:31`, `=--30:31` and `=SUM(-30:31)` are refused, while `=- 30:31` (with a space), `=-$30:$31`,
`=-(30:31)` and `=1-30:31` compile (`Typed Signs`). A reader writes a sign on such an operand with a space
after it.

**TRUE and FALSE** without parentheses are `1D` constants.

**Array constants.** `{1,2;3,4}` (rows separated by `;`) is a `20` token followed by the data block of §12.5.
It takes array class (`60`) in a name definition and as a function argument (`SUM({1,2,3})`,
`TRANSPOSE({1,2})`, `INDEX({1,2},1)`, `IF(1,{1,2},0)`), and value class (`40`) at the top of a cell formula or
as an operand of an operator (`={1,2}`, `={1,2}+1`), as Excel 1.00 compiles them (`Array Constants`).

**Volatile functions.** A formula that calls a function with table flag `0x08` (INDEX, RAND, NOW, AREAS, ROWS,
COLUMNS) anywhere starts with `19 01 xx`. Formulas that call none of these never have the attribute.

**Memory tokens.** The outermost union or intersection, and the outermost range that is not a single cell or
area, is preceded by a memory token giving the length *n* of the subexpression that follows, up to and
including its last `0F`, `10` or `11`. Ranges, unions and intersections nested inside it are not wrapped
again.

* Built only from cell references and areas on this sheet, it is a **memory area**, `26 xx xx xx n`. The
  compiler also works out the areas the expression stands for and puts them in the fix-ups (§12.5): the
  operands of a union, the overlaps of an intersection, the bounding box of a range. A range or union with a
  side that stands for no area, such as an intersection of cells that do not overlap, stands for none: typed
  `=D30 E30,F32` is a #NULL! memory error (`Typed Unions`). `=SUM((A1,B2),C3)` is `26
  … 09 24… 24… 10 15 24… 42 02 04` with areas A1 and B2, and `=A1:B2 B1:C3` is `46 … 0F 25… 25… 0F` with one
  area, B1:B2.
* Where the expression stands for no area, or a single value is needed (value class) and it stands for more
  than one, it is a **memory error** instead, with no areas in the fix-ups: `=(A1,B2)` is `47 00 0F xx 09 24…
  24… 10 15` (#VALUE!), and `=A1 B1`, whose cells do not overlap, is `47 00 00 xx 09 24… 24… 0F` (#NULL!).
  Excel 1.03 compiled both (`Memory Error` and `Errors` samples). No area gives #NULL! in any class: Excel 1.00
  compiles `=SUM(($A$1 $B$2):$C$3)` to `27 00 00 xx 0F …` and `=($A$1 $B$2):$C$3` to `47 00 00 xx 0F …`
  (`Empty Intersection Ranges`).
* Otherwise (a name, a function result, another sheet) it is a **memory function**, `29 n` (`2E n` in a name
  definition).

Each takes the class a reference would in its place: `46` and `49` at the top of a cell formula, `26` and `29`
as a function's reference argument. The `Recompiled` and `Intersections` samples hold formulas Excel 1.03
compiled this way. Examples:

* `INDEX(A1:C3,1,1):C3` is `29 15` and 21 bytes: `25… 1E… 1E… 22 03 1D 24… 11`;
* `matrix:inverse` (two names) is `29 11 23… 23… 11`;
* the definition `=$C$9,$E$9,…,$C$6` (ten areas) is `2E 3A` and one 58-byte union chain.

**Signs.** A plus sign on a number constant is dropped (`=+1` is `1E 00 01`); on anything else it is token
`12`.

**`#REF!`.** A typed `#REF!` compiles to `2A`, a deleted cell reference, not the error constant `1C 17`. It
takes the operand class: `=#REF!` is `4A 00 00 00` (`Literals`, `Errors`), and a name defined as `#REF!` holds
`2A`. A name SET.NAME gives the error value itself holds the error constant, `1C 17` (`Macro Fuzz 1.5 S60 25`), which
no text compiles to.

**External references.**

* `1A`, then the operand, then `1B` (operand bytes in §15.2).
* `Budget!A1` names an entry in §8. `!A1` names the entry called `00`, which stands for the active sheet (§8). Only
  a macro sheet's formula may name the active sheet: on a worksheet `=!A1` is refused (a text import that uses it
  opens as a macro sheet, `Bang Names`; a SYLK worksheet refuses `!R1C1`, `S Sheet Ref 03`–`05`).
* In R1C1 text whatever follows the `!` that is not an R1C1 reference is a name in that document, unchecked, so
  `Other!A1` is the name `A1` in Other, not a cell, and `Other!$B$2` is refused (`S Sheet Ref`).
* A name after the `!` (`!DATABASE`) is looked up in that document's list in section 3, not in this sheet's
  names (§10).
* A call to a user-defined function on another sheet, `'COMMISSION MACROS'!Bonus(SALES)`, is `1A`, the macro's
  name token, `1B`, the arguments, then `22 (argc + 1) FF`.

**Names.** `23` and seven bytes (§15.2). A call to a user-defined function is:

1. the macro's name token, in reference class;
2. the arguments;
3. `22 (argc + 1) FF`.

**Function count.** A formula that uses a function numbered above 207 needs the document's function count (§5)
raised to at least one more than that number.

---

## 16. Chart files

Charts are not written in the worksheet format. Save hands them to a separate writer that produces a Microsoft Chart document, Finder type `MCBN`, and Open
reads them with a separate reader. This chapter comes from those routines, the chart dialogs, which show what each field means, and
the drawing code (`37` in 1.00), which works out the layout fields. Microsoft's samples are `CLOCK.CH` (from a
build before Excel 1.00: an overlay and a main chart, with free text for a clock face), `BREAK CHART` and
`PROFIT CHART` (Excel 1.5, line charts with titles, legends and up to five series). The experiment samples are
`PROFIT CHART` put through the Gallery formats (§16.10), Chart > Axes, Chart > Add Arrow, Chart > Add Legend
and Format > Patterns, and charts the library built and Excel 1.00 re-saved (`Library Column` and others).

### 16.1 Layout

```
+0      Header                         128 bytes
+128    Embedded p-code segment        header.segLength bytes
        Data area:                     <- header.dataOffset
          Chart-set header             8 bytes
          For each chart:              overlay first, then main
            Chart record               378 bytes
            X-axis scale               44 bytes, scatter charts only
            Text-object records        46 bytes each
            Text strings
            Series word list
            Data-point formats         12 bytes each
          Window                       12 bytes
          Page setup                   666 bytes
          Series lists                 <- header.seriesOffset
```

### 16.2 Header (128 bytes)

The header gives the chart format's version, the code signature, and where the data and the series lists
start.

| Offset | Size | Value | Meaning |
|-------:|-----:|-------|---------|
| 0 | word | `0x018C` | Magic. Open rejects anything else. |
| 2 | word | 1, 3 or 12 | Format version. Excel 1.00 to 1.06 write 12. Excel 1.5 writes 12, or 1 when either chart has more than 102 categories (the word at chart header offset 4): `Chart 102 Categories` is saved as 12 and `Chart 103 Categories` as 1. The layout is the same; 1.5's reader treats 1 as 12 (internally 28, whose extra bit nothing tests), while every earlier release refuses it, so the number keeps such charts from older releases. `CLOCK.CH`, on the 1.00 data disk, has 3, so it was saved by a build before the release; Excel 1.00 opens it and saves it back as 12. Excel 1.00's to 1.06's Open reject 1, treat 2 and 3 as 12, and use bit 2 and bit 3 to decide how to read fonts and series headers: of library charts of versions 0 to 28, Excel 1.00 refused only 1, and read the hidden fonts for 2, 3 and every version with bit 2 set (`Chart Version` samples). |
| 4 | word | `0x13E8` | Code signature (§4.1) |
| 6 | 6 bytes | 0 | |
| 12 | word | 1 | Number of embedded code segments |
| 14 | word | | Length of the segment |
| 16 | word | 128 | Offset of the segment |
| 18 | word | 1 or 2 | **Number of charts**: 2 when there is an overlay chart |
| 20 | word | 128 + segment length | **Offset of the data area** |
| 22 | word | | Largest point count of any series |
| 24 | word | | **Total number of series** in both series lists |
| 26 | word | | **File offset of the series lists** (absolute); 0 if there are none |
| 28 | | 0 | Zero fill to offset 128 |

The embedded segment is the application's `XCPC` 256 resource (598 bytes of p-code). Open skips it.

### 16.3 Numbers

Chart files do not store IEEE doubles. Every number is converted to Microsoft's 8-byte **decimal** format:

| Byte | Meaning |
|-----:|---------|
| 0, bit 7 | Sign (1 = negative) |
| 0, bits 6–0 | Decimal exponent + 64 |
| 1–7 | 14 BCD digits, most significant first, two per byte |

```
value = (−1)^sign × 0.d1 d2 … d14 × 10^(byte0 & 0x7F − 64)
```

Zero is eight zero bytes. A value whose exponent exceeds 63 is written as exponent 63 with all digits 9; one
below −63 as exponent −63 with digits `10 00 …`. So 1.0 is `41 10 00 00 00 00 00 00`.

### 16.4 Common sub-records

Fonts, line formats and area formats appear in several chart records in the same forms, described once here.

**Font descriptor** (4 bytes):

| Offset | Meaning |
|-------:|---------|
| 0 | Excel 1.5's colour and background (below); 1.00 to 1.04 write 0 in a new descriptor |
| 1 | Font |
| 2 | Size |
| 3 | Style (below) |

Byte 0, in Excel 1.5:

| Bits | Meaning |
|-----:|---------|
| 7–2 | Colour of the text (colour values below), when style bit 6 is clear |
| 1–0 | Background (values below) |

Background:

| Value | Meaning |
|---:|---|
| 0 | Automatic |
| 1 | Transparent |
| 2 | White out |

How Excel 1.5 draws each is in [Display](Display.md). New gives built-in text object −2 a white-out background
(§16.5) and every other descriptor automatic.

Style (byte 3):

| Bits | Meaning |
|-----:|---------|
| 7 | Set when Excel makes a descriptor (Geneva 9, plain), otherwise kept as the file has it; Excel never reads it |
| 6 | Automatic colour: Excel 1.5 draws the text in black rather than the colour in byte 0. Set when Excel makes a descriptor; 1.00 to 1.04 never read it |
| 5 | Italic |
| 4 | Bold |
| 3–0 | Not used |

In memory bytes 1 and 2 are a Macintosh font number and point size. On disk they are Microsoft Chart codes. The
font byte is 16 for New York (font 2), 1 for Geneva (font 3) and 32 for anything else, plus `0x80` for bold and
`0x40` for italic. The size byte is an index from 0 to 2: `(size − 9) / 3` for Geneva and New York and
`(size − 12) / 6` otherwise. Excel also hides the real Macintosh font number and size in spare bits nearby
(listed with each record), and restores them on load when the version has bit 2 set. For other versions it
converts the codes back, and the conversion is not the exact reverse:

| Font byte, low 6 bits | Font | Sizes for index 0, 1, 2 |
|---|---|---|
| 0–15 | Geneva | 9, 12, 18 |
| 16–31 | New York | 9, 12, 18 |
| 32–63 | System | 12, 18, 24 |

So a 15-point Geneva comes back as 18. Library charts of version 8 with codes from 0 to `0x50`, opened and saved by
Excel 1.00, came back as this table gives (`Font Codes H1` to `H4`). Font number 0 is the System font and 1 the application font, Geneva:
charts Excel makes with NEW save 1 and size 9 (the `Labels` samples), library charts 0 and 0, the System font at
12. `CLOCK.CH`'s hour labels, font byte `0xA0` and style `0xD0`, are bold.

**Line format** (4 bytes), for axis lines, gridlines, drop lines, hi-lo lines:

| Offset | Meaning |
|-------:|---------|
| 0 | Excel 1.5's colour of the line (colour values below); 1.00 to 1.04 write 0 in a new format |
| 1 | Pattern; **0 = line not shown** |
| 2 | Word: weight and flags (below) |

Line format word at offset 2, and the area format's word at offset 2:

| Bits | Meaning |
|-----:|---------|
| 15–12 | Weight (below) |
| 11 | Set when Excel makes a format; no release reads it |
| 10 | Automatic line or border: Excel 1.5's Patterns dialog shows the line as Automatic, sets the bit when Automatic is chosen and clears it when anything else is. Set when Excel makes a format; Excel 1.5's Line formats 4–6 and Scatter formats 4 and 5 clear it in the gridlines they show (§16.10). Excel 1.00 reads it only in data-point formats (§16.8) |
| 9–0 | Not used |

Line weight:

| Value | Meaning |
|---:|---|
| 0 | Hairline |
| 1 | Medium |
| 2 | Thick |

**Area format** (16 bytes), for the chart area, plot area, legend, text boxes:

| Offset | Meaning |
|-------:|---------|
| 0 | Not used |
| 1 | Border pattern (0 = none) |
| 2 | Word: border weight and flags, as the line format's (above) |
| 4 | Excel 1.5's colours (below); 1.00 to 1.04 write 0 in a new format and keep what the file has |
| 5 | Background pattern (0 = none) |
| 6 | Word of flags (below) |
| 8 | Four words: the box as top, left, height and width, in twips, worked out when the chart is drawn. The chart area's is (0, 0, height, width) of the drawing rectangle (§16.5); the plot area's is relative to it. `PROFIT CHART`'s chart area is (0, 0, 4784, 9075) and its plot area (996, 1336, 2824, 7213). |

Area format byte 4, in Excel 1.5:

| Bits | Meaning |
|-----:|---------|
| 7–4 | Background colour, of a pattern's clear pixels (colour values below): white in a new format |
| 3–0 | Foreground colour, of its set pixels: black in a new format |

Excel 1.5's colours, in area formats and font descriptors, are its eight colours in the order of the worksheet's
(§7), from a table of QuickDraw colours in Excel's code:

| Value | Colour |
|---:|---|
| 0 | Black |
| 1 | White |
| 2 | Red |
| 3 | Green |
| 4 | Blue |
| 5 | Yellow |
| 6 | Magenta |
| 7 | Cyan |

Area format word at offset 6:

| Bits | Meaning |
|-----:|---------|
| 15 | Set when a chart is loaded |
| 14 | Automatic size (text boxes); also set on load |
| 13 | Set when Excel makes a format; no release reads it |
| 12 | Automatic area: Excel 1.5's Patterns dialog shows the area as Automatic, and Excel 1.5 draws it in automatic colours. Every release sets it in a new format, and 1.00 to 1.04 never change it. Excel 1.5 clears it, and sets the background colour to white, whenever it draws an area with no background pattern or with its two colours the same: the chart area of every main chart it draws, and the plot area of a pie |
| 11–8 | Shadow: 4 for a drop shadow, which is the only value Excel 1.00 draws or lays out |
| 7–0 | Not used, except the legend's, whose low byte holds its saved font size (§16.5) |

Pattern bytes index Excel's 15 patterns, in the order the Patterns dialogs show them, with 0 meaning
invisible. "Automatic" is a separate flag where the object supports it. The patterns are 8-byte QuickDraw
patterns, from a table in Excel's code ([Excel's code](Code.md#tables-in-the-application)):

| Value | Pattern | QuickDraw pattern (rows top to bottom, bit 7 leftmost) |
|---:|---|---|
| 0 | Invisible: not drawn |  |
| 1 | Solid black | `FF FF FF FF FF FF FF FF` |
| 2 | 75% grey | `EE BB EE BB EE BB EE BB` |
| 3 | 50% grey | `55 AA 55 AA 55 AA 55 AA` |
| 4 | 25% grey | `88 22 88 22 88 22 88 22` |
| 5 | White | `00 00 00 00 00 00 00 00` |
| 6 | Horizontal stripes | `FF FF 00 00 FF FF 00 00` |
| 7 | Vertical stripes | `CC CC CC CC CC CC CC CC` |
| 8 | Diagonal stripes, down to the right (\\) | `CC 66 33 99 CC 66 33 99` |
| 9 | Diagonal stripes, up to the right (/) | `99 33 66 CC 99 33 66 CC` |
| 10 | Square grid | `80 80 80 FF 80 80 80 80` |
| 11 | Diagonal lattice | `80 41 22 14 08 14 22 41` |
| 12 | Mostly black, thin white lines up to the right | `FC F9 F3 E7 CF 9F 3F 7E` |
| 13 | Thin black lines up to the right | `03 06 0C 18 30 60 C0 81` |
| 14 | Mostly black, thin white lines down to the right | `3F 9F CF E7 F3 F9 FC 7E` |
| 15 | Thin black lines down to the right | `C0 60 30 18 0C 06 03 81` |

### 16.5 Chart record (378 bytes)

Offsets are within the on-disk record; "mem" is the offset in Excel's 392-byte chart structure that the bytes
come from and go back to.

| Offset | mem | Size | Meaning |
|-------:|----:|-----:|---------|
| 0 | 0 | 18 | Chart header (below) |
| 18 | — | 6 | Built for the file: two words, (0, 0) for a lone chart, (1, 0) for the overlay and (0, 2) for a main chart that has an overlay (ignored on load); then a word whose bits 11–8 are the overlay option flags (below), bits 15–12 0 and the low byte left over from memory |
| 24 | 20 | 16 | **Chart area** format |
| 40 | 36 | 24 | **Category axis** (axis record, below) |
| 64 | 62 | 24 | **Value axis** (axis record) |
| 88 | 88 | 44 | **Value-axis scale** (scale record, below) |
| 132 | 134 | 44 | Category-axis options, plot area and legend (below) |
| 176 | — | 78 | Zero; skipped on load |
| 254 | 178 | 4 | **Drop lines** line format (line and area charts) |
| 258 | 182 | 4 | **Hi-lo lines** line format (line charts) |
| 262 | 186 | 2 | Pointer, left over from memory |
| 264 | 188 | 2 | **Number of text objects** that follow (§16.7), including the titles |
| 266 | 190 | 46 | Built-in text object −2 (§16.7) |
| 312 | 250 | 46 | Built-in text object −1 |
| 358 | 310 | 2 | Pointer, left over from memory; skipped on load |
| 360 | 312 | 2 | Number of words in the series word list |
| 362 | 314 | 2 | **Head of the list of data-point formats** in memory, which Save walks to write them. Open builds the list, replacing this word, only when the count at 364 is not 0; otherwise it keeps the file's word, so **write 0 when there are no data-point formats**. The samples have 0 exactly when the count is 0. With `A5 A5` here and no formats, Excel 1.00 lost the chart's series and saved records it could not read back. With formats, the word is left over from memory. |
| 364 | 316 | 2 | **Number of data-point format records** |
| 366 | 318 | 12 | **Default series format** (point-format record, §16.8) |

**Overlay option flags** (offset 22, bits 11–8; mem 18, bits 15–12). Excel sets all four when it makes an
overlay chart, and hides the overlay's axes at the same time; they are clear in every main
chart.

| Bits | Meaning |
|-----:|---------|
| 11–10 | No effect: a new chart's record clears them, the reader and writer copy them, and nothing else in Excel 1.00 reads them |
| 9 | Scale the overlay's value axis over the data of both charts, so the overlay plots against the main chart's axis. Excel works it out again each time it draws the chart ([Display](Display.md), "Overlays"). |
| 8 | The same for the X axis |

Showing an overlay axis with Chart > Axes sets that axis's line pattern (`Overlay Axis` sample), not these
bits. Excel builds the six bytes on its stack and never sets the word's low byte, which is left over from memory: 0
from Excel 1.00 to 1.04, `0x3F` in a new chart and `0x0F` in the other samples from Excel 1.5.

The two built-in text objects are addressed as indices −2 and −1 of the chart's text list and are formatted
together with the axis labels by "apply to all". They are the templates for data labels: a new chart makes
both with kind 4, data label, and the label code copies object −2 for each series
whose point format has bit 11 set (one label per series) and object −1 for each data point of a series with
bit 10 set (one label per point) (§16.8). A chart Excel 1.00 makes from a sheet writes them as kind 4 in Geneva 9 (bytes 18 and 19 `03 09`) with
automatic text (flags `0x6040`), the point template also showing its value (`0x6050`); in full, object −2 is
`00 05 40 04 00 00 00 00 60 40 00 01 00 C0 00 00 0C 00 03 09 00 00 0C 00 00 00 F0 00` followed by zeros but for
`05 40 04` at 37–39, and object −1 the same with `60 50` at 8 (`Draw Excel Column`). With both blank, as early
library charts had them, Excel labels a series or point with the series' name in the System font.

**A new chart.** New makes the same record whatever the range (34 charts, the `New Charts` and `File Commands`
samples): a column chart with these bytes, in words. The fields worked out when the chart is drawn (the category
count, the gap above the plot area, the margins, the chart and plot areas' boxes, the axes' tick lengths and positions, and the
automatic scale's minimum, maximum, units and crossing) stay 0 until Excel draws it; the pointers at 130 and 358 are
left over from memory, and 360 holds the number of series.

| Offset | Words | Fields |
|-------:|---|---|
| 0 | `0400 0001 0000 0000 0000 0032 0000 0000 0000` | Header: automatic series distribution, column chart, cluster spacing 50 |
| 18 | `0000 0000 0000` | Built for the file |
| 24 | `0000 0C00 0000 F000 0000 0000 0000 0000` | Chart area: no border, no background |
| 40 | `3018 0001 00C0 0000 0000 0000 0001 0C04 0000 0C24 0000 0C00` | Category axis |
| 64 | the same | Value axis |
| 88 | 20 words of 0, `F800 0000` | Value-axis scale, all automatic |
| 132 | `0180 0100 0000 0000 0C00 0000 F000 0000 0000 0000 0000 6406 0001 00C0 0001 0C00 0005 F009 0000 0000 0000 0000` | Category-axis options, plot area and legend |
| 176 | 39 words of 0 | |
| 254 | `0000 0C00 0000 0C00` | Drop lines and hi-lo lines, not shown |
| 262 | `0000 0000` | No text objects |
| 266 | `0005 4004 0000 0000 6040 0001 00C0 0000 0C00 0309 0000 0C00 0000 F000 0000 0000 0000 0000 0005 4004 0000 0000 0000` | Built-in text object −2 |
| 312 | as at 266 with `6050` for `6040` | Built-in text object −1 |
| 358 | `0000 0000 0000 0000` | No data-point formats |
| 366 | `0001 0C00 0000 0000 B000 0000` | Default series format |

Later releases start from the same record (122 charts each from Excel 1.03, 1.04 and 1.5, the `Chart Commands`
samples). From 1.03 on every font is Geneva 10, where 1.00 has Geneva 9: the saved sizes at 58–59 and 82–83 (`0C28`)
and the bytes at 167, 285 and 331 (`0A`) ([Display](Display.md)). Excel 1.5 also sets these bytes, the colours of
each area format and the series labels' background (§16.4), and a byte left over from memory:

| Offset | 1.00–1.04 | 1.5 | Field |
|-------:|---|---|---|
| 23 | `00` | `3F` | Overlay option word, low byte, left over from memory (above) |
| 28 | `00` | `10` | Chart area format: background colour white |
| 30 | `F0` | `E0` | Chart area flags: automatic area clear, as Excel 1.5 draws the new chart before it saves it |
| 142 | `00` | `10` | Plot area format: background colour white |
| 164 | `00` | `10` | Legend area format: background colour white |
| 276 | `00` | `02` | Text object −2's font descriptor, byte 0: background white out |
| 290 | `00` | `10` | Text object −2's area format: background colour white |
| 336 | `00` | `10` | Text object −1's area format: background colour white |

Excel 1.5 also stores the category count as a word at 4–5 (below).

**Chart header** (18 bytes):

| Offset | Meaning |
|-------:|---------|
| 0 | Word of flags (below) |
| 2 | Word: **chart type** (below) |
| 4 | Byte: the number of categories, the largest point count of the chart's series, worked out when the chart is drawn (12 for `PROFIT CHART` once Excel has drawn it, 0 in overlays). The drawing code divides it by the categories between tick labels to place them. |
| 5 | Byte: not used. Excel 1.00 to 1.06 never write it (1.06 still stores the category count as a byte at offset 4), so it keeps whatever the file had (0 in a new chart). Excel 1.5 widens the category count to a word over bytes 4–5 (it stores and reads a word), so a chart Excel 1.5 saved last has 0 in byte 4 and the count here: `PROFIT CHART` has 0 and 12. Every main chart in the 1.00 and 1.03 samples that began as `PROFIT CHART` still has that 12; charts made by the library and saved by Excel 1.00 have 0. |
| 6 | Word: how far the plot area's upper edge lies below the room the chart area's border and title leave, in twips, as the chart was last laid out: the room the legend and the tick labels take above the plot area, or 0 when the plot area reaches up to the title. Excel stands the title on it when it draws the chart (docs/Display.md, "Laying out a chart"). 266 for `PROFIT CHART`'s column, line, area and scatter forms, 116 for its bar forms, 300 or 405 for its pie forms. |
| 8 | Word: % overlap (column/bar). Negative means the "Overlapped" option is on; the magnitude is the percentage. |
| 10 | Word: % cluster spacing (column/bar) |
| 12 | Word: angle of the first pie slice, degrees from vertical (0–359) |
| 14 | Two words: the top and left margins, in twips, of the chart's drawing rectangle, which Excel centres in the window's drawing size (§16.6) when it draws the chart: each is half what the rectangle leaves, rounded down, in every sample. The rectangle's height and width are in the chart area format (bytes 8–15). `PROFIT CHART`: margins 208 and 302 around 4784 by 9075, in a 5200 by 9680 drawing size (605 twips across, so 302). |

Header word 0:

| Bits | Meaning |
|-----:|---------|
| 15 | The chart has a legend. LEGEND and Chart > Add Legend set it (`Legend` sample), and only then does a click find the legend. |
| 14 | 100% |
| 13 | Stacked |
| 12 | Bars (horizontal) rather than columns |
| 11 | Vary colours by category |
| 10 | Automatic series distribution: an overlay's, and set in every chart New makes, where on a main chart it has no known effect |
| 9–2 | Overlay only: the first series in the overlay chart |

Chart type:

| Value | Type |
|---:|---|
| 1 | Column, or bar with header bit 12 |
| 2 | Line |
| 3 | Pie |
| 4 | Area |
| 5 | Scatter |

The Gallery's "Main Chart" choices map as Area → 4, Bar → 1 with bit 12 set, Column → 1, Line → 2, Pie → 3,
Scatter → 5.

**Axis record** (24 bytes on disk):

| Offset | Meaning |
|-------:|---------|
| 0 | Word: tick marks and tick labels (below) |
| 2 | Font descriptor for the tick labels |
| 6 | Word: tick-mark length in twips, worked out when the chart is drawn as the smaller side of the area being laid out divided by 70 |
| 8 | Word: where the tick labels are drawn, in twips, worked out from the tick-label position when the chart is drawn; 0 when the axis has no tick labels. A pie chart, which has no axes, keeps here the room its labels took: the category axis's holds what came off each side of the pie, the value axis's what came off above it (docs/Display.md, "Laying out a chart"). |
| 10 | Word: where the axis line is drawn, in twips, worked out from the crossing settings. In `PROFIT CHART`, whose value axis crosses before the first category, the value axis's is the plot area's left edge. |
| 12 | **Axis line** format; 0 pattern = axis hidden. Bits 9–2 of its word at +2 hold the saved Macintosh font number. |
| 16 | **Major gridlines** format. Bits 9–2 of its word at +2 hold the saved font size. |
| 20 | **Minor gridlines** format |

Axis word 0:

| Bits | Meaning |
|-----:|---------|
| 15–12 | Major tick marks (values below) |
| 11–8 | Minor tick marks |
| 7–4 | Tick-label position (values below) |
| 3 | Set on load |

Tick marks:

| Value | Meaning |
|---:|---|
| 0 | Invisible |
| 1 | Inside |
| 2 | Outside |
| 3 | Cross |

Tick-label position:

| Value | Meaning |
|---:|---|
| 0 | None |
| 1 | Next to axis |
| 2 | Low |
| 3 | High |

**Scale record** (44 bytes), for the value axis, and for scatter charts also the X axis:

| Offset | Meaning |
|-------:|---------|
| 0 | Minimum (decimal number) |
| 8 | Maximum |
| 16 | Major unit |
| 24 | Minor unit |
| 32 | Category axis crosses at |
| 40 | Word of flags (below) |
| 42 | Pointer, left over from memory; zeroed on load |

A field marked automatic holds what Excel worked out the last time it drew the chart ([Display](Display.md),
"Automatic axis scales"). On a logarithmic scale the minimum, maximum and units are exponents of ten.

Scale word 40:

| Bits | Meaning |
|-----:|---------|
| 15 | Automatic minimum |
| 14 | Automatic maximum |
| 13 | Automatic major unit |
| 12 | Automatic minor unit |
| 11 | Automatic crossing point |
| 10 | Logarithmic scale |
| 9 | Values in reverse order |

**Category-axis options, plot area and legend** (44 bytes, mem 134):

| Offset | mem | Meaning |
|-------:|----:|---------|
| 0 | 134 | Byte: value axis crosses at category number |
| 1 | 135 | Byte: crossing and order flags (below) |
| 2 | 136 | Byte: number of categories between tick labels |
| 3 | 137 | Byte: not used; nothing in Excel 1.00 reads or writes it |
| 4 | 138 | Word: non-zero (a memory pointer) when an X-axis scale record follows the chart record |
| 6 | 140 | **Plot area** format (16 bytes) |
| 22 | 156 | Word: **legend position** and saved font number (below) |
| 24 | 158 | **Legend** font descriptor |
| 28 | 162 | **Legend** area format. Its byte at +7 holds the saved legend font size. |

Byte 1:

| Bits | Meaning |
|-----:|---------|
| 7 | The value axis crosses between categories |
| 6 | The value axis crosses at the maximum category |
| 5 | Categories in reverse order |

Word 22:

| Bits | Meaning |
|-----:|---------|
| 15–13 | Legend position (values below) |
| 12–10 | Legend spacing: the space between the legend's entries and around them is (value + 2) × 40 twips. Charts Excel makes, and Microsoft's samples, have 1 (120 twips); the library's have 0 (80 twips), which Excel keeps. |
| 9 | Not used |
| 8–1 | Saved legend font number |
| 0 | Not used |

Legend position:

| Value | Meaning |
|---:|---|
| 0 | Bottom |
| 1 | Corner |
| 2 | Top |
| 3 | Vertical |

For a scatter chart the category axis is a value axis: its scale is the extra 44-byte record after the chart
record, and "reverse order" lives in that record's flags instead of bit 5 above.

### 16.6 Chart-set header and trailer

The 8-byte chart-set header is three words from memory (two pointers and the number of charts), then a byte left
over from memory (`0x6B` to `0x7E` in the samples; the same chart saved three times gave `0x7D`, `0x76` and `0x7C`)
and the byte `0x11`. Open skips it.

After the last chart:

| Size | Meaning |
|-----:|---------|
| 8 bytes | Window position and size: the top and left of the window's contents in global (screen) coordinates, then its height and width in pixels. A first window opens at 58, 4; Excel's cascade moves each new one 12 down and 8 right (73, 17; 85, 25 …). |
| 2 words | The chart's drawing width and height in twips (1/1440 inch): the window's content size less 16 pixels of scroll bar, at 72 pixels to the inch. `CLOCK.CH`'s window is 295 by 243 pixels and these are 5580 and 4540, 279 by 227 pixels. Excel scales the chart's fonts from them. |
| word | 1 if a page setup follows, else 0 |
| 62 bytes | First 62 bytes of the Page Setup record (§14), with byte 32 replaced by Fit to Page: 1 to print the chart as large as the page allows, 0 to print it at its window's size (Screen Size); docs/Display.md, "Printing a chart". |
| 58 bytes | Zero |
| 4 × 8 bytes | Decimal numbers, in inches: the top margin, the print height, the left margin and the print width. A chart's Page Setup shows Print Width and Print Height where a sheet's shows the right and bottom margins, the room the chart prints in from the left and top margins. |
| 256 bytes | Header: a Pascal string in a fixed 256-byte field |
| 256 bytes | Footer, likewise |

Without a page setup the word is 0 and 664 zero bytes follow, so the page setup is always 666 bytes. No
chart among Microsoft's samples has one; `PAGE.SETUP("Top","Bottom",0.5,0.6,0.7,0.8)` on a chart in Excel 1.00
saves the word 1, a `TPrint` record, 58 zero bytes, 0.7, 0.8, 0.5 and 0.6 (top, height, left, width, from the
arguments left, right, top and bottom, which a chart takes as left, width, top and height), then `Top` and
`Bottom` (`Chart Page Setup`). A page setup Excel makes itself, when it first prints or copies a chart as printed,
has Page Setup's defaults: margins of 1 inch top and 0.75 left, and the paper less those and the same again below
and right to print in, 9 by 7 inches on US Letter (the `Copy Printed` samples); 6 by 6 with no printer chosen.

### 16.7 Text objects

A chart's text objects are the chart title, the axis titles, any attached or free text, and arrows. The chart
record gives the count (mem 188); the 46-byte records follow the chart record (or the X-axis scale), titles
first. After all the records come their strings, one Pascal string per object **except** objects with
automatic text, which have none.

Each 46-byte record is four slices of the 60-byte memory structure: bytes 0–5, 8–37, 38–43 and 46–49. In
memory offsets:

| mem | Meaning |
|----:|---------|
| 0 | Word: horizontal position in thousandths of the chart's drawing rectangle; Excel keeps it and the box's twips position at mem 30–33 in step. The matching vertical position, mem 6, is not saved; Open works it out again. |
| 2 | Word: **kind** (bits 3–0, values below); bits 15–14 are cleared on load |
| 4 | Byte: series number (data labels) |
| 5 | Byte: point number, 255 = the whole series (data labels) |
| 8 | Pointer to the string, left over from memory |
| 10 | Word: text options (below) |
| 12 | Font descriptor |
| 16 | An arrow's line format (§16.4). Byte 17 is its pattern: 0 for text, so a non-zero byte 17 is what makes the object an **arrow**. The word at 18 holds the shaft weight in bits 13–12 (line weight values). |
| 20 | Text: bytes 20 and 21 hold the saved Macintosh font number and size. Arrow: the head word (below). |
| 22 | Area format of the text box. Bit 14 of its word at +6 is automatic size, and its box (+8) is the text's position and size in twips. |
| 38, 46, 48 | The arrow's other end, held as mem 0 and mem 30–33 hold the first: thousandths at 38 (and 44, not saved), twips at 46 and 48. The arrowhead is drawn at this end: in the `Arrow` and `Arrow Heads` samples it is the end with the larger x, where Excel 1.00 draws the head. |

Text options (mem 10):

| Bits | Meaning |
|-----:|---------|
| 13 | Automatic text |
| 12 | Vertical orientation |
| 11–9 | Horizontal alignment (values below) |
| 8–6 | Vertical alignment (values below) |
| 5 | Show key |
| 4 | Show value |

Arrow head word (mem 20):

| Bits | Meaning |
|-----:|---------|
| 13–12 | Head width (values below) |
| 9–8 | Head length, 0 meaning no head (values below) |
| 7 | The head is open rather than filled |

An arrow is a free object (kind 6) with automatic text and no string; Chart > Add Arrow makes one, and its
Format > Patterns dialog sets the fields above (`Arrow`, `Arrow Patterns` and `Arrow Heads` samples, Excel
1.00).

Text kind:

| Value | Meaning |
|---:|---|
| 1 | Chart title |
| 2 | Category-axis title |
| 3 | Value-axis title |
| 4 | Data label |
| 6 | Free text, or an arrow when mem 17 is not 0: the hour labels of `CLOCK.CH`, and "Break-even Point" and its arrow in `PROFIT CHART` |

Horizontal alignment:

| Value | Meaning |
|---:|---|
| 0 | Centre |
| 1 | Left |
| 2 | Right |

Vertical alignment:

| Value | Meaning |
|---:|---|
| 0 | Bottom |
| 1 | Centre |
| 2 | Top |

Arrow head width:

| Value | Width |
|---:|---|
| 0 | Narrow |
| 1 | Medium |
| 2 | Wide |

Arrow head length, which is also whether there is a head:

| Value | Length |
|---:|---|
| 0 | No head (the dialog's first head style) |
| 1 | Short |
| 2 | Medium |
| 3 | Long |

With a head, bit 7 chooses the dialog's second head style (open, bit set) or third (filled, bit clear).

On load the titles (kinds 1–3) of the main chart are moved out of the list into Excel's three title slots.

### 16.8 Data-point formats and the series word list

The **series word list** is one word per series of the chart (count at mem 312): the memory pointers to the
chart's series structures, which the drawing code collects into a list. Left over from
memory; Open skips it.

**Data-point format records** (12 bytes each, count at mem 316) override the default series format (mem 318,
same layout) for one series, or for one point of a single-series chart such as a pie. Excel finds a series'
record by its byte 6.

| Offset | Meaning |
|-------:|---------|
| 0 | Excel 1.5's colour of the line or border (§16.4) |
| 1 | Line or border pattern |
| 2 | Word: line weight and automatic line (below) |
| 4 | Area pattern |
| 5 | Excel 1.5's foreground colour of the area, of its pattern's set pixels (§16.4), and of the marker's |
| 6 | Series number; in a chart with one series, the point (category) number, from 0 (the `Point Markers` sample's overrides are points 8 and 10) |
| 7 | Marker (below) |
| 8 | Word of flags (below) |
| 10 | Word: how far a pie slice is pulled out, as a percentage of the radius: 25 for the first slice of Pie format 3 (a point record), 20 for every slice of Pie format 4 (the default series format). GALLERY.PIE stores it as a word, and the code that works out which Pie format a chart has tests the whole word. |

Point format word 2:

| Bits | Meaning |
|-----:|---------|
| 15–12 | Line or border weight (line weight values, §16.4) |
| 11 | Set when a format is made, never read |
| 10 | Automatic line or border |
| 9–0 | Not used |

Point format word 8:

| Bits | Meaning |
|-----:|---------|
| 15 | Automatic marker |
| 14 | Not used |
| 13 | Set when a format is made, never read |
| 12 | Automatic area |
| 11 | A data label for the series, made from built-in text object −2 (§16.5) |
| 10 | A data label on each data point, made from built-in text object −1 |
| 9 | The labels show percentages (for a pie the label code totals the series); Pie format 6 sets it with bit 10 |
| 8 | Not used |
| 7–0 | Excel 1.5's background colour of the area, of its pattern's clear pixels (§16.4), and behind the marker |

Excel clears a point-format record when it makes one, and Excel 1.00 to 1.04 never read or write bytes 0 and 5
or bits 8–0 of word 8, so they are 0. Excel 1.5's Patterns dialog sets the three colours, which give way to its
automatic colours while the line or area is automatic.

Marker, in the order of the Marker Pattern dialog (`Point Markers` sample, Excel 1.00):

| Value | Marker |
|---:|---|
| 0 | None |
| 1 | Filled diamond |
| 2 | Hollow diamond |
| 3 | Filled square |
| 4 | Hollow square |
| 5 | Filled triangle |
| 6 | Hollow triangle |
| 7 | X |
| 8 | Asterisk |
| 9 | Short horizontal dash |

### 16.9 Series records

The series lists start at the absolute file offset in header word 26. The first list holds the series flagged
with header bit 10, the second the rest; the header (word 24) gives the total. Every series in the samples has
bit 10 set. A chart whose only series lacks it opens and saves in Excel 1.00, but Excel draws nothing of it,
not even the title or axes. A chart file carries a **copy of the plotted data**, not just references to it.
Each series is:

| Size | Meaning |
|-----:|---------|
| word | Total length of this record, or 0 for the last record of a list (the next record then follows its strings) |
| word | Offset from the start of the record to the second array (4 + 98 + the first array). The first array can hold strings, so this is how a reader finds the second. |
| 98 bytes | Series header (below) |
| n × 8 bytes, or n strings | First array, `n` = point count: decimal numbers, or `n` Pascal strings for a text series (type 3). A numeric array shorter than `n` is padded with 1, 2, 3 … |
| n × 8 bytes | Second array, decimal numbers; the strings follow it |
| Pascal string | Series name |
| 2 strings | Two label strings, each one length byte, the first part, `.`, and as much of the second part as fits in 255. For a series of its own with no second part, Excel 1.00 writes the series name and `.` in both (`Series 1.`). A series New makes from a sheet has the series name as the first part and `X` and `Y` as the second (`Sales.X`, `Sales.Y`; `.X` and `.Y` with no name). |
| Pascal string | Multiplan link: `1B 06` (the bytes `02 1B 06`) or empty (below) |
| Pascal string | Name of the source document. Excel 1.x plots only data on a document: a series without one opens and draws in Excel 1.00, but its SERIES formula shows bytes left over from memory as the document name. |
| Pascal string | Second reference, the values, **as formula text** in R1C1 form without `=` or the document (`R26C7:R37C7` in `PROFIT CHART`, whose document is `BREAKEVEN`). An empty reference gets a short string left over from memory when Excel saves (5 bytes in every chart Excel 1.00 re-saved in the experiments). |
| Pascal string | First reference, the categories, likewise. Excel shows an empty one held as literal text (header word 14) as just the document name: `=SERIES("S1",Data!,Data!R2C1:R2C3,1)`. |
| 4 bytes | Four empty strings |

A zero word ends the series section.

The **Multiplan link** is Microsoft Chart's mark for a series linked to a Multiplan document. Excel reads only
whether the string is exactly `1B 06`, and writes `1B 06` for a series that has a source document and the mark,
and an empty string otherwise. New marks a series when its source document was opened from a SYLK or Multiplan
file, and drawing the chart drops the mark when the source document is open and was opened from anything else, an
Excel file, text or WKS among them. Open keeps the mark. Every series of the charts Excel made itself in the
samples is unmarked; the `Draw` charts, which the library built before it stopped writing the mark, have it.

In a **Microsoft Chart file** (version bit 3 clear) Open ignores header words 14 and 16 and decides how each
reference is held from the mark and the text:

| Series | Source document | Reference | Held as (bits 15–14) |
|---|---|---|---:|
| Unmarked | None | Either | 1, the chart's own data |
| Marked | Read | Empty | 1 |
| Marked | Read | A cell or range in R1C1 form | 3, formula |
| Marked | Read | Anything else | 2, literal text |

A cell is `R`, digits, `C`, digits, `R` and `C` in either case. Excel 1.00 accepts a cell or two cells joined by
`:` (`R1C1:R1C4`), and Multiplan's ranges written as one cell with `:` and digits after the row, the column or
both (`R1:3C2`, `R2C1:3`, `R1:2C3:4`); no spaces.
Excel 1.00–1.06 open versions 2 and 3 as version 12, and Excel 1.5 opens version 1 as Excel 1.5's own, so this
applies to versions 0 and 4–7 only (`Chart Version`).

**Series header** (98 bytes). Open uses only the fields marked †; the rest are constants Excel writes for
Microsoft Chart.

| Offset | Size | Meaning |
|-------:|-----:|---------|
| 0 † | word | Series type and flags (below) |
| 2 † | word | Format of the first array (below) |
| 4 † | word | Format of the second array, as word 2 |
| 6 | 2 bytes | 10, 10 |
| 8 | 2 words | 60, 60 |
| 14 † | word | How the first reference is held, and the first array's number format (below) |
| 16 † | word | The same for the second reference and array |
| 22 | 2 words | Copied from the series structure: pointers, left over from memory |
| 26 | 4 × 8 bytes | Four decimal numbers, all 1.0 |
| 60 † | 2 words | Point count, twice |
| 64 | 4 bytes | 0, 1, 1, 0 (byte 66 † is used for date series) |
| 68 | 11 words | All 2 |

Series word 0:

| Bits | Meaning |
|-----:|---------|
| 15–13 | Series type (values below) |
| 11 | Always 1 |
| 10 | The series belongs to the first list |
| 7 | Always 1 |

Series words 2 and 4:

| Bits | Meaning |
|-----:|---------|
| 14–13 | Always 2 |
| 12–10 | Format class of the array (below) |
| 9–6 | Its sub-code |
| 5–4 | Word 2 only: always 1 |

Series words 14 and 16:

| Bits | Meaning |
|-----:|---------|
| 15–14 | How the reference is held (below) |
| 13–8 | Excel number-format index of the array. New gives the format its cells share, a blank cell counting as General, or 63 when they differ, which labels each point in its own cell's format ([Display](Display.md)). |

How the reference is held:

| Value | Meaning |
|---:|---|
| 0 | None: word 14 of a series New makes with no categories, the whole word 0 |
| 1 | The chart's own data, which the SERIES formula shows as an array constant (`{1,2,3}`): what Open gives a Microsoft Chart series with no document (above) |
| 2 | Literal text |
| 3 | Formula |

A reference held as a formula is R1C1 reference text, as above. Excel 1.00 opens and saves a chart whose formula
reference is not (Excel 1.00's `Column Fill`, whose values reference holds bytes left over from memory and whose
categories reference is `=R1C1:R1C3`). Excel 2.2 will not convert it
([Testing](Testing.md#running-it-in-mame)).

Series type:

| Value | Meaning |
|---:|---|
| 0 | Dates |
| 1, 2 | Numbers |
| 3 | Text categories |

New writes type 3 when any category cell holds text and type 1 otherwise, dates included; a series with no
categories is type 1.

Save gives words 2 and 4 the class and sub-code of the array's number format in word 14 or 16:

| Number format | Class | Sub-code |
|---|---:|---:|
| 1 (`0`), 3 (`#,##0`) | 1 | 0 |
| 2 (`0.00`), 4 (`#,##0.00`) | 1 | 2 |
| 5 (`$#,##0`) | 4 | 0 |
| 6 (`$#,##0.00`) | 4 | 2 |
| 7 (`0%`) | 5 | 0 |
| 8 (`0.00%`) | 5 | 2 |
| Any other, General, dates, custom formats and 63 among them | 2 | 0 |

For files from Excel (version bit 3 set) Open takes the format
indices from words 14 and 16 directly. For older Microsoft Chart files it derives them: the values' format from
word 4's class and sub-code, and the categories' from word 2's for a number series, General for text categories,
and for dates from byte 66 (below).

| Class | Format, sub-code 0 | Format, other sub-codes |
|------:|---|---|
| 0 | 9 (`0.00E+00`) | 9 |
| 1 | 1 (`0`) | 2 (`0.00`) |
| 2 | 0 (General) | 0 |
| 3 | 1 | 1 |
| 4 | 5 (`$#,##0`) | 6 (`$#,##0.00`) |
| 5 | 7 (`0%`) | 8 (`0.00%`) |
| 6–7 | None: Open sets no format and keeps a value left over from memory, 2 (`0.00`) in the experiments | as for sub-code 0 |

Library charts of version 4 with every class and sub-code, opened and saved by Excel 1.00, came back with these
formats in word 16 (`Format Class 0` to `7`).

Date categories, from byte 66:

| Byte 66 | Format |
|---|---|
| All of bits 3, 2 and 0 set | 10 (`m/d/yy`) when bits 5–4 of word 2 are 0, else 11 (`d-mmm-yy`) |
| Bits 3 and 2 set | 12 (`d-mmm`) |
| Bits 2 and 0 set | 13 (`mmm-yy`) |
| Otherwise | 10 |

The first series' values format is also the format of the value axis's labels (and a scatter chart's X labels),
and each series' is the format of its point labels ([Display](Display.md#drawing-a-chart)).

### 16.10 Gallery formats

What each Gallery format, and COMBINATION, sets in the main chart in Excel 1.00, from a column chart of three
series put through every format by the macro commands GALLERY.AREA, GALLERY.BAR, GALLERY.COLUMN, GALLERY.LINE,
GALLERY.PIE, GALLERY.SCATTER and COMBINATION, alone and one after another, and saved (`Chart Commands`, 122
charts). The 1.03 samples `Area Drop Lines`, `Area Labels`, `Bar Stacked`, `Combination`, `Line Log Scale`, `Pie
Exploded`, `Pie Exploded All`, `Pie Percentages` and `Scatter` agree. What the macro commands give is in
[Calculation](Calculation.md), "Chart commands".

**What every format resets.** Before it sets its own options, a format resets the main chart: the type and the
header's bits 14–11 (bar, stacked, 100%, colours vary by category), the overlap (word 8), both axes' major and
minor gridlines (pattern 0) and tick-label position (next to axis), the drop and hi-lo lines (pattern 0), the
value-axis scale (all automatic, not logarithmic), the X-axis scale (removed, or a new all-automatic one for a
scatter chart), the category-axis crossing bit (offset 133, `0x80`, set), the default series format (a new
chart's, §16.5) and the data-point formats (none). The legend, the fonts, the areas, the axes' lines and the text
objects stay, and so does an overlay chart, but for COMBINATION. The series word lists follow the new type
(below).

| Format | 1 | 2 | 3 | 4 | 5 | 6 | 7 |
|--------|---|---|---|---|---|---|---|
| Area | stacked | stacked 100% | stacked, solid drop lines | stacked, solid major gridlines on both axes | stacked, series data labels | — | — |
| Bar, Column | plain | colours vary by category | stacked, overlap 100% | overlap 30% | stacked 100%, overlap 100% | solid value-axis major gridlines | data-point labels |
| Line | lines and markers | lines only (automatic marker off) | markers only (line pattern 0, automatic line off) | 50% grey value-axis major gridlines | 50% grey major gridlines on both axes | logarithmic value axis, 50% grey value-axis major and minor gridlines | markers and solid hi-lo lines (line pattern 0, automatic line off) |
| Pie | colours vary by category | colours do not vary; white lines (automatic line off), solid areas (automatic area off), series data labels | first slice pulled out 25% (a data-point format for point 0) | every slice pulled out 20% (the default series format) | series data labels | data-point labels showing percentages | — |
| Scatter | markers | automatic line off | solid major gridlines on both axes | logarithmic value axis, solid value-axis major and minor gridlines | logarithmic value and X axes, solid major and minor gridlines on both axes | — | — |
| Combination | column chart, line overlay | column chart, line overlay whose value axis shows, crossing at the last category | line chart, overlay as in 2 | stacked area chart, column overlay | — | — | — |

The Gallery dialogs show six formats (Area five, Scatter four); Bar, Column and Line format 7 and Scatter format 5
are reached only by the macro commands. Bar formats set header bit 12, stacked formats bit 13 and 100% formats bit
14; "colours vary" is bit 11 (§16.5). Series and data-point labels are bits 11 and 10 of the point-format record's
flags, percentages bit 9 (§16.8); "solid" is pattern 1 and "50% grey" pattern 3 (§16.4).

Every area format, and line formats 1–6, clear the crossing bit at 133; line format 7 sets it.

Excel 1.03, 1.04 and 1.5 make the same changes (`Chart Commands` in each release), from their own new chart (§16.5),
but for two in 1.5: Line format 6 also shows the category axis's major gridlines in 50% grey, and Line formats 4–6
and Scatter formats 4 and 5 clear bit 10 of the word of each gridline they show (§16.4), which a later format's reset
leaves clear. Gallery formats leave the plot area's automatic-area bit (offset 144, bit 12) as it is: Excel 1.5
clears it when it draws a pie (§16.4), so it is clear in a chart that is or has been a pie.

**COMBINATION** resets the main chart as above, gives it the format's type, and replaces any overlay with a new
one: a new chart's record (§16.5) of the format's overlay type with both axes' lines at pattern 0 and the four
overlay option flags set. Format 2 and 3's overlay shows its value axis (line pattern 1) and crosses at the last
category (offset 133, bit `0x40`).

**Which series each chart plots.** A new overlay plots the later half of the series: its first series (the series
word list's first word) is (n + 1) ÷ 2 + 1 of n, rounding down, and the main chart plots those before it. A pie
plots only its first series; with a pie main chart, the overlay plots every series after the first. Changing the
main chart's type (a Gallery format or MAIN.CHART.TYPE) rebuilds both lists from the overlay's first series.

---

## 17. Recipes

### 17.1 Reading

1. Check that the word at offset 0 is `0x5327`, and read the format version at offset 2: 17, or 18 for Excel
   1.5's extended files (§2.1).
2. Seek to the offset in the word at 22. Read the function count (§5); it tells you the newest functions the
   formulas may use.
3. Read the 630-byte state block. Compute `nRows` and `nCols` (§6.1).
4. Read the kind byte and the section table. Convert each entry with `hi × 512 + lo` (§1.2).
5. Skip the extra header (a word count, then that many bytes).
6. Section 0: the number-format count and the user formats, with 3-slot descriptors in version 17 and 4-slot
   ones in version 18 (§7).
7. Section 1: the external-document table, then `nRows` row-index words (§8).
8. Section 2: `nRows × nCols` six-byte cell entries (§9). For each entry of type 2, 3, 5 or 6, read its record
   at `section5 + (word0 << 4) + (word1 >> 12)` (§12).
9. Section 3: if the section is not empty, read one `0x00`-terminated list of names per external document
   (§10).
10. Section 4: names until the `0x00` terminator, then the data of any array constants in their definitions
    (§11).
11. Section 6: windows, with 41-byte states in version 17 and 129-byte ones in version 18 (§13).
12. Section 7: page breaks and the print record (§14).

For formulas, walk the token stream (§15.2) to find how many fix-ups follow the expression (§12.5), and
decompile the shared expression of array formulas from their anchor cell (§12.6). Name function numbers with
Appendix A.

### 17.2 Writing

A writer that copies the samples' choices produces files every Excel 1.x can open, as long as it writes
version 17 and uses only functions 0–207:

1. **Header.** Write the 24-byte header with two code segments and signature `0xAB27`. The data offset at word
   22 must be correct, since Open reads only that. The segments only matter when another document links to
   this one while it is closed (§4.1):
   * Excel 1.00 and 1.03 recognise their own signature and use their own copy of the code, so empty segments
     (length 0, offset 24) work with them.
   * A build with a different signature would load the file's copy instead. To support such builds, copy both
     segments from a sample.
2. **Data area.**
   * The function count: 208, or one more than the highest function number used (§5).
   * The 630-byte state block. Copy a sample's block, set the grid size (§6.1) and anything else you need, and
     leave the cached print values zero (§6).
   * The kind byte: `0x10` or `0x40`.
   * A placeholder for the section table.
   * The extra header: `00 01 00`, as Excel 1.01 and later write, or `00 00` as 1.00 does.
3. **Sections 0–1.** Section 0 is `13 00` (19 built-in formats, no user formats), or the user formats. Section
   1 is `00 00` for no external documents, then the row-index words, which can all be zero.
4. **Section 2.** Reserve `nRows × nCols × 6` bytes and fill them in as you write the cell data. Every cell
   needs an entry; an empty cell is type 0.
5. **Sections 3 and 4.** Section 3 is empty unless there are external documents. Section 4 is the names in
   alphabetical order, ignoring case and accents (§11), `00`, then any array-constant data. Name tokens refer to
   names by position in this order, so sort the names before compiling formulas that use them.
6. **Section 5.** The cell data, in cell-table order. Set each data cell's offset fields as you go: the offset
   from the start of section 5, with bits 19–4 in word 0 and bits 3–0 in bits 15–12 of word 1. Cell data is
   therefore limited to 1 MB.
7. **Sections 6 and 7.** Section 6 is the window records (§13), then `00`; every sample has exactly one.
   Section 7 is `00 00 00` for no page breaks and no print record.
8. Seek back and write the section table as stream positions (§1.2).

**The smallest file.** Sections 3, 4, 6 and 7 can be their terminators alone: no names (`00`), no window
(`00`) and no page breaks or print record (`00 00 00`). An empty worksheet written that way is 701 bytes, and
Excel 1.00, 1.03 and 1.5 all open it. Saving it back, they add their five built-in names, undefined. A sheet
with no window record opens with no window, so it is open but not shown, and Excel saves it back without one.
Every byte counts: cut off any part, even the three bytes of section 7, and Excel 1.00 and 1.5 refuse the
file, while Excel 1.03 stops with a system error on that last case.

Compile formulas with the rules of §15.4 for Excel 1.00–1.03 unless the file is meant for a later release.

This recipe reproduces the samples byte for byte, and files written with it open in Excel 1.00, 1.03 and 1.5
(docs/Testing.md). A formula's stored value is what Excel shows until it recalculates, and Excel does not
recalculate a loaded formula until something it depends on changes. Set state word `0x018` to 1 to have Excel
recalculate the sheet when it opens it (§6; five 1.00 samples and seven 1.5 samples are saved that way).

---

## 18. Open questions

None.

---

## Appendix A. Functions

Every function number a file can contain, as Excel's own tables define it: names from `STR#` 257, argument
rules from the function tables (§15.3), and numbers 208–291 from Excel 1.5's translation table (§2.2).

* **Args**: the minimum and maximum number of arguments. A function with a single count uses token `21`; any
  other uses `22` (§15.4).
* **Returns**, **First**, **Others**: what the function returns and what its first and later arguments accept:
  **N** number, **T** text, **L** logical, **R** reference, **E** error, **C** command, **A** array, **?**
  type bit `0x80`: an empty argument means "not given" (§15.3).
* **Flags**: **M** macro sheets only, **D** has a dialog-box form (`NAME?(…)`), **V** volatile (formulas start
  with `19 01`), **X** cannot be used in a cell formula (flag `0x02`, §15.3).
* **Since**: the first release with the function (§2.1).
* **Changed in 1.5**: argument rules Excel 1.5's table gives instead. A file saved by 1.5 follows them, except
  that a call using only the old arguments keeps the old encoding (§15.4); one saved by an earlier release
  follows the main columns.

Numbers marked unused are never assigned. Function 255 is not in the table: it calls a user-defined function
(§15.4).

| No. | Name | Args | Returns | First | Others | Flags | Since | Changed in 1.5 |
|----:|------|-----:|---------|-------|--------|-------|-------|----------------|
| 0 | COUNT | 1–14 | N | NREA | NREA |  | 1.00 |  |
| 1 | IF | 2–3 | NTLRCA | LA | NTLRECA |  | 1.00 |  |
| 2 | ISNA | 1 | L | NTLE | – |  | 1.00 |  |
| 3 | ISERROR | 1 | L | NTLE | – |  | 1.00 |  |
| 4 | SUM | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 5 | AVERAGE | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 6 | MIN | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 7 | MAX | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 8 | ROW | 0–1 | NA | R | – |  | 1.00 |  |
| 9 | COLUMN | 0–1 | NA | R | – |  | 1.00 |  |
| 10 | NA | 0 | NT | – | – |  | 1.00 |  |
| 11 | NPV | 2–14 | N | N | NRA |  | 1.00 |  |
| 12 | STDEV | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 13 | DOLLAR | 1–2 | T | N | N |  | 1.00 |  |
| 14 | FIXED | 1–2 | T | N | N |  | 1.00 |  |
| 15 | SIN | 1 | N | N | – |  | 1.00 |  |
| 16 | COS | 1 | N | N | – |  | 1.00 |  |
| 17 | TAN | 1 | N | N | – |  | 1.00 |  |
| 18 | ATAN | 1 | N | N | – |  | 1.00 |  |
| 19 | PI | 0 | N | – | – |  | 1.00 |  |
| 20 | SQRT | 1 | N | N | – |  | 1.00 |  |
| 21 | EXP | 1 | N | N | – |  | 1.00 |  |
| 22 | LN | 1 | N | N | – |  | 1.00 |  |
| 23 | LOG10 | 1 | N | N | – |  | 1.00 |  |
| 24 | ABS | 1 | N | N | – |  | 1.00 |  |
| 25 | INT | 1 | N | N | – |  | 1.00 |  |
| 26 | SIGN | 1 | N | N | – |  | 1.00 |  |
| 27 | ROUND | 2 | N | N | N |  | 1.00 |  |
| 28 | LOOKUP | 2–3 | NTL | NTL | RA |  | 1.00 |  |
| 29 | INDEX | 2–4 | NTLRA | RA | N | V | 1.00 |  |
| 30 | REPT | 2 | T | T | N |  | 1.00 |  |
| 31 | MID | 3 | T | T | N |  | 1.00 |  |
| 32 | LEN | 1 | N | T | – |  | 1.00 |  |
| 33 | VALUE | 1 | N | T | – |  | 1.00 |  |
| 34 | TRUE | 0 | L | – | – |  | 1.00 |  |
| 35 | FALSE | 0 | L | – | – |  | 1.00 |  |
| 36 | AND | 1–14 | L | LRA | LRA |  | 1.00 |  |
| 37 | OR | 1–14 | L | LRA | LRA |  | 1.00 |  |
| 38 | NOT | 1 | L | L | – |  | 1.00 |  |
| 39 | MOD | 2 | N | N | N |  | 1.00 |  |
| 40 | DCOUNT | 3 | N | R | NTR? |  | 1.00 |  |
| 41 | DSUM | 3 | N | R | NTR |  | 1.00 |  |
| 42 | DAVERAGE | 3 | N | R | NTR |  | 1.00 |  |
| 43 | DMIN | 3 | N | R | NTR |  | 1.00 |  |
| 44 | DMAX | 3 | N | R | NTR |  | 1.00 |  |
| 45 | DSTDEV | 3 | N | R | NTR |  | 1.00 |  |
| 46 | VAR | 1–14 | N | NRA | NRA |  | 1.00 |  |
| 47 | DVAR | 3 | N | R | NTR |  | 1.00 |  |
| 48 | TEXT | 2 | T | N | T |  | 1.00 | first NTL |
| 49 | LINEST | 1–2 | A | RA | RA |  | 1.00 |  |
| 50 | TREND | 1–3 | A | RA | RA |  | 1.00 |  |
| 51 | LOGEST | 1–2 | A | RA | RA |  | 1.00 |  |
| 52 | GROWTH | 1–3 | A | RA | RA |  | 1.00 |  |
| 53 | GOTO | 1 | C | R | – | M | 1.00 |  |
| 54 | HALT | 0 | C | – | – | M | 1.00 |  |
| 55 | RETURN | 0–1 | C | NTLRECA | – | M | 1.00 |  |
| 56 | COLUMN.WIDTH | 0–2 | L | N? | TR? | M D | 1.00 |  |
| 57 | FORMULA | 1 | L | NTLA | – | M | 1.00 | args 1–2, first NTLA?, others TR? |
| 58 | PV | 3–5 | N | N | N |  | 1.00 |  |
| 59 | FV | 3–5 | N | N | N |  | 1.00 |  |
| 60 | NPER | 3–5 | N | N | N |  | 1.00 |  |
| 61 | PMT | 3–5 | N | N | N |  | 1.00 |  |
| 62 | RATE | 3–6 | N | N | N |  | 1.00 |  |
| 63 | MIRR | 3 | N | RA | N |  | 1.00 |  |
| 64 | IRR | 1–2 | N | RA | N |  | 1.00 |  |
| 65 | RAND | 0 | N | – | – | V | 1.00 |  |
| 66 | MATCH | 2–3 | N | NTL | NRA |  | 1.00 |  |
| 67 | DATE | 3 | N | N | N |  | 1.00 |  |
| 68 | TIME | 3 | N | N | N |  | 1.00 |  |
| 69 | DAY | 1 | N | N | – |  | 1.00 |  |
| 70 | MONTH | 1 | N | N | – |  | 1.00 |  |
| 71 | YEAR | 1 | N | N | – |  | 1.00 |  |
| 72 | WEEKDAY | 1 | N | N | – |  | 1.00 |  |
| 73 | HOUR | 1 | N | N | – |  | 1.00 |  |
| 74 | MINUTE | 1 | N | N | – |  | 1.00 |  |
| 75 | SECOND | 1 | N | N | – |  | 1.00 |  |
| 76 | NOW | 0 | N | – | – | V | 1.00 |  |
| 77 | AREAS | 1 | N | R | – | V | 1.00 |  |
| 78 | ROWS | 1 | N | RA | – | V | 1.00 |  |
| 79 | COLUMNS | 1 | N | RA | – | V | 1.00 |  |
| 80 | OFFSET | 3 | R | R | N | M | 1.00 |  |
| 81 | ABSREF | 2 | R | T | R | M | 1.00 |  |
| 82 | RELREF | 2 | T | R | R | M | 1.00 |  |
| 83 | ARGUMENT | 0–3 | L | T? | NR? | M | 1.00 |  |
| 84 | SEARCH | 2–3 | N | T | T |  | 1.00 |  |
| 85 | FORMAT.NUMBER | 0–1 | L | T | – | M D | 1.00 |  |
| 86 | ALIGNMENT | 0–1 | L | N | – | M D | 1.00 |  |
| 87 | STYLE | 0–2 | L | L? | L? | M D | 1.00 |  |
| 88 | BORDER | 0–5 | L | L? | L? | M D | 1.00 |  |
| 89 | CELL.PROTECTION | 0–2 | L | L? | L? | M D | 1.00 |  |
| 90 | CLEAR | 0–1 | L | N | – | M D | 1.00 |  |
| 91 | EDIT.DELETE | 0–1 | L | N | – | M D | 1.00 |  |
| 92 | INSERT | 0–1 | L | N | – | M D | 1.00 |  |
| 93 | CUT | 0 | L | – | – | M | 1.00 |  |
| 94 | COPY | 0 | L | – | – | M | 1.00 |  |
| 95 | PASTE | 0 | L | – | – | M | 1.00 |  |
| 96 | FILL.RIGHT | 0 | L | – | – | M | 1.00 |  |
| 97 | FILL.DOWN | 0 | L | – | – | M | 1.00 |  |
| 98 | TRANSPOSE | 1 | A | NTLA | – |  | 1.00 |  |
| 99 | ERROR | 0–2 | L | L | R | M | 1.00 |  |
| 100 | SELECT | 1–2 | L | TR? | TR? | M | 1.00 |  |
| 101 | STEP | 0 | L | – | – | M | 1.00 |  |
| 102 | DEFINE.NAME | 0–4 | L | T? | NTLREA? | M D | 1.00 |  |
| 103 | TYPE | 1 | N | NTLEA | – |  | 1.00 |  |
| 104 | ECHO | 0–1 | L | L | – | M | 1.00 |  |
| 105 | NEW | 0–1 | L | N | – | M D | 1.00 |  |
| 106 | OPEN | 0–2 | L | T | L? | M D | 1.00 | args 0–3 (from 1.04) |
| 107 | DELETE.NAME | 0–1 | L | T | – | M | 1.00 |  |
| 108 | SAVE | 0 | L | – | – | M | 1.00 |  |
| 109 | A1.R1C1 | 0–1 | L | L | – | M | 1.00 |  |
| 110 | FILE.DELETE | 0–1 | L | T | – | M D | 1.00 |  |
| 111 | PRINTER.SETUP | 0–3 | L | N? | N? | M D | 1.00 |  |
| 112 | NEW.WINDOW | 0 | L | – | – | M | 1.00 |  |
| 113 | SELECT.LAST.CELL | 0 | L | – | – | M | 1.00 |  |
| 114 | SHOW.ACTIVE.CELL | 0 | L | – | – | M | 1.00 |  |
| 115 | DISPLAY | 0–3 | L | L? | L? | M D | 1.00 | args 0–5, others NL? |
| 116 | FONT | 0–2 | L | T? | N? | M D | 1.00 |  |
| 117 | ACTIVATE | 1 | L | T | – | M | 1.00 | args 1–2, first T?, others N |
| 118 | CLOSE | 0 | L | – | – | M | 1.00 | args 0–1, first L |
| 119 | SET.NAME | 1–2 | L | T | NTLREA | M | 1.00 |  |
| 120 | CALLER | 0 | R | – | – | M | 1.00 |  |
| 121 | PASTE.SPECIAL | 0–3 | L | N? | NL? | M D | 1.00 |  |
| 122 | OPEN.LINKS | 0–14 | L | TEA | TEA | M D | 1.00 |  |
| 123 | PAGE.SETUP | 0–8 | L | T? | NTL? | M D | 1.00 |  |
| 124 | PRINT | 0–5 | L | N? | N? | M D | 1.00 | args 0–9, others NL? |
| 125 | UNDO | 0 | L | – | – | M | 1.00 |  |
| 126 | CREATE.NAMES | 0–2 | L | L? | L? | M D | 1.00 |  |
| 127 | FORMULA.FIND | 0–5 | L | T? | N? | M D | 1.00 |  |
| 128 | DATA.FIND | 0–1 | L | L | – | M | 1.00 |  |
| 129 | EXTRACT | 0–1 | L | L | – | M D | 1.00 |  |
| 130 | DATA.DELETE | 0 | L | – | – | M D | 1.00 |  |
| 131 | SET.DATABASE | 0 | L | – | – | M | 1.00 |  |
| 132 | SET.CRITERIA | 0 | L | – | – | M | 1.00 |  |
| 133 | SORT | 0–7 | L | N? | NTR? | M D | 1.00 |  |
| 134 | DATA.SERIES | 0–5 | L | N? | N? | M D | 1.00 |  |
| 135 | TABLE | 0–2 | L | TR? | TR? | M D | 1.00 |  |
| 136 | CALCULATE.NOW | 0 | L | – | – | M | 1.00 |  |
| 137 | PRECISION | 0–1 | L | L | – | M | 1.00 |  |
| 138 | CALCULATION | 0–4 | L | N? | NL? | M D | 1.00 |  |
| 139 | PROTECT.DOCUMENT | 0–1 | L | L | – | M D | 1.00 |  |
| 140 | FORMULA.GOTO | 0–1 | L | TR | – | M D | 1.00 |  |
| 141 | SET.PRINT.AREA | 0 | L | – | – | M | 1.00 |  |
| 142 | SET.PRINT.TITLES | 0 | L | – | – | M | 1.00 |  |
| 143 | SET.PAGE.BREAK | 0 | L | – | – | M | 1.00 |  |
| 144 | DELETE.FORMAT | 0–1 | L | T | – | M D | 1.00 |  |
| 145 | RUN | 0–1 | LR | TR | – | M D | 1.00 |  |
| 146 | DEREF | 1 | NTLEA | R | – | M | 1.00 |  |
| 147 | SHOW.CLIPBOARD | 0 | L | – | – | M | 1.00 |  |
| 148 | WINDOWS | 0 | A | – | – | M | 1.00 |  |
| 149 | MESSAGE | 1–2 | L | L? | T | M | 1.00 |  |
| 150 | HLINE | 1 | L | N | – | M | 1.00 |  |
| 151 | SERIES | 4 | L | T? | NRA? | X | 1.00 |  |
| 152 | REMOVE.PAGE.BREAK | 0 | L | – | – | M | 1.00 |  |
| 153 | SAVE.AS | 0–2 | L | T? | N? | M D | 1.00 |  |
| 154 | DOCUMENTS | 0 | A | – | – | M | 1.00 |  |
| 155 | VSCROLL | 1 | L | N | – | M | 1.00 | args 1–2, others L |
| 156 | ACTIVATE.NEXT | 0 | L | – | – | M | 1.00 |  |
| 157 | ACTIVATE.PREV | 0 | L | – | – | M | 1.00 |  |
| 158 | DATA.FIND.NEXT | 0 | L | – | – | M | 1.00 |  |
| 159 | DATA.FIND.PREV | 0 | L | – | – | M | 1.00 |  |
| 160 | FORMULA.FIND.NEXT | 0 | L | – | – | M | 1.00 |  |
| 161 | FORMULA.FIND.PREV | 0 | L | – | – | M | 1.00 |  |
| 162 | GALLERY.AREA | 0–1 | L | N | – | M D | 1.00 |  |
| 163 | GALLERY.LINE | 0–1 | L | N | – | M D | 1.00 |  |
| 164 | GALLERY.SCATTER | 0–1 | L | N | – | M D | 1.00 |  |
| 165 | GALLERY.COLUMN | 0–1 | L | N | – | M D | 1.00 |  |
| 166 | GALLERY.BAR | 0–1 | L | N | – | M D | 1.00 |  |
| 167 | GALLERY.PIE | 0–1 | L | N | – | M D | 1.00 |  |
| 168 | COMBINATION | 0–1 | L | N | – | M D | 1.00 |  |
| 169 | ACTIVE.CELL | 0 | R | – | – | M | 1.00 |  |
| 170 | SELECTION | 0 | R | – | – | M | 1.00 |  |
| 171 | RESULT | 1 | L | N | – | M | 1.00 |  |
| 172 | MAIN.CHART.TYPE | 0–1 | L | N | – | M D | 1.00 |  |
| 173 | OVERLAY.CHART.TYPE | 0–1 | L | N | – | M D | 1.00 |  |
| 174 | COPY.CHART | 0–1 | L | N | – | M D | 1.00 |  |
| 175 | COPY.PICTURE | 0 | L | – | – | M | 1.00 |  |
| 176 | `7` *(placeholder)* | 1–4 | – | – | – | X | 1.00 | no file number |
| 177 | ATAN2 | 2 | N | N | N |  | 1.00 |  |
| 178 | ASIN | 1 | N | N | – |  | 1.00 |  |
| 179 | ACOS | 1 | N | N | – |  | 1.00 |  |
| 180 | CHOOSE | 2–14 | NTLRCA | NA | NTLRECA |  | 1.00 |  |
| 181 | HLOOKUP | 3 | NTL | NTL | NRA |  | 1.00 |  |
| 182 | VLOOKUP | 3 | NTL | NTL | NRA |  | 1.00 |  |
| 183 | LINKS | 0–1 | A | T | – | M | 1.00 |  |
| 184 | ALERT | 2 | L | T | N | M | 1.00 |  |
| 185 | INPUT | 2–3 | NTLRECA | T | NT? | M | 1.00 |  |
| 186 | BEEP | 0 | L | – | – | M | 1.00 |  |
| 187 | ISREF | 1 | L | NTLREA | – |  | 1.00 |  |
| 188 | GET.FORMULA | 1 | T | R | – | M | 1.00 | first TR |
| 189 | GET.NAME | 1 | T | T | – | M | 1.00 |  |
| 190 | LEGEND | 0–1 | L | L | – | M | 1.00 |  |
| 191 | PREFERRED | 0 | L | – | – | M | 1.00 |  |
| 192 | HSCROLL | 1 | L | N | – | M | 1.00 | args 1–2, others L |
| 193 | VPAGE | 1 | L | N | – | M | 1.00 |  |
| 194 | SET.VALUE | 2 | L | R | NTLEA | M | 1.00 |  |
| 195 | FORMULA.ARRAY | 1 | L | NTLA | – | M | 1.00 | args 1–2, first NTLA?, others TR? |
| 196 | FORMULA.FILL | 1 | L | NTLA | – | M | 1.00 | args 1–2, first NTLA?, others TR? |
| 197 | SELECT.CHART | 0 | L | – | – | M | 1.00 |  |
| 198 | HPAGE | 1 | L | N | – | M | 1.00 |  |
| 199 | VLINE | 1 | L | N | – | M | 1.00 |  |
| 200 | MOVE | 2–3 | L | N? | NT? | M | 1.00 |  |
| 201 | SIZE | 2–3 | L | N? | NT? | M | 1.00 |  |
| 202 | FULL | 0–1 | L | L | – | M | 1.00 |  |
| 203 | `8` *(placeholder)* | 1 | – | – | – | X | 1.00 | no file number |
| 204 | `9` *(placeholder)* | 0–1 | – | – | – | X | 1.00 | no file number |
| 205 | CANCEL.COPY | 0 | L | – | – | M | 1.00 |  |
| 206 | UNLOCKED.NEXT | 0 | L | – | – | M | 1.00 |  |
| 207 | UNLOCKED.PREV | 0 | L | – | – | M | 1.00 |  |
| 208 | CHANGE.LINK | 0–2 | – | T | T | M D | 1.04 |  |
| 209 | DIALOG.BOX | 1 | NL | TR | – | M | 1.5 |  |
| 210 | ADD.MENU | 2 | N | N | R | M | 1.5 |  |
| 211 | ADD.COMMAND | 3 | N | N | NTR | M | 1.5 |  |
| 212 | ADD.BAR | 0 | N | – | – | M | 1.5 |  |
| 213 | SHOW.BAR | 0–1 | L | N | – | M | 1.5 |  |
| 214 | ENABLE.COMMAND | 4 | L | N | NTL | M | 1.5 |  |
| 215 | CHECK.COMMAND | 4 | L | N | NTL | M | 1.5 |  |
| 216 | RENAME.COMMAND | 4 | L | N | NT | M | 1.5 |  |
| 217 | DELETE.MENU | 2 | L | N | NT | M | 1.5 |  |
| 218 | DELETE.COMMAND | 3 | L | N | NT | M | 1.5 |  |
| 219 | GET.BAR | 0 | N | – | – | M | 1.5 |  |
| 220 | SLN | 3 | N | N | N |  | 1.5 |  |
| 221 | SYD | 4 | N | N | N |  | 1.5 |  |
| 222 | DDB | 4 | N | N | N |  | 1.5 |  |
| 223 | IPMT | 4–6 | N | N | N |  | 1.5 |  |
| 224 | PPMT | 4–6 | N | N | N |  | 1.5 |  |
| 225 | REPLACE | 4 | T | T | T |  | 1.5 |  |
| 226 | SUBSTITUTE | 3–4 | T | T | T |  | 1.5 |  |
| 227 | CODE | 1 | N | T | – |  | 1.5 |  |
| 228 | FIND | 2–3 | N | T | T |  | 1.5 |  |
| 229 | MDETERM | 1 | N | A | – |  | 1.5 |  |
| 230 | MINVERSE | 1 | A | A | – |  | 1.5 |  |
| 231 | MMULT | 2 | A | A | A |  | 1.5 |  |
| 232 | LOG | 1–2 | N | N | N |  | 1.5 |  |
| 233 | *(unused)* | | | | | | | |
| 234 | WAIT | 1 | L | N | – | M | 1.5 |  |
| 235 | SPLIT | 0–2 | L | N? | N? | M | 1.5 |  |
| 236 | FREEZE.PANES | 0–1 | L | L | – | M | 1.5 |  |
| 237 | GET.CELL | 1–2 | NTLA | N | R | M | 1.5 |  |
| 238 | GET.DOCUMENT | 1–2 | NTLA | N | T | M | 1.5 |  |
| 239 | GET.WINDOW | 1–2 | NTLA | N | T? | M | 1.5 |  |
| 240 | GET.WORKSPACE | 1 | NTL | N | – | M | 1.5 |  |
| 241 | GET.DEF | 1–2 | T | T | T | M | 1.5 |  |
| 242 | FILES | 0–2 | A | T | T | M | 1.5 |  |
| 243 | DIRECTORY | 0–1 | T | T | – | M | 1.5 |  |
| 244 | QUIT | 0 | L | – | – | M | 1.5 |  |
| 245 | *(unused)* | | | | | | | |
| 246 | *(unused)* | | | | | | | |
| 247 | *(unused)* | | | | | | | |
| 248 | *(unused)* | | | | | | | |
| 249 | *(unused)* | | | | | | | |
| 250 | *(unused)* | | | | | | | |
| 251 | CHAR | 1 | T | N | – |  | 1.5 |  |
| 252 | LOWER | 1 | T | T | – |  | 1.5 |  |
| 253 | UPPER | 1 | T | T | – |  | 1.5 |  |
| 254 | PROPER | 1 | T | T | – |  | 1.5 |  |
| 255 | *(unused)* | | | | | | | |
| 256 | LEFT | 1–2 | T | T | N |  | 1.5 |  |
| 257 | RIGHT | 1–2 | T | T | N |  | 1.5 |  |
| 258 | EXACT | 2 | L | T | T |  | 1.5 |  |
| 259 | TRIM | 1 | T | T | – |  | 1.5 |  |
| 260 | ISERR | 1 | L | NTLE | – |  | 1.5 |  |
| 261 | ISTEXT | 1 | L | NTLRE | – |  | 1.5 |  |
| 262 | ISNUMBER | 1 | L | NTLRE | – |  | 1.5 |  |
| 263 | ISBLANK | 1 | L | NTLRE | – |  | 1.5 |  |
| 264 | T | 1 | T | NTLR | – |  | 1.5 |  |
| 265 | N | 1 | N | NTLR | – |  | 1.5 |  |
| 266 | DATEVALUE | 1 | N | T | – |  | 1.5 |  |
| 267 | TIMEVALUE | 1 | N | T | – |  | 1.5 |  |
| 268 | CLEAN | 1 | T | T | – |  | 1.5 |  |
| 269 | COUNTA | 1–14 | N | NREA | NREA |  | 1.5 |  |
| 270 | PRODUCT | 1–14 | N | NRA | NRA |  | 1.5 |  |
| 271 | FACT | 1 | N | N | – |  | 1.5 |  |
| 272 | DPRODUCT | 3 | N | R | NTR |  | 1.5 |  |
| 273 | ISNONTEXT | 1 | L | NTLRE | – |  | 1.5 |  |
| 274 | TRUNC | 1 | N | N | – |  | 1.5 |  |
| 275 | ISLOGICAL | 1 | L | NTLRE | – |  | 1.5 |  |
| 276 | DCOUNTA | 3 | N | R | NTR? |  | 1.5 |  |
| 277 | STDEVP | 1–14 | N | NRA | NRA |  | 1.5 |  |
| 278 | DSTDEVP | 3 | N | R | NTR |  | 1.5 |  |
| 279 | VARP | 1–14 | N | NRA | NRA |  | 1.5 |  |
| 280 | DVARP | 3 | N | R | NTR |  | 1.5 |  |
| 281 | *(unused)* | | | | | | | |
| 282 | *(unused)* | | | | | | | |
| 283 | DELETE.BAR | 1 | L | N | – | M | 1.5 |  |
| 284 | FOR | 3–4 | C | T | N | M | 1.5 |  |
| 285 | WHILE | 1 | C | L | – | M | 1.5 |  |
| 286 | BREAK | 0 | C | – | – | M | 1.5 |  |
| 287 | NEXT | 0 | C | – | – | M | 1.5 |  |
| 288 | REFTEXT | 1–2 | T | R | L | M | 1.5 |  |
| 289 | TEXTREF | 1–2 | R | T | L | M | 1.5 |  |
| 290 | INDIRECT | 1–2 | NTLEA | T | L | V | 1.5 |  |
| 291 | CELL | 1–2 | NTL | T | R | V | 1.5 |  |

---

## Appendix B. Workspace files

A workspace file (Finder type `XLIN`, creator `XCEL`; on the 1.00 program disk it is called `Resume Excel`;
1.01 takes the name from item 113 of its string list `STR#` 256, `Reprendre Excel` in French) records what
Excel had open, so that opening it reopens the same documents in the same windows with the same calculation
settings. It holds no cell data. Excel 1.03 builds the folder string differently from 1.00 but writes the same
fields.

Excel 1.00 writes the workspace whenever it quits without a document refusing to close (`Resume Excel 3`),
in the folder Excel started from. Excel 1.03's Quit is the same code and does the same, also in
the folder it started from (`Resume Excel 1.03`). Excel 1.5 writes the same layout to the System Folder of the
startup disk instead (`Resume Excel 1.5`). Each document name is the full path, volume first, and the folder
the volume name and a colon; the directory word is 23 in 1.03's file and 0 in 1.5's. The writer does not
flush the disk, so the file's length and date can stay in the system's disk cache until the disk is ejected
or the Mac shuts down: a copy of the disk taken right after Quit shows the old file.

| Size | Meaning |
|-----:|---------|
| word | 0. Open refuses anything else (alert `0x2038`). |
| 20 bytes | Calculation settings, laid out as offsets 0x000–0x013 of the sheet state block (§6): maximum iterations, calculation mode, precision, reference style, unused word, maximum change (double), iteration. In 1.00 they are global, not per document. |
| word | 1 if a window was **zoomed** to fill the screen (the FULL command or the zoom box), else 0. Open zooms the front window again. The rectangles below are always the windows' normal size: Excel un-zooms a window before recording it. |
| … | The document windows, front to back, each as below, then a `0x00` byte. A document with several windows has one entry per window (`Resume Excel 3`: six windows, three of them on one sheet). |
| word | `n`, then `n` bytes: the **preferred chart format** (Chart > Set Preferred Format, applied by Gallery > Preferred). Set Preferred Format copies the active chart's formatting into a data block of its own (below). `n` = 0 when none has been set (1,640 bytes for `CLOCK.CH`'s format). |
| byte | 0 |
| 3 words | **Printer Setup** (dialog 288, PRINTER.SETUP): printer type, baud rate and port (values below). The sample's `0, 5, 0` is a Macintosh printer; `PRINTER.SETUP(2,2,3)` gives `1, 2, 1`. |
| byte | 0 |

Printer type:

| Value | Meaning |
|---:|---|
| 0 | Macintosh printer |
| 1 | TTY (serial) |

Baud rate:

| Value | Rate |
|---:|---|
| 0 | 300 |
| 1 | 600 |
| 2 | 1200 |
| 3 | 2400 |
| 4 | 4800 |
| 5 | 9600 |

Port:

| Value | Meaning |
|---:|---|
| 0 | Printer |
| 1 | Modem |

Window entry:

| Size | Meaning |
|-----:|---------|
| byte | Document kind, as in §5 (`0x20` for a chart) |
| Pascal string | Document name. Excel 1.00 writes the window title, which includes the volume for a document on another disk (`Ws:Clock saved`). |
| Pascal string | Folder: the volume name and any folder names, each followed by `:` |
| word | 0 unless the system has HFS (low-memory `FSFCBLen` above 0). Then it is the low word of the directory ID of the document's folder, which Excel asks the File Manager for (HFS Dispatch): 2, the ID of a volume's root directory, for a document at the top of a floppy; 0 for one on the startup disk. |
| 4 words | Window rectangle, in global coordinates. Open fits it to the screen. |
| 41 bytes | Window state, as in §13. Absent for a chart. |
| word + `n` × 6 bytes | Selected areas, as in §13. Absent for a chart. |

Open reopens each document by its Finder type: `MCBN` through the chart reader, `XLBN` and `XLPG` through Open
(§3), anything else through the importer. The sample has one window: `Expenses` in `Excel Data:`, a worksheet,
rectangle 73, 14, 335, 503, selection A1.

**Preferred chart format.** Each chart document keeps its charts in a data block of its own, which the chart
code makes its data segment and addresses by fixed offsets; the document points at it
from offset 202. Excel 1.00 makes the block 1,078 bytes long for a new chart, sets up its fixed
fields and allocates the chart structures, point formats and strings in it as it needs them,
so it grows. Set Preferred Format makes a new block and copies the chart structures and titles of
the active chart into it, but not its series; that block is the preferred format, and the chart
keeps its own. The block's first word is its own length, as for every block on Excel's heap, which the memory
manager moves like any other; the pointers inside are offsets in the block, so they stay valid when
it moves.

| Offset | Meaning |
|-------:|---------|
| 0 | Word: the block's length |
| 320 | A point-format record (§16.8) that the chart code fills for one series at a time |
| 334 | Chart title: a text object in its 60-byte in-memory form (§16.7), kind 1 |
| 394 | Category-axis title, kind 2 |
| 454 | Value-axis title, kind 3 |
| 514 | Three rectangles: the chart area, plot area and legend as last drawn. A click is tested against them for selection kinds 0–2. |
| 538 | Word: the **selection**, the kind of chart object selected (below); −1 when nothing is |
| 540 | Word: which object of that kind (below) |
| 542 | Word: a second index for some kinds (below) |
| 544 | Byte: the number of selection handles drawn round the selection |
| 545 | Byte: the style of those handles, from a table indexed by the selection kind |
| 546 | Word: the offset of the structure of the chart the selection belongs to, main or overlay |
| 548 | Rectangle: the outline of the selection. Excel frames it, or for line-like objects draws a line between its corners, depending on the handle style. |
| 556 | 4 bytes for each handle, up to eight: where it is drawn |
| 652 | Two words: the offsets of the main chart's structure and the overlay's (0 when there is none). Save writes them last first, which is why a file has the overlay first (§16.1). |
| 656 | Word: the number of charts |
| 658 | Word: the offset of the first series in the first series list (§16.9), made from the worksheet selection when the chart is made; the series link through their offset 12 |
| 660 | Word: the same for the second series list |
| 662 | Word: the number of series in the first list |
| 664 | Word: the number in the second; Save adds the two for the series count. Words 658–664 are 0 in a preferred format, which has no series. |

Selection kinds, with what Format > Patterns shows for each. The kinds come from the click
code and the code that draws each chart type, which tests the click as it
draws (`39`, `53`–`56`, `3a`):

| Value | Selected | Words 540 and 542 | Patterns dialog |
|---:|---|---|---|
| −1 | Nothing | | |
| 0 | Chart area (Chart > Select Chart) | | Area |
| 1 | Plot area (Chart > Select Plot Area) | | Area |
| 2 | Legend | | Area |
| 3 | Value axis | | Axis |
| 4 | Category axis | | Axis |
| 5 | Chart title | | Area |
| 6 | Category-axis title | | Area |
| 7 | Value-axis title | | Area |
| 8 | Free text | Its index in the text list | Area |
| 9 | Data label | Series and point (§16.7, mem 4 and 5) | Area |
| 10 | Arrow | Its index in the text list | Arrow |
| 11 | Gridlines | Which axis's, major or minor | Line |
| 12 | A data series, or a pie slice | Series and point | Line and marker (line and scatter charts) or area |
| 13 | Drop lines | | Line |
| 14 | Hi-lo lines | | Line |
| 15 | A data point, in a line or scatter chart with one series | Series and point | Marker |

Offsets 514–587 are run-time state, worked out as the chart is drawn and clicked. A preferred format holds
whatever its block had there, left over from memory: in `Resume Excel 2` offsets 514–545 hold four doubles
(−40, 40, 10, 10) rather than rectangles and a selection.

Each chart structure is the 392-byte form of the chart record (§16.5, the table's "mem" column). In `Resume
Excel 2` the table at 652 holds 666 and 1058, the main (scatter) and overlay (pie) charts of `CLOCK.CH`, and
the count is 2. The rest of the block is a heap: Excel allocates the chart structures, point formats, series
and strings in it as it needs them, so their places vary.
