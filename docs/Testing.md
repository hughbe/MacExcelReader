# Testing in a real Excel

The unit tests check the library against Excel's own files. This page covers the other direction: putting
files the library wrote, or any others, into a real Excel 1.x and checking what Excel made of them. It works
for worksheets, macro sheets and charts.

It runs headless, from the command line or the tests, in [MAME](https://www.mamedev.org/)'s Mac Plus
(`brew install mame`), with no window and nobody at the keyboard, for Excel 1.00, 1.01, 1.03, 1.04, 1.06 and 1.5.
You need the Mac Plus ROM and each release's disks; none are included.
[Mini vMac](https://www.gryphel.com/c/minivmac/), by hand, remains the backup.

## How it works

```bash
dotnet run --project dumper -- excel-test pack Test.dsk FILE...
```

This writes a 400K floppy image (800K if needed) holding the files and a generated macro sheet, **Driver**.
For each file, Driver:

1. opens it, without updating links, so linked files don't stop it with a question;
2. for each formula cell, records `GET.FORMULA` of it in one of its own cells, which is Excel's own text for
   the formula. It refers to the cell as `!B4`, meaning "on the active sheet", because Excel 1.00 gives
   `#REF!` for a reference to a document by name that was opened after Driver;
3. saves it with Save As as `<name> saved` and closes it.

Finally Driver saves itself, so its cells keep Excel's answers, and shows the alert "Driver finished".

`excel-test run Test.dsk --excel VERSION` runs Driver in MAME ([below](#running-it-in-mame)); pack with the same
`--excel`. By hand:

| Excel | Running Driver by hand |
|---|---|
| 1.00, 1.01, 1.03, 1.04, 1.06 | Open Driver, then choose Macro > Run > `Driver!Run` (Option-Command-R; Macro > Exécuter in the French 1.01). `check` cannot turn the French 1.01's GET.FORMULA text into A1, so read it from Driver; it also adds French built-in names (`Base_de_données` and so on) to every sheet it saves. |
| 1.5 | Open Driver. It runs by itself (Auto_Open). Pack with `--excel 1.5`. |

By hand, start Excel from its own disk, not by opening a document from the Finder, which may pick a newer Excel.
To open a workspace (`XLIN`) file, which only the Finder can do, boot from a disk whose only Excel is the one
under test: Excel 1.00's data disk has its own System. Then:

```bash
dotnet run --project dumper -- excel-test check Test.dsk [-o extracted/] [--all]
```

For each file, `check` reports:

- whether Excel saved it at all. A missing `<name> saved` means Excel couldn't open it or Driver stopped;
- **GET.FORMULA**: every formula whose Excel text, turned from R1C1 into A1, differs from the library's
  decompiled text;
- **re-save**: every difference between the JSON models (`dumper json`) of the original and Excel's re-save,
  such as cells lost or changed, names, number formats, settings and chart contents;
- the byte counts, and how many bytes differ.

By default it skips the changes Excel is expected to make:
- automatic chart scale values, which Excel works out when it draws ([Display](Display.md));
- recalculated formula results;
- windows;
- the code signature and chart version, which say which Excel saved the file;
- the table size;
- external names no formula uses.

`--all` shows them too. The exit code is 0 when nothing unexpected differs.

To test charts, `dumper newchart TYPE OUT [--series 1,2,3]... [--title T] [--bar] [--log] [--scale min=2]... [--overlay TYPE [--overlay-from N] [--share] [--share-x] [--hide-overlay-axes]] [--hide-value-axis] [--axis-font 3:9] [--legend Bottom] [--value-title T] [--category-title T] [--name N]... [--stacked] [--percent] [--vary] [--explode 20] [--explode-point 1=25]... [--labels values|percent] [--drop-lines] [--hilo-lines]` builds one with the library.

Options for `pack`:
- `--volume NAME`: the disk's name. Driver opens files as `Volume:Name`, so each mounted test disk needs its
  own.
- `--keep-open`: leave every file open, to look at charts and sheets on screen.
- `--alerts`: leave Excel's alerts on. Driver normally starts with `ERROR(FALSE)`, which carries on past errors but
  also stops Excel showing alerts, such as the one Open gives for a foreign system code; with this option the run
  answers and logs each alert (`dialog: …`), and a failing command stops Driver.
- `--no-probe`: open and re-save only.
- `--recompile`: after probing, re-enter each formula from Excel's own text, so the re-saved file holds Excel's
  compilation of it. `check` then shows every formula whose tokens differ from the library's. Formulas that
  refer to other documents are skipped, because re-entering one makes Excel ask for the file. Recompile one
  sheet of about 100 formulas per disk: the extra Driver rows can run Excel 1.03 out of memory.
- `--each FORMULA`: a macro command to run on every file before it is saved. A file can also have its own
  commands in `FILE.commands` next to it, one per line.
- `--end FORMULA`: a macro command to run after Driver has saved itself, for example before quitting.
- `excel-test junk <input> <output> [--only CATEGORIES]` (a separate command): writes a copy of a sheet with junk in
  every field the spec says Excel ignores or rebuilds, by category, to test those claims in Excel.
- `--save-as TYPE`: save each file with `SAVE.AS` type `TYPE` instead of Normal (2 SYLK, 3 Text, 4 WKS; [SYLK](Sylk.md)). A 400K disk holds about 21 SYLK exports of the samples.

If OPEN fails, for example because Excel is out of memory, Driver skips that file rather than run its commands on
Driver itself.

Options for `check`:

- `--all`: also show the differences Excel is expected to make.
- `--bytes`: also list raw byte differences the JSON leaves out: the state block, window state, name flags and
  macro-kind bytes, and external-document entries.

`check` always compares each formula's tokens, with the bytes left over from memory cleared.

## Experiments

To find out what a byte means, have Excel change it: build a small sheet, give it a `.commands` file and pack it.

```bash
printf '%s\n' "=1" > calc.txt
dotnet run --project dumper -- sheet calc.txt out/calc
printf '%s\n' '=CALCULATION(3)' > out/calc.commands
dotnet run --project dumper -- excel-test pack Exp.dsk out/calc
# run Driver in Excel, then
dotnet run --project dumper -- excel-test check Exp.dsk --bytes
```

Things to know when writing commands:

- The macro command FORMULA takes **R1C1** text: `=FORMULA("=SUM(R1C1:R2C2)")`. A1 text gives `#VALUE!`.
- CALCULATION and A1.R1C1 are global, so they carry on into every later file on the disk.
- In Excel 1.00 a window's title includes its volume (`Ws:F 01 saved`), which ACTIVATE needs.
- Excel does not recalculate the formulas it loads, so a sheet the library wrote keeps its stored results. Add
  `recalc 1` to the list to have Excel recalculate it on Open.
- Excel 1.00 writes a workspace (`Resume Excel`, next to the application) on every Quit, so leaving files open
  with `--keep-open`, running `--end` commands and quitting shows what the workspace records.

## Formula lists

`tests/Data/formulas-1.0.txt` and `formulas-1.5.txt` hold every formula feature and every function, with
their fewest, one more and most arguments, and dialog-box forms. Build sheets from them:

```bash
dotnet run --project dumper -- sheet tests/Data/formulas-1.0.txt out/F --split 100
dotnet run --project dumper -- sheet tests/Data/formulas-1.5.txt out/G --split 100 --excel 1.5
```

`--excel 1.04` compiles for Excel 1.04, which adds CHANGE.LINK and a third argument to OPEN; pack with the same
option. Excel 1.04 and 1.06 ask for a registration name the first time they start. The 1.06 disk has no System Folder: boot from another system disk and start Excel from the 1.06 disk.

A list is one formula per line, with `## Heading` lines and these setup lines:

```text
width A 220                     column width
external Budget Rate Total      an external document and the names used from it ("!" is the active sheet)
name Total =$B$2                a defined name; add "macro", or "command K" for a command macro with key K
cell D1 =ARGUMENT("x")          a cell outside columns A and B, such as the macro a name points at
value D2 >=5                    a constant cell: a number, TRUE or FALSE, or else the text as written
{=TRANSPOSE(A1:B1)} 2           an array formula over 2 rows of column B (2x3: 2 rows of columns B to D)
recalc 1                        state word 0x018 (1 marks the sheet as needing recalculation)
```

The same format works for any new experiment: write a list and build it.

## Running an experiment in one go

```bash
dotnet run --project dumper -- excel-test experiment out/Sheet1 out/Sheet2 ... -o results/ [--no-probe] [--recompile] [--each FORMULA]... [--batch N] [--disk-size 400|800]
```

`experiment` does `pack`, `run` and `check` for a whole experiment in Excel 1.00 under MAME (below), however many
files it has, and is the quickest way to ask Excel something:

- **Disks.** It puts at most `--batch` files (30) on a disk and halves a batch whose disk overflows, so any number
  of files can go in one command: 128 one-name sheets ran on nine disks in about 40 seconds.
- **Commands.** Give each file a `FILE.commands`, one macro command per line, in UTF-8 (`pack` refuses anything
  else rather than mangle accented letters). A command that gives an error does not stop the others.
  `results/commands.tsv` lists every command with what it returned, by disk, file and Driver row, and the summary
  shows the ones that gave an error. Wrap a command in `ISERROR(…)` to turn its failure into TRUE.
- **Saves.** Excel's saves are collected in `results/saved/`, each disk's files as Excel left them in
  `results/DISK/`, with `check`'s report in `results/DISK/check.txt` (`--verbose` shows it as it runs). Under
  MAME a save sometimes reaches the disk without its data, or with one 512-byte sector of it as zeros (a formula
  then cannot be read): 2 of 76 disks of about 20 KB saves, on 400K and 800K disks alike, at unrelated places
  (track 3 sector 11, track 20 sector 5). The test disk is ejected, which flushes it, before MAME stops, so the
  cause is **(unknown)**; MAME's conversion of a sector it cannot decode back to the raw image is one candidate,
  and checking it needs MAME's `floptool`, which Homebrew's MAME does not include. `check` treats a sheet as
  readable only if every formula and name in it decodes, and a chart only if no sector of its series lists is all
  zeros (a chart that lost one still reads, its last series cut short; 1 of the 123 scale charts did). It names
  any zeroed sectors, and `experiment` runs those files again on a disk of their own. A check
  that fails on one disk is reported with the rest instead of ending the experiment.
- **Crashes.** A disk that does not finish is split in halves until the file that stops Excel is found; its
  last screen is in `results/DISK/screen.png`. Excel 1.00 crashes on some formulas it should refuse and on some
  number formats ([Excel bugs](ExcelBugs.md)), so give a suspect formula or format a sheet of its own.
- **Recompiling.** With `--recompile`, Driver enters each formula again with FORMULA, from the text GET.FORMULA
  gave. `check` lists the ones Excel refused (FORMULA gave an error, so the cell kept the library's tokens and
  would otherwise pass as a match) under "not recompiled", and `commands.tsv` has a row for each.
- **Typing.** Give a file a `FILE.type` to have Excel 1.00 compile formulas from A1 text, as a person types them:
  one formula per line, the cell, then spaces and the text (`B2 =D:E`), in UTF-8; `#` lines are comments. Driver
  saves and leaves that file open, and once Driver has finished `run` types each formula: it brings the window to
  the front, chooses Formula > Goto (Command-G) and types the cell, then types the text and Return. An alert that
  follows is answered with Return. A formula Excel refuses ("Error in formula") stays in the formula bar, which
  Command-period does not cancel in Excel 1.00, so `run` clicks the formula bar's cancel box; it tells a refusal
  from an entry by whether the formula bar's enter box is still drawn. After the last formula it saves the file
  with Command-S. `pack` puts the list on the disk as a text file, `Typing`, and `run` writes back `Typed`,
  saying for each formula whether Excel took it, which `check` reads: a typed formula Excel refused in a cell our
  copy has a formula for is reported "refused when typed", and in a cell our copy leaves empty `check` compiles
  the text itself and compares the tokens with Excel's. `sheet LIST OUT --type` builds such a sheet from a formula
  list: column A holds each text, column B is left empty and `OUT.type` types each formula into it, so Excel's
  save holds its own compilation of every formula, or nothing where it refused one (the `Typed` samples).
  Typing takes about two seconds of emulated time a formula. Array formulas are not typed.

Things to keep in mind when designing an experiment. `pack` warns about the ones marked *(warned)*, from each
`.commands` line and `--each` and `--end`:

- FORMULA and the other macro commands that take formula text read it as R1C1, whatever `A1.R1C1` says:
  `=FORMULA("=A1+1")` gives `#VALUE!`. Write `=FORMULA("=R1C1+1")`, or `R[-1]C` for relative references
  *(warned)*.
- Some formulas and formats crash Excel 1.00 where it should refuse them ([Excel bugs](ExcelBugs.md)): a number
  format with two exponents in a section after the first, given to TEXT (two in the first section give `#VALUE!`);
  `:` followed by a minus sign; and a function joined by `:` or a space to a union ending in a relative reference
  *(warned)*. A crash costs a bisection of its disk, so give anything suspect a sheet of its own.
- `--recompile` goes through R1C1 text, which cannot say everything A1 text can: whole rows or columns with a
  relative end compile to two areas joined by `:` ([Excel bugs](ExcelBugs.md#getformulas-whole-row-text-does-not-compile-back-the-same-excel-100-103)),
  so token differences there are not differences in how Excel compiles typed A1 text. `check` shows those in grey
  and does not count them; type such formulas instead (`FILE.type` above).
- A typed formula that refers to its own cell makes Excel show "Can't resolve circular references"; the formula is
  still entered. Keep typed formulas' references clear of the cells they are typed into.
- Open grows a worksheet's table to every cell its formulas refer to (spec §6.1). A sheet referring to both
  row 16384 and column IV (`IV16384`, or `IV2` and `B16384` in different formulas) needs about 25 MB, so Excel
  will not open it, and a far reference can make the save too big for the disk. `pack` warns about a sheet whose
  table would pass 1 MB; generated formulas should refer to cells near the top left.
- Excel keeps one name for names that compare equal (spec §11), so a later `DEFINE.NAME` of an equal name
  renames the earlier one rather than adding a second.
- `dumper cell FILE ADDRESS` shows a formula's raw record when the library cannot decode it, to tell a lost
  sector from a token the library does not know. `excel-test files DISK [-o DIR]` lists the files on a floppy
  image, MFS or HFS, and copies them out with their resource forks (`NAME.rsrc`), since macOS no longer mounts
  these disks.

## Running it in MAME

```bash
export MACEXCEL_SYSTEM=~/Excel/Data.img MACEXCEL_PROGRAM=~/Excel/Program.img MACEXCEL_ROM=~/Mac/MacPlus.ROM
dotnet run --project dumper -- excel-test run Test.dsk [--excel 1.03] [--capture "Volume:Name saved"]... [-o screens/]
```

`run` boots Excel in MAME's Mac Plus, in the background (no window, no Dock icon, no focus taken: it starts MAME
with SDL's dummy video and audio drivers and no input providers), runs Driver, writes the disk back with Excel's
saves for `check`, and exits 0 if Driver finished. MAME runs the Mac about 30 times faster than real time: a disk
of three 100-formula sheets takes about five seconds, in any release. It needs:

- `mame` on the `PATH` (or `--mame`);
- the Mac Plus ROM (128K, checksum `4D1F8172`; Mini vMac's `vMac.ROM` is one, with bytes after it that `run`
  ignores), `--rom` or `MACEXCEL_ROM`. `run` splits it into the even and odd halves MAME's `macplus` set wants.
  MAME also wants the keyboard's microcontroller ROM, which `run` does not need: it writes an empty stand-in, so
  MAME warns that `341-0332-a.bin` has the wrong checksum;
- the release's disks, `--program` and `--system` or the variables in the table: the disk (or folder) with Excel
  on it, and a startup disk for its System and Finder where that disk has none.

| `--excel` | Program (`--program`) | System (`--system`) |
|---|---|---|
| `1.0` (default) | `MACEXCEL_PROGRAM`: Excel 1.00's Program disk, the archive.org copy, whose copy protection passes in an emulator | `MACEXCEL_SYSTEM`: Excel 1.00's Data disk (which the renderer also uses for fonts) |
| `1.01` | `MACEXCEL_PROGRAM_1_01`: the French 800K disk (WinWorld) | `MACEXCEL_SYSTEM_1_01`: any startup disk, such as Excel 1.04's |
| `1.03` | `MACEXCEL_PROGRAM_1_03`: the 800K Excel Program disk, which has its own System Folder | not needed |
| `1.04` | `MACEXCEL_PROGRAM_1_04`: the 800K disk (WinWorld), with its own System Folder | not needed |
| `1.06` | `MACEXCEL_PROGRAM_1_06`: the 800K disk (WinWorld) | `MACEXCEL_SYSTEM_1_06`: as for 1.01 |
| `1.5` | `MACEXCEL_PROGRAM_1_5`: a folder holding `Microsoft Excel` with its resource fork and Finder info (macOS only), or a disk with it | `MACEXCEL_SYSTEM_1_5`: as for 1.01 |

The 1.03 and 1.04 disks both have System 3.2 and Finder 5.3, so every release after 1.00 runs under that System.
The Mac Plus has 4MB, MAME's default, which is enough for 1.5.

How it works:

- **Boot disk.** Excel 1.00's copy protection checks the disk Excel runs from, so for 1.00 `run` keeps the
  Program disk as it is, grows it to 800K and adds the System and Finder, then copies in the Data disk's boot
  blocks with Excel as the startup application (`bbHelloName`). The later releases came on HFS disks, whose
  System looks for the startup application only in the System Folder, so `run` lifts Excel, its help file, the
  System and the Finder onto a new 800K MFS disk, which has no folders, with the boot blocks of the disk the
  System came from. None of them checks for its master disk. The Mac boots straight into Excel, with the test
  disk in the second drive. Excel 1.01's application, `Microsoft Excel 1.01F`, is renamed `Microsoft Excel` there,
  since the boot blocks hold 15 characters.
- **Starting.** Excel 1.04, 1.06 and 1.5 ask for a name to personalize the copy every time, since the boot disk
  is new each run: the script types one and clicks OK, which Return does not choose. Other dialogs at startup,
  such as 1.5's opening screen, close by themselves.
- **Keys.** MAME's Mac Plus keyboard cannot run without its microcontroller's ROM, so `dumper/excel-test.lua`,
  MAME's autoboot script, posts key and mouse events into the Event Manager's queue itself, as PostEvent does. It
  opens Driver with Command-O, typing its name to select it in the Open dialog; runs it with Option-Command-R
  (Excel 1.5 runs it by itself, Auto_Open); waits for the "Driver finished" alert, answering and logging any
  other dialog with Return; types any `FILE.type` formulas ([above](#running-an-experiment-in-one-go)); and
  finally ejects the test disk with Command-Shift-2, which flushes it. A click is a mouse-down and a mouse-up event
  posted the same way, at the pointer (its three low-memory copies moved to the spot) or at a dialog item's middle,
  with the button state (`MBState`, `$172`) set to down and back to up.
- **Windows.** The script skips Excel's own windows (kind 8): the formula bar, which 1.00 leaves untitled and
  1.5 titles with its font's name (`Times`), and the Clipboard.
- **Captures.** For each `--capture` title, the script brings windows to the front with Driver's second macro,
  `Next` (Option-Command-W, `ACTIVATE.NEXT`), until that one is in front, then copies the screen buffer and
  crops it to the window, title bar, frame and shadow, as `tests/Data/Screens` holds them. The pointer stays in
  the top left corner, over the Apple menu. `TITLE=FILE.png` names the PNG. Pack with `--keep-open`. Excel 1.00
  titles the window of a file on another disk with its volume (`Render:R Basics saved`); 1.03 and 1.5 do not
  (`R Basics saved`), so a title with a volume also matches the window without it. Driver cannot bring a window
  to the front with `ACTIVATE`, which gave an error for every saved file's title (`Render:R Basics saved`,
  `R Basics saved`, `Render:R Basics`, `R Basics`) when run from a second macro in 1.00.
- **Drags.** For each `--drag "TITLE=X1,Y1>X2,Y2"`, in order and before any capture, the script brings that window
  to the front, puts the pointer at the first point (pixels from the top left of the window's content), holds
  down MAME's mouse button, moves the pointer to the second a few pixels at a time, lets go and saves the file in
  place with Command-S. The button is MAME's own input rather than a queued event because the ROM reads the button
  every tick and would let go of a queued mouse-down at once. A window dragged in is captured straight after its
  last drag. Dragging a split box splits a window (`--drag "Render:R Split saved=485,2>485,120"` in a 493-pixel-wide
  window), which Excel 1.00 offers no macro command for. In a split window `ACTIVATE.NEXT` moves to the next pane
  before the next window, so the script looks for a window until the first title comes back after another one.
- **Answers.** `run --answer TEXT` types the text into the next dialog with a text field, such as INPUT's, before
  answering it with Return; repeat it for each dialog, in order (`Macro Open Items` answers 16 INPUTs and the one
  asked again after "Number is invalid"). Once the answers run out such dialogs get Return alone.
- **Printing.** The boot disk gets the printer drivers beside the System (type `PRES`, `PRER` or `PRDR`, such as
  the Data disk's `Imagewriter`); without one, PRINT and PAGE.SETUP give #VALUE!. With it Excel prints for real,
  and with no printer attached waits at "Now printing page" until the run times out, so print with the Preview
  check box: `PRINT?()` in a `.commands` file shows the Print dialog, `--click Preview` ticks the box before the
  script answers it with Return, and `--capture-modal "Preview: Page 1=Preview.png"` captures Excel's preview
  window when it comes up and closes it with its Cancel button, after which Driver carries on. PRINT's own
  arguments do not reach the box: `PRINT(1,,,1,TRUE)` prints. The box stays ticked from one Print to the next, so
  `--click` leaves a check box that is already ticked alone. The `--capture-modal` captures are made in the order
  given, each when its window comes up; one followed by the same title with the next number (`Preview: Page 2`
  after `Preview: Page 1`) moves on with the window's Next button instead of closing it, so one Print can be
  captured page by page, and several files' Prints one after another. Each waits until the screen has stopped
  changing for a second, as the preview's shrunk page takes a while to draw. `TITLE@X,Y=FILE.png` first clicks at
  (X, Y) in the window's contents, such as on the preview's page to see it full size, and clicks there again after
  the capture (back to the shrunk page) before the window's button: in 1.5 Return does not leave the full-size view.
  Excel 1.5's Print dialog calls the box "Page Preview" (`--click "Page Preview"`).
- **Dialog items.** The script reads a control's own title, so `--click` finds the ImageWriter's paper buttons,
  whose titles the driver sets as its dialog opens (`--click "A4 Letter"`, `--click Wide`). Each `--click` applies
  to every dialog in a run, so print with different Page Setup choices in runs of their own.
- **Memory.** `--memory` saves the Mac's 4MB of memory with each capture, beside its PNG as `FILE.png.ram`, to read
  what Excel holds at that moment. Print Preview's page is a QuickDraw picture in memory (version 1, framed by the
  print record's page rectangle, such as `0000 0000 02F0 0280` followed by `11 01`), so the picture of each page can
  be cut out of the memory and read opcode by opcode.
- **Failures.** If Driver does not finish within `--timeout` seconds of emulated time (default 3600), `run`
  leaves the disk unchanged and keeps MAME's working folder, with the last screen as `screen.png`. `--work DIR`
  keeps it anyway, `--screen FILE` saves the last screen, and `--show` opens MAME's window at real speed to
  watch.

`excel-test experiment` takes the same `--excel`, `--program` and `--system`. `ExcelRunTests` runs Render Basics
through `pack`, `run` and `check` and compares the capture with its golden for 1.00, and runs it in each later
release whose variables are set (only that the run finishes for the French 1.01). Each test passes without
checking anything when its variables are not set or MAME is not installed.

## Running it in Mini vMac

Mini vMac is the backup, for watching a run by hand or anything the MAME script cannot do.
`tools/minivmac/start.sh SYSTEM.dsk EXCEL.dsk Test.dsk` restarts the emulator and mounts the disks in order. Things
to know:

- **Focus:** Mini vMac pauses whenever its window is not in front.
- **Disk limit:** Mini vMac mounts at most six disk images.
- **Ejecting:** ejecting a disk whose file was recently open can leave the Mac asking for it forever. Restart
  instead.
- **Saved files:** Excel's new files reach the disk image while Excel is running, so `check` can be run without
  shutting down. Copy the image first if Mini vMac still has it open.
- **Memory:** Excel 1.03 runs out of memory on a macro sheet of about 500 formulas, and Driver grows with every
  probe. Pack sheets of about 100 formulas, two or three at a time.

## Comparing drawing with Excel's screen

To check `ExcelRenderer` against Excel, pack sheets with `--keep-open` and capture their windows with
`excel-test run --capture`. `tests/Data/Screens` holds each capture as a one-bit PNG, with `index.txt` naming the
sample Excel saved and the window's title, and `ExperimentTests.Rendering_MatchesExcelsScreen` draws Excel's save
of each and compares every pixel. It needs the System's fonts and passes without checking anything otherwise:
set `MACEXCEL_SYSTEM` to Excel 1.00's Data disk image (or a System file's resource fork) to run it. To capture
them again, pack each volume's samples under the names in their titles:

```bash
cp "tests/Samples/Excel 1.00/Render Basics" "out/R Basics"
dotnet run --project dumper -- excel-test pack Render.dsk "out/R Basics" --volume Render --keep-open --no-probe
dotnet run --project dumper -- excel-test run Render.dsk --capture "Render:R Basics saved=Render Basics.png" -o tests/Data/Screens
MACEXCEL_SYSTEM=~/Excel/Data.img dotnet test --filter Rendering_MatchesExcelsScreen
```

Print Preview works the same way: `preview.txt` names each preview page captured (`--click Preview --capture-modal
"Preview: Page 1=Print Basic.png" --memory`), with the sample Excel saved, the page, the title `&f` printed and the
Mac's clock at the time, and `tests/Data/Pictures` holds Excel's picture of each page, cut out of the memory dump.
`ExperimentTests.PagePicture_IsExcels` compares the pictures byte for byte (no fonts needed) and
`PrintPreview_MatchesExcelsScreen` the windows pixel for pixel. A dump can hold an earlier page's picture too, left
in freed memory, so check which one is the page's.

Charts work the same way: `charts.txt` names each chart Excel saved after drawing it (the `Draw` samples), its
window's title and how many pixels the renderer still draws differently, and
`ExperimentTests.ChartRendering_MatchesExcelsScreen` checks that count. Charts open as `Volume:Name saved`; the
window shows the volume in its title. A window that runs off the foot of the screen is captured shorter and with the
screen's corner in it, so size such windows to fit (`=SIZE(300,170)`). To capture a chart Excel makes itself, pack a sheet whose `.commands` select its data and
run `=NEW(2)` (and a gallery format, such as `=GALLERY.PIE(5)`): Driver then saves the new chart under the sheet's
name.

Without MAME, capture them in Mini vMac: pack with `--keep-open`, run Driver, bring each window to the front from
the Window menu and capture Mini vMac's window at its exact pixels with macOS's `screencapture -o -l<window id>`
(from a terminal allowed to record the screen). Every emulated pixel is a 2 × 2 block in the capture, below a
28-pixel title bar: halve it and crop it to the window, title bar, frame and shadow, as one-bit PNGs like those in
`tests/Data/Screens`. Captures made this way include the mouse pointer, which `run --capture` keeps out of every
window, so they differ from the renderer where it lies.

## Results so far

| Date | Excel | Files | Result |
|---|---|---|---|
| Nov 2026 | 1.03 | `formulas-1.0` in six sheets (578 formulas) | All formulas match. Found the cell-table margin rule (spec §6.1). |
| Nov 2026 | 1.03 | `F 01`, `CLOCK.CH` through Driver | Formulas match. Excel sets name flag `0x04` on reference names (spec §11). |
| Nov 2026 | 1.5 | `formulas-1.5` sheets 1 and 7, including functions 256 and up, and `CLOCK.CH` | No unexpected differences |
| Nov 2026 | 1.00 | `F 01`, `CLOCK.CH` | No unexpected differences. Excel 1.00 re-saves the version-3 chart as version 12 (spec §16.2). |
| Nov 2026 | 1.00 | A workspace written by `ExcelWorkspace` | Reopened both windows and restored the calculation options (spec Appendix B) |
| Nov 2026 | 1.03 | `F 01` with `--recompile` | Found four parser differences, now fixed: unions of plain references (`26` with cached areas), the class of memory tokens, `=+1` and `=#REF!` (spec §15.4) |
| Nov 2026 | 1.03 | Experiments: CALCULATION, A1.R1C1, SET.PAGE.BREAK, TABLE, DEFINE.NAME, links, intersections | Calculation-mode values, reference style, page-break numbering, the macro-kind byte, state words 0x024 and 0x03E, intersection encoding (spec §6, §11, §14, §15). Tables do not fit the inferred layout (§12.6). |
| Nov 2026 | 1.00 | FULL, PRINTER.SETUP, Set Preferred Format, then Quit | All three unknown workspace fields (spec Appendix B) |
| Nov 2026 | 1.5 | FORMAT.NUMBER with `@` and colours, FREEZE.PANES, DISPLAY colour | Tokens `23`, `24`, window bytes 121, 127, 128 and the version-18 rule (spec §7, §13) |
| Nov 2026 | 1.03 | Every Gallery format and COMBINATION on `PROFIT CHART` (`--bytes`) | Explosion and data-label bits of point formats, overlay option flags, the gallery table (spec §16.5, §16.8, §16.10) |
| Nov 2026 | 1.03 | COLUMN.WIDTH, error formulas, `recalc 1`, `=(R1C1,R2C2)`, TABLE with one input | Column widths in pixels, all seven error codes, state word 0x018 makes Open recalculate, memory error `27` with #NULL! or #VALUE!, table byte 14 (spec §6, §12.4, §12.6, §15.4) |
| Nov 2026 | 1.5 | Re-saved version-18 sheets as samples | A stream position on a block boundary is stored as offset 512 (spec §1.2) |
| Nov 2026 | 1.00 | Chart > Axes on an overlay chart, with the chart code decompiled | Overlay axes are their axis line patterns; the overlay option flags share the main chart's scales; data-label bits and the two built-in text objects (spec §16.5, §16.7, §16.8) |
| Nov 2026 | 1.00 | A sheet linked to `Src`, saved while `Src` was open | External-document entries still start with 6 zero bytes (spec §8) |
| Nov 2026 | 1.00 | Number and date constants, intersections, array constants, `=#REF!`, `*` fill formats, deleting a table input | Integer limit, 1904 dates, array-constant classes (a parser fix), `#REF!` as `2A`, token `0A`, the table's deleted-input bit (spec §7, §12, §15.4) |
| Nov 2026 | 1.00 | Chart code decompiled, checked against the gallery samples | Axis words 8 and 10, the text objects' positions, how point formats are keyed, and that overlay flags 11–10 have no effect (spec §16.5–16.8) |
| Nov 2026 | 1.00 | Charts built with `dumper newchart`, and Chart > Add Arrow | Excel re-saves library charts unchanged apart from its code segment and memory leftovers; fixed two series-header constants and the label strings; arrows are text objects (spec §16.7, §16.9) |
| Nov 2026 | 1.00 | A table saved with a non-zero list link | Open relinks it but does not calculate it, and Save writes 0 (spec §12.6) |
| Nov 2026 | 1.00 | Format > Patterns on an arrow, twice | Arrow pattern, shaft weight, head width, length and style (spec §16.7) |
| Nov 2026 | 1.00 | Format > Patterns on two markers of a line series | Marker values and point-keyed overrides (spec §16.8); the 15 fill patterns came from `PCOD` 0 |
| Nov 2026 | 1.00 | Library charts opened on screen, and variants mixing Excel's and the library's records | Library charts drew nothing: `ChartSeries.Create` left series bit 10 clear and `Chart.Create` wrote an invisible default series format. Fixed; all four library charts now draw (spec §16.9) |
| Nov 2026 | 1.00 | Format > Patterns on a column series; series with and without a source document | Point-format border and area; Excel 1.x series need a source document, references without `=` (spec §16.8, §16.9) |
| Nov 2026 | 1.00 | Two sheets of overflowing text, state word 0x01A 0 and 1 | No visible difference; Excel ran its whole-sheet pass and saved 0 (spec §6) |
| Nov 2026 | 1.00 | Empty arguments and SERIES entered with FORMULA; three more arrowhead settings | Type bit 0x80 and flag 0x02 (spec §15.3); arrow head length and style corrected (§16.7) |
| Nov 2026 | 1.00 | Chart > Add Legend on a library chart | Chart header bit 15 is the legend (spec §16.5) |
| Nov 2026 | 1.00 | Sheets with overflowing text and Fill-aligned runs, saved with state word 0x01A at 0 and 1 | The word has no visible effect (spec §6) |
| Nov 2026 | 1.00 | DCOUNT with field 1, 0, empty and 2, re-entered with `--recompile` | An empty argument whose type has bit 0x80 is "not given" (spec §15.3) |
| Nov 2026 | 1.01 (French) | A formula sheet probed with GET.FORMULA, then NEW(1) and SAVE.AS | One-byte extra header; French built-in names, function names and R1C1 letters; same tokens (spec §2.1, §11, §15.4) |
| Nov 2026 | 1.04 | CHANGE.LINK and a three-argument OPEN with `--excel 1.04 --recompile`, and a sheet with no new functions whose count was set to 209 | Import word 0x740A; function count from the formulas (209, 208); same tokens as the library (spec §2.1, §2.3, §5) |
| Nov 2026 | 1.06 | The same two sheets as the 1.04 run | Same tokens, import word 0x740A and function counts as 1.04 (spec §2.1, §2.3) |
| Nov 2026 | 1.5 | Library line charts with 102 and 103 points, opened and saved | Chart version 1 for more than 102 categories (spec §16.2) |
| Nov 2026 | 1.5 | `SIMUL EQUATIONS` opened and saved by hand; FORMAT.NUMBER with a text section, a trailing comma and two plain sections | The released 1.5 saves `SIMUL EQUATIONS` as version 17; text sections and trailing-comma scaling make version 18 (spec §2.1, §7) |
| Nov 2026 | 1.5 | Functions 256–291 from `formulas-1.5`, with `--recompile` | Excel 1.5's tokens match the library's; saved as the `Functions 256 And Up` sample (spec §15.2) |
| Nov 2026 | 1.00 | `Literals` written by the library with function count 209 and one extra function name, and with 208 | 1.00 refuses a count above 208 ("File is not a saved worksheet") before reading the names; 208 opens (spec §5, §14) |
| Nov 2026 | 1.5 | `formulas-1.5` sheets 2–6 with `--recompile`, and `BREAK CHART` and `PROFIT CHART` | Charts and sheets 3, 4 and 6 match. Array-formula operands take array class only inside array arguments, and 1.5's Save writes `DATA.DELETE?()` as `41 82`; both now in the parser (spec §15.4). GET.FORMULA gives every cell of an array range the anchor's text; the check now reads it from the anchor. |
| Nov 2026 | 1.00 | Six array formulas re-entered with `--recompile` | An operator at the top of an array formula leaves its operands in value class, as in 1.5 (spec §15.4) |
| Nov 2026 | 1.00 | `formulas-1.0` sheets 2–6 with `--recompile`, and IF and CHOOSE probes, some typed | Sheets 3–6 match. Function calls inside IF and CHOOSE follow the ordinary argument rules, typed or through FORMULA; the 1.00 disk's macro sheets carry an earlier compiler's reference classes (spec §15.4) |
| Nov 2026 | 1.5 | `formulas-1.5` sheet 1 with `--recompile` | Matches, apart from GET.FORMULA's whole-row text for `=A1:IV16384` |
| Nov 2026 | 1.00, 1.5 | TEXT of every sample format for ten values; dates around 2040; `=""&A1` for General | The library matches every result after fixes: the zero section for values that round to zero, `-` before single-section dates, rounding to the second, the 2040 date limit, and General's 14 digits and range ([Display](Display.md)). TEXT will not take General or fills. |
| Nov 2026 | 1.00, 1.5 | FORMAT.NUMBER with the formats in `tests/Data/number-formats-1.0.txt` and `-1.5.txt` | Every one compiles to the bytes `ExcelNumberFormat.Parse` gives (spec §7) |
| Nov 2026 | 1.00, 1.5 | Questions from comparing with BIFF2: TRUE, FALSE, errors and whole numbers typed with FORMULA; TRUE, FALSE and errors in array constants; DEFINE.NAME with relative references, used from other cells | Constants are cell type 4 (a Boolean-or-error flag and a value); integer cells are unsigned, so 40000 is an integer and −7 a number; array elements of types 4 and 16; a relative part of a name's reference is an offset from the cell using the name, as in BIFF2. Both releases save the same bytes (spec §9, §11, §12.5; `Constant Cells`, `Relative Names`, `Array Constant Types`) |
| Nov 2026 | 1.00 | Every sample exported with `--save-as 2` (SYLK), compared with the library's reading, then with its own SYLK export; cell-type switches decompiled; whole rows and columns and long constants typed | Values, formats, styles, protection and names all agree. Found the 1.00 format-text rule (`;;` shows as `;`), whole-row and whole-column text, 14-digit constants and that cell type 7 is never written. `ExcelDocument.ExportSylk` now writes the same bytes for all 84 (`tests/Data/Sylk`) (spec §7, §9, §15.4, [SYLK](Sylk.md)) |
| Nov 2026 | 1.5 | 94 samples exported with `--save-as 2 --excel 1.5` (all but `Worksheet1`, which failed to export), and 1.5's writer compared with 1.00's | Three changes: export-form format text with every literal escaped, a whole `F` record for every cell of a grid with a margin, and the gridline colour. `ExportSylk(…, ExcelVersion.Excel150)` writes the same bytes for all 94 (`tests/Data/Sylk 1.5`). A format of only a text section shows as `@` (spec §7, [SYLK](Sylk.md)) |
| Nov 2026 | 1.00 | Every sample with junk (`A5`) in every field the spec called ignored or rebuilt (`excel-test junk`), opened and saved by Driver; categories bisected on `Table Relinked` and `COMMISSION TEMPLATE` | 61 files across four disks open and save back with only the expected changes (name flag bits cleared). Formula bytes 8–10 are not junk: junk there makes Excel recalculate and can hang it. Open resets most state-block pointers (`10.00`) but keeps 0x028, 0x030, 0x03C and the print-title values, and does not clear the margin row's transient marks. A long Driver run of fully junk-filled files (disks A2 and A3) still crashes or hangs Excel saving a large sheet (`TEXT Formats 1`, `COMMISSION TEMPLATE`, system errors 3 and 25), while the same runs with the clean files finish. Every category on its own passes over the same run, including the window pointers and the name flags; names and windows together fail, so it takes junk in more than one place, building up over a session (spec §6, §9, §12.3). The window pointers are not the cause: Open reads each window record and its selection list, then overwrites offsets 23 and 29 with the new selection list and the document before anything uses them (`46.06`). The cause, found later: junk in the row index (§8), which Open treats as a size and allocates from, about 84 KB per row at `A5 A5`. With it Excel runs out of memory after a few files and hangs saving a large sheet (`COMMISSION TEMPLATE` after three others); the same files with `01 01` there save. No other single group of fields triggers it, and the junk command now leaves the row index out by default |
| Nov 2026 | 1.00 | 181 formulas probing arithmetic, rounding, dates, text, comparisons and errors, on worksheets whose formulas were marked as waiting to be recalculated (`FF FF` at offset 8) | Excel calculated them on open; the results are in `tests/Data/calc-1.00.txt` and described in docs/Calculation.md. IEEE double arithmetic, its own elementary functions, SIGN(-0) = −1 and wrong DATE results (`Calc 1`, `Calc 2`) |
| Nov 2026 | 1.00 | `Expenses`, `DB.FORM` and `LOAN1` with junk in the code-segment count (header word 12) or in the section table | All six open and save normally: Open reads neither. The library now reads them too, finding the sections by reading through them (spec §4, §5) |
| Nov 2026 | 1.00 | `Dirty 0000`, `Dirty FFFF`, `Dirty FFFE` and `Dirty 1234`: =1+1 and =A1*10 saved with the value 99 and those bytes at formula offset 8 | `FFFF` and `1234` recalculate on open (2 and 50); `0000` and `FFFE` keep 99. Offset 8 is the formula's link in the list of formulas waiting to be recalculated (spec §12.3) |
| Nov 2026 | 1.00 | GET.FORMULA of nine long number constants | Constants show as General does: 14 digits, rounded, a tie rounding down; all nine match the library (spec §15.4) |
| Nov 2026 | 1.00 | Drawing code decompiled; `Fit` (19 General numbers in 13 column widths, plain, bold and italic), `Spill` and `More` (alignments, neighbours, fills, hidden columns) and `Zero` (negatives that round to nothing) built by the library and read off the screen, with pixel positions measured from a screenshot | The room is the column less 4 pixels and the italic allowance; General's digits, the `#` count and centring, alignment offsets, where text runs on and stops, and fill counts, all in pixels of Geneva 10. A negative number that rounds to nothing shows as `0` ([Display](Display.md); `tests/Data/display-1.00.txt`, `DisplayTests`) |
| Nov 2026 | 1.00 | `Order` and `Circ` (every formula marked waiting) and six `It` sheets (iteration set with `CALCULATION`, formulas entered with `FORMULA`); the calculate loop and Open's reading of the state block decompiled | Recalculation follows dependencies; circular references without iteration keep their values; iteration stops at the first iteration whose every change is strictly below the maximum change, or at the maximum count; the entered cell goes first. Open takes the calculation settings from a file only when no other document is open (docs/Calculation.md, spec §6). Excel's saves are the samples `Recalculation Order`, `Circular No Iteration`, `Iteration Count`, `Iteration Five`, `Iteration Converge`, `Iteration Big Change`, `Iteration Pair` and `Iteration Settings Kept` |
| Nov 2026 | 1.03, 1.5 | The junk test (`excel-test junk`, default categories) on 13 samples in Excel 1.03 (`Expenses`, `DB.FORM`, `MATRIX`, `Array Formula Classes`, `Relative Names`, `Table Deleted Input`, `Column Widths`, `Errors`, `Intersections`, `Page Breaks`, `Table`, `Macro Names`, `Recalculated`) and 12 in Excel 1.5 (`ACCOUNTS MACROS`, `BEARINGS`, `CASHBUDGET`, `COMMISSION TEMPLATE`, `Colour Formats`, `Constant Cells 1.5`, `Format Text Section`, `Formulas 1.5 Sheet 1`, `Frozen Panes`, `INVENTORY`, `INVOICE MACROS`, `LOAN1`), opened and re-saved with `--no-probe` | Every file opened and saved back with the same content, as in 1.00. The only differences: the junk in the names' flag bytes, which Excel clears; the calculation mode, which Excel takes from its own settings (spec §6); and Excel 1.5's usual rewrite of the pre-release `42 01 39` calls in `INVOICE MACROS` (Excel bugs) |
| Nov 2026 | 1.00, 1.03, 1.5 | An empty worksheet built by the library (825 bytes), and cut-down copies: without its names, without its window record, without both (701 bytes), and cut off before section 7, after the cell data, after the cell table, after the section table, after the state block and after the header | All three releases open the first four and refuse the rest; Excel 1.03 crashes on the one missing only section 7. Saved back, a sheet gets Excel's five built-in names; one with no window record opens with no window and is saved without one, and the Driver's `CLOSE()` then closes the Driver itself (spec §17.2). Excel's saves are the samples `Minimal Bare` (1.00, 1.03, 1.5) and `Minimal No Window` (1.00) |
| Nov 2026 | 1.03, 1.5 | The drawing sheets `Fit`, `Spill`, `More`, `Zero` and `Gen11b` opened in Excel 1.03 and 1.5 and compared with Excel 1.00's screenshots pixel by pixel | In Geneva 10 both draw every cell exactly as 1.00 does. In Geneva 11 (`Gen11b`), 1.5 draws the cells as 1.00 does, while 1.03 adds a pixel per character when checking whether text fits. The heading letters differed because 1.03 and 1.5 ran under a later System than 1.00: Excel 1.00 under that System matches 1.5 pixel for pixel, so the headings come from the System's Font Manager ([Display](Display.md); `DisplayTests`) |
| Nov 2026 | 1.00 (patched) | A copy of Excel 1.00 with its base function count lowered from 208 to 200 (one word of start-up p-code); FORMULA entered `=FULL()` in a macro sheet with count 200, saved, then reopened, and reopened with one name changed | Save wrote count 208 and the names of functions 200–207 at the start of section 7, as the spec describes from the code; Open accepts the file and shows "File error" for the changed name, leaving the document open (spec §14). The file is `tests/Data/Function Names 1.00 Patched` |
| Nov 2026 | 1.00 | The 18 single-chart samples with `A5` in every chart field the spec called unused or left over (chart header byte 5, the scale pointer, byte 137, the drop-line and hi-lo-line unused bytes, the pointers at 262, 358 and 362, the built-in text objects' string pointers and font byte 0, and the default point format's bytes 0 and 5 and unused bits), opened and saved by Driver; the unjunked charts as a control; then one field group at a time on `Area Drop Lines` | All ignored except record offset 362, the head of the in-memory list of data-point formats: with junk there and no formats, Excel lost the series and wrote garbage records (`tests/Data/Point Format Head Junk 1.00`). The other 17 fields re-saved cleanly on all 18 charts (spec §16.5) |
| Nov 2026 | 1.00 | The rare parts of the format: values at A16384, IV1 and IV16384 and arrays at the corner (`Edge`, then `Edge Column` and `Edge Row Array` separately), NEW.WINDOW twice with SELECT, MOVE and SIZE (`Three Windows`), PAGE.SETUP on a chart (`Chart Page Setup`), and quitting with those open (`Resume Excel 3`) | A value in the last row or column gives a margin row or column past the sheet (16385 rows, 257 columns), and arrays there save and reload; both edges at once run Excel out of memory. Several windows save newest first; the chart page setup and a many-window workspace are as the spec describes (spec §6.1, §13, §16.6, Appendix B). `Edge Row Array` (329 KB) is not kept |
| Nov 2026 | 1.03, 1.5 | The same three-window test (`Three Windows 1.03`; in 1.5 with frozen panes in one window and red gridlines in another, `Three Windows 1.5`), then Quit with the windows open | Both save the windows newest first, as 1.00 does; 1.5 saves version 18 with each window's panes and colour in its own state. Neither disk showed a new workspace after Quit, because the disks were copied before the emulated Mac flushed its cache (see the next row) (spec §13, Appendix B) |
| Nov 2026 | 1.03, 1.5 | Started Excel, opened one document (`Expenses` in 1.03, `Formulas 1.5` in 1.5), chose Quit, then Shut Down in the Finder before copying the disks | Both wrote a workspace: 1.03 to its program disk (`Resume Excel 1.03`), 1.5 to the startup disk's System Folder (`Resume Excel 1.5`), in 1.00's layout. Before Shut Down, 1.03's disk had the new data but the old length and date (spec Appendix B) |
| Nov 2026 | 1.00 | QA of the library: number cells holding NaN and infinities with formulas on them; names written out of order, then typed formulas and DEFINE.NAME; FORMAT.NUMBER and TEXT with 15 to 200 decimal places; Mac Roman characters on screen; number constants entered with FORMULA, bisected | Excel keeps NaN and infinities and calculates with them but never makes one (overflow is `#NUM!`); General shows them as ±1.7976931348623E+308 and -2.6965397022935E+308, other formats as `#`. Out-of-order names break typed lookups (`#NAME?`), so the library sorts changed names on save. 128 or more decimals are plain decimals (the header difference is 8-bit). `0xDB`, `0xDE`, `0xDF` and `0xF0` have no glyph in 1.00's System. Constants are taken from 1E-307 to below 1E+306 by value; outside, a formula is refused and a constant becomes text (spec §1, §7, §11, §12.1, §15.4; `NaN Cells`, `NaN Wide`, `Names Unsorted`, `Many Decimals`, `Huge Constants`, `Constant Limits`, `Constant Range`, `Constant Edges`). Excel 1.00's master disk image fails its key-disk check under Mini vMac; use the archive.org copy |
| Nov 2026 | 1.00 | Ranges with an intersection of cells that do not overlap on a side (`=(R1C1 R2C2):R3C3`, both sides, inside SUM, and inside a union), entered with FORMULA, to settle a case the old compiler crashed on | A side with no area makes the range stand for none, and no area is a #NULL! memory error (`27`) in every class, not only value class. The rewritten compiler follows both rules (spec §15.4; `Empty Intersection Ranges`) |
| Nov 2026 | 1.00 | TEXT of 27 values in 11 formats (297 cases), chosen where the double's binary expansion, Excel's 14-digit conversion and rounding ties give different text | Every number format rounds Excel's 14-digit conversion half up to its places, not the double itself: 50 cases the library got wrong before, all now matching. TEXT gives #VALUE! past 255 characters ([Display](Display.md); `TEXT Digits 1`–`3`) |
| Nov 2026 | 1.00 | Sheets built to show text, bold, italic, alignments, fills, borders, a selection, scrolling, no gridlines, no headings, formulas shown, odd and hidden column widths, `Expenses`, Geneva 11 and 12, New York 10 and Monaco 9 as the standard font, and 17 scroll positions to row 16383, opened with `--keep-open` and each window captured from the screen | `ExcelRenderer` draws all but Geneva 11 pixel for pixel, apart from the mouse pointer: headings, gridlines and their pattern phase, clearing under spilled text, QuickDraw's italic, the selection and active cell, Excel's split boxes, the thumbs, and the grey past row 16384. The vertical thumb fits the 17 positions but its rule is inferred; Geneva 11, stretched from 12, differs in about 1,000 pixels (spec §13, [Display](Display.md); the `Render` samples, `tests/Data/Screens`) |
| Nov 2026 | 1.00 | The same captures, with the vertical scroll bar's code decompiled (`18.0c`, `18.12`) and the Mac Plus ROM's text drawing read (`FMSwapFont`, `DrText`, `StretchBits`) | `ExcelRenderer` draws every capture pixel for pixel, Geneva 11 included, apart from the mouse pointer. The vertical scroll bar runs to 17982, with the first and last 20 rows taking 819 each; a scaled size is 234/256 of Geneva 12, not 11/12, which fixes the text widths, and StretchBits ORs together the rows and columns it shrinks ([Display](Display.md)) |
| Nov 2026 | 1.00 | The headless harness (`excel-test run`, MAME's Mac Plus): the 27 `Render` windows captured again, `TEXT Digits 1`–`3` run again from their sheets and checked with `check` | Every window equals Excel 1.00's screen under Mini vMac outside the pointer, which the old captures held, and `ExcelRenderer` draws every pixel of each, frame and shadow included; the screens are now these captures. The TEXT sheets' saves have the same cells as the Mini vMac run and the samples, and `check` gives the same result. Excel 1.00's copy protection checks the disk Excel runs from |
| Nov 2026 | 1.00 | `DEFINE.NAME` with every Mac OS Roman character from `0x80` to `0xFF` in a name, one sheet each after 31 plain names, run with `excel-test experiment` (128 sheets on nine disks in about 40 seconds); then twelve names and their equivalents (`Name Equivalents`) | Names compare ignoring case and accents, with `Æ`/`æ` as AE, `Œ`/`œ` as OE and `Ø`/`ø` as O; equal names are one name, which a later definition renames; `ß`, symbols and the capitals `0xE5`–`0xF4` are refused. The library's name order and formula name lookup now follow this (spec §11; `tests/Data/name-characters-1.00.txt`). About one save in twenty under MAME reached the directory without its data; `experiment` runs those again |
| Nov 2026 | 1.00 | `Referenced Cells` (seven formulas referring to cells, whole rows and columns, areas to the last row and column, a name and another document) and its macro-sheet twin, opened and saved; then names defined with R1C1 offsets and used from other cells, typed by FORMULA in new sheets (`Name Relative Down`, `Off`, `Wrap Row`, `Wrap Column`) | Open grows a worksheet's table to every cell its formulas refer to, names' definitions included, plus the margin; areas reaching the last row or column don't count in that direction, other documents and macro sheets don't count at all. A relative name counts from the cell that uses it and wraps round the sheet; a formula whose table would not fit in memory gives `#VALUE!`. Typing a formula grows a new sheet's table in the count form, without a margin. The library sizes the tables it writes the same way (spec §6.1, §11) |
| Nov 2026 | 1.00 | TEXT of three values in ten scientific formats, among them a run after the exponent with and without a `.` before it (`0E+00 0`, `0E+00.0`) | The exponent fills the digit runs after the `E` up to a `.`, padded to the placeholders after the `E`; runs after the `.` show only their 0s. The library showed `0E+00.0` as `1E+03.0` and `0E+00 0` as `1E+003 0` before; all ten now match ([Display](Display.md)) |
| Nov 2026 | 1.00 | 960 random formulas on 12 sheets, recompiled by Excel (`--recompile`); then the refused and crashing ones narrowed down with FORMULA in R1C1, one per sheet | Excel's compiler takes only references (or IF, CHOOSE, INDEX and other functions that can return one) as operands of `:`, intersection and union, and as arguments typed R alone; 62 formulas the library compiled were refused, and the library now refuses them too. Excel pairs `cell:cell` into an area before other ranges (`=B$2:$C3:B2:C3`), which the library now does. FORMULA reads R1C1 only, and R1C1 text turns relative whole rows and columns into two areas, so those differences were not real. Two refused shapes crash Excel instead (spec §15.4, [Excel bugs](ExcelBugs.md)) |
| Nov 2026 | 1.00 | The 1,042 TEXT results of the earlier random formats again, with Excel's display routine (`19.0d`) and format compiler (`07.09`) read from their code; then 1,200 new random formats (`TEXT Formats 01`–`23`; seven sheets crashed Excel) | The library's display now follows `19.0d` token by token: a second `.` prints and the decimals go on, each decimal run pads on its own, integer digits no run took come out at the point, the exponent's digits spread over the runs after the `E`, percent signs do not scale a scientific number, an empty section still shows `-`, and only the hour just before AM/PM is 12-hour. 237 differences became 5, and on the new formats 810 of 815 agree; every remaining one is a format whose exponent count Excel's compiler writes onto the `E` when it pads a thousands format, which the library now does too, leaving a count byte Excel fills from memory (spec §7, [Display](Display.md)) |
| Nov 2026 | 1.01, 1.03, 1.04, 1.06, 1.5 | `excel-test run` and `experiment` in MAME: Render Basics in each release, captured; eight 1.03 samples (`Column Widths`, `Errors`, `Intersections`, `Macro Names`, `Table`, `Combination`, `Pie Exploded`, `Recalculated`) and seven 1.5 samples (`Colour Formats`, `Frozen Panes`, `Format Text Section`, `Functions 256 And Up`, `BEARINGS`, `LOAN1`, `PROFIT CHART`) on two disks each | Every release runs headless from its own disks under System 3.2, about four seconds a disk. Excel's saves match, apart from `Macro Names`' calculation mode (Excel's own setting) and the French built-in names 1.01 adds. 1.03 and 1.5 leave the volume out of a window's title; 1.5 titles its formula bar with its font's name |
| Nov 2026 | 1.00 | 116 formulas typed in A1 text with `sheet --type`: whole columns and rows with every placing of `$`, ranges, intersections and unions of them, §15.4's range and reference-operand cases, signs before whole rows, and unions without parentheses mixed with other operators | Typed `=D:E`, `=$D:E` and `=30:31` are one area, unlike their R1C1 text. Three parser fixes: a comma outside a function's arguments is a union binding more tightly than every operator but range and intersection (`=1+D30,E31` is `1+(D30,E31)`), whole rows can follow an intersection's space, and a sign against digits makes a number (`=-30:31` is refused); a union with an empty side is a #NULL! memory error. The library now compiles every typed text to Excel's tokens and refuses the 20 Excel refuses (spec §15.4; `Typed Columns`, `Typed Rows`, `Typed Ranges`, `Typed Signs`, `Typed Unions`) |
| Nov 2026 | 1.00 | The seven random-format sheets that crashed Excel, split into 280 formats with TEXT and FORMAT.NUMBER on sheets of their own | Only TEXT crashes, and only for a format with two exponents in a section after the first, whichever section the value uses; with them in the first section TEXT gives `#VALUE!` (`TEXT Two Exponents`), and FORMAT.NUMBER refuses both. `pack` now warns about these and the other crashing shapes ([Excel bugs](ExcelBugs.md)) |
| Nov 2026 | 1.00 | `Calc 3`: 166 function results, among them square roots, exponentials, logarithms and trigonometry up to 1E9, MOD and ROUND at their limits, financial functions, statistics, dates and text, compared with correctly rounded values | `LN` and `LOG10` were exact, `EXP` and `SQRT` at most a unit out, the trigonometric functions within 2 units up to 3 and up to 189 at 1E8, then #NUM! at 1E9; `MOD` fails for large quotients, `ROUND` works on the 14-digit conversion, times round to the second, and `RATE` without a guess fails over 360 periods ([Calculation](Calculation.md); `tests/Data/calc-1.00.txt`, now checked against all three Calc samples) |
| Nov 2026 | 1.00, 1.04 | The System files of Excel 1.00's Data disk and of Excel 1.04's disk (System 3.2), read with `excel-test files` | The Data disk's System has no `FOND` resources; System 3.2 has five, and Geneva's gives bold an extra width of 0, which is why a scaled size's bold headings are lighter under it ([Display](Display.md)) |
| Nov 2026 | 1.00 | 123 library charts with chosen data, fixed scale fields, stacked, 100%, logarithmic and scatter formats, and windows from 70 to 330 points (`newchart --scale`, `--log`, `SIZE`), with the scale code (`37.0a`, `37.16`, `37.2d`) decompiled | Excel saves the automatic scale it drew with; the library now works it out to the bit for every chart sample, Excel's own from 1.03 and 1.5 included: the 8% rule for starting at zero, the major units 10, 20, 50 × a power of ten, stacked totals counted positive, logarithmic scales as exponents, and the label count that fits the plot area (`Scale` samples; [Display](Display.md)) |
| Nov 2026 | 1.00 | 30 more library charts: fixed ends beyond the data, and overlays with their axes shown and hidden, shared and not (`newchart --overlay`, `--share`, `--hide-overlay-axes`); four chart windows captured at heights from 130 to 250 points | A fixed end beyond the data gives a negative range, whose major unit Excel takes from its size, and the zero test that divides by 0 never starts at zero. Excel works out the overlay's shared-scale flags again at each drawing (`37.34`) and plots both charts on their combined data (`37.2f`); the library now does both, matching all 139 chart saves. On screen the labels keep their size in every window, and the value axes' interval counts fit the plot height ÷ the label height ([Display](Display.md)) |
| Nov 2026 | 1.00 | 495 library charts in threshold sweeps: line charts at 17 window heights in the System font and 9 each in Geneva 9 and New York 9, line charts at 7 widths, and bar charts at 13 widths, each with 9 data ranges that change the major unit at one interval count (`newchart --axis-font`); `37.08`, `37.10` and `37.0e` decompiled | `37.0a` counts labels against the plot area before the labels are laid out. Each window size gives one interval count, the same for every data range; width makes no difference to a vertical axis. The counts first seemed to fit labels a pixel shorter than their fonts, until the label layout (next row) explained them ([Display](Display.md)) |
| Nov 2026 | 1.00 | The label layout decompiled (`37.09`, `37.0e`, `37.0f`, `37.2a`, `37.2b`) and checked against the 495 sweep charts | The room the labels take is their extent (text plus a pixel of margin round it; 100 twips more beside the value labels across), half the other axis's labels overhanging, and two tick lengths, on each side; the count divides by the font's ascent and descent. Worked back from the saved layout, it reproduces the scales of all 728 chart saves (`ChartDocument.GetLabelSpaces`; [Display](Display.md)) |
| Nov 2026 | 1.00 | 21 column and bar charts Excel made with NEW from text categories in a worksheet (`sheet --worksheet` with `cell` lines), long labels, single long words, hyphens, ten narrow categories and small windows; the label layout's line breaker decompiled (`33.1d`, `33.1e`, `33.1f`, `33.21`) | Category labels wrap to their slot a word at a time, a word running to the next space or hyphen, and a word too wide breaks between characters; each line takes 240 twips of Geneva 9 off the plot area, exactly as the library now works out (`Labels` samples, `ChartDocument.GetTickLabelSize`). Charts Excel makes label in font 1, the application font, which is Geneva ([Display](Display.md)) |
| Nov 2026 | 1.00 | The chart layout decompiled (`37.03`, `37.04`, `37.07`, `37.0f`, `37.2c`, `38.02`) and run forward from each save's chart area | The chart area, border, title (its box plus 5% of the chart's height), tick length (the smaller side ÷ 70) and the labels' room give the plot area Excel saved for all 716 charts without a legend, axis titles or overlay; number labels are formatted as General in their slot's width, only the ends (and ends ± a unit) measured. A library chart never drawn gets Excel's layout and scales ([Display](Display.md), `ChartDocument.LayOut`) |
| Nov 2026 | 1.00 | 23 library charts with legends in every position (two and five series, categories, bars) and axis titles, a long title and a scatter chart with all three (`newchart --legend`, `--value-title`, `--category-title`); the legend and axis-title layout decompiled (`57.00`–`57.04`, `37.05`, `37.06`, `33.1e` vertical text) | The legend's entries (key, text, margins, 80-twip spacing), columns and rows, the axis titles' widths and vertical text, and text objects' fonts at mem 20 and 21 give the plot area of every chart Excel 1.00 saved without an overlay, 745 in all; library charts with legends and titles laid out before Excel drew them come out the same (`Layout` samples) |
| Nov 2026 | 1.00 | Twelve charts (line, column, bar, stacked area, scatter, logarithmic, pie, with titles, axis titles, legends and a smaller window) opened with `--keep-open` and each window captured from the screen; the drawing code decompiled (`32.04`–`32.07`, `3a.00`–`3a.0f`, `39.00`–`39.04`, `53.03`, `53.08`, `55.00`, `56.00`–`56.06`) and the Mac Plus ROM's DrawLine disassembled | `ChartRenderer` draws ten of them pixel for pixel, title bar included: lines are QuickDraw's slab lines drawn by length from half a pen off their point, ticks are a 70th of the plot area's smaller side, markers are Excel's 8 × 8 bitmaps with a larger mask, columns follow the overlap and gap, areas are QuickDraw polygons clipped to the plot area, and pies are QuickDraw arcs with radii from Excel's sine table. The two legends differ (592 and 358 pixels) and the logarithmic chart's first point (31) ([Display](Display.md) "Drawing a chart"; the `Draw` samples, `tests/Data/Screens/charts.txt`) |
| Nov 2026 | 1.00 | 41 more charts opened and captured: legends in every position with entries of different widths, a category legend, scatter and pie legends; logarithmic scales; stacked, 100% and stacked bar columns; overlays; exploded pies; data labels on columns, bars, lines, scatter charts, pies and areas, from library charts and from charts Excel made itself with `NEW(2)` and the gallery; the legend, data label and pie code decompiled (`57.00`, `33.05`, `33.08`, `33.0d`, `33.10`, `39.01`, `53.04`, `55.03`, `56.0b`–`56.0f`) | `ChartRenderer` draws 47 of the 53 captured chart windows pixel for pixel; the rest differ by a pixel in a label's place. Tick labels erase their text's rectangle, area borders run up the left side and down the right a pixel in, clipped to the area, and an overlay's series take the first automatic patterns. Library charts had blank data-label templates, so Excel labelled them with the series' name: `Chart.Create` now writes Excel's ([Display](Display.md) "Drawing a chart", spec §16.5; the `Draw` samples) |
| Nov 2026 | 1.00 | 12 line charts with Geneva 9 labels at window heights from 161 to 282 points (`=SIZE`), and two Excel-made charts again at a size that fits the screen; `55.02` decoded further | Every one of the 64 captured chart windows now matches pixel for pixel. The chart area's foot stands the top margin up from the drawing's even when the drawing leaves an odd twip; an area's base is the category axis's line moved half a pen toward it; tick labels erase their box as data labels do. Captures of windows running off the screen held its corner ([Display](Display.md) "Drawing a chart"; the `Draw` samples) |
| Nov 2026 | 1.00 | Library charts with drop lines and hi-lo lines (`newchart --drop-lines`, `--hilo-lines`), a stacked area chart Excel made from a sheet of zeros, six arrow charts and `CLOCK.CH`, captured; the chart driver's clipping (`31.03`, `31.06`), the area border (`55.01`), the text erase (`33.09`, `33.0a`) and the arrow (`52.00`–`52.04`, `38.01`, `38.06`) decompiled | All 12 windows match pixel for pixel (`Draw Arrow`, `Draw Drop Lines` and the others in `tests/Data/Screens/charts.txt`), and the 64 earlier ones still do. Three inferred rules gave way to the code: a label erases behind each of its lines rather than its box, an area's border is clipped short of its last point rather than to its region, and series are clipped to the plot area with its foot three pixels lower, markers and hi-lo lines to the plot area widened by 4 pixels. An arrow's shaft stops halfway between its barbs and its tip, drawn with a pen its weight square. `CLOCK.CH`'s labels draw bold with the style bits the spec's codes give as italic (spec §16.4, §18; [Display](Display.md#drawing-a-chart)) |
| Nov 2026 | 1.00 | SELECT.CHART then STYLE(TRUE,FALSE), STYLE(FALSE,TRUE) and STYLE(TRUE,TRUE) on library charts with titles; the chart text font code (`33.22`) and the font code writer and reader (`5d.06`, `5e.13`) decompiled | STYLE leaves a chart unchanged. The code settles the style bits: bit 4 of a font descriptor's byte 3 is bold and bit 5 italic, written as font codes `0x80` and `0x40`, the reverse of what the spec said; every sample agrees, `CLOCK.CH`'s bold hour labels included. Converting codes back maps any font byte below 16 to Geneva and opens index 2 as 18 points, so 15-point text does not survive (spec §16.4) |
| Nov 2026 | 1.00 | Library column and line charts with point labels on 1234.5678, 1.2345E-05, −3.5, 98765432, 1/3, 2.5E-7 and 12345678901, and pies with percentage labels on thirds and on 1, 2, 3, 1000 and value labels on 0.5, 1.25, 7 (`newchart --labels`), captured | All five match pixel for pixel once two rules changed: Excel truncates a slice's boundary to whole degrees (20.57° is drawn at 20°, where the renderer rounded), and labels a column too short to draw. Point labels of General series show values in General, and pie percentages are in 0.00%, as the renderer assumed (a later run found that labels take their series' format) (`Draw Labels General`, `Draw Pie Values` and the others; [Display](Display.md#drawing-a-chart)) |
| Nov 2026 | 1.00 | Four library column charts of chart version 8 (no hidden fonts) whose axis font descriptors hold codes 1, 0, 15, 16, 31, 32, `0x50` and `0x81` with size indexes 0–2, opened, drawn and saved; the text layout (`33.1d`–`33.1f`) decompiled | Excel saved the fonts the code-derived conversion gives: Geneva below 16, New York to 31, the System font above, sizes 9, 12, 18 (12, 18, 24 for the System font), `0x80` bold and `0x40` italic (`Font Codes H1`–`H4`, spec §16.4). All four windows match pixel for pixel once italic labels are half the ascent wider, as `33.1f` makes them. The library also took versions 2 and 3 at face value; Excel opens them as 12 (spec §16.2) |
| Nov 2026 | 1.00 | Library charts of versions 0, 1, 2, 3, 4, 5, 8, 12, 13, 16 and 28, each with Geneva 9 hidden and New York index 1 in its font codes | Excel refused version 1 and opened the rest; versions 2 and 3 and those with bit 2 set kept the hidden fonts, the others converted the codes (`Chart Version` samples, spec §16.2) |
| Nov 2026 | 1.00 | Eight library line charts of version 4 (bit 3 clear), each with 16 series giving one format class every sub-code; then charts with formats `0`, `$#,##0`, `0.00%` and `0.00E+00` captured with point labels; the reader's mapping decompiled | Excel derives the format from the class, and from the sub-code only to choose 0 or 2 decimals (spec §16.9 table; `Format Class` samples). The value axis's labels take the first series' values format and point labels their series', where the renderer had used General; once they do, three of the four windows match, and the currency labels stand 2 pixels right (`Draw Labels Format` samples, [Display](Display.md#open-questions)) |
| Nov 2026 | 1.00 | Library sheets claiming 0, 17, 19 and 21 built-in number formats, with two user formats and cells in every index around them, then single cells and pairs at indices past the list (21, 22, 23, 30, 40, 63), each opened, drawn and saved | Open renumbers as spec §7 now says: built-in indices it has stay, those it lacks become General, user formats move to follow its 19 (`Format Count 17`, `Format Count 21`). An index past the list is kept and its number drawn blank (`Format Missing`, `Format Missing 63`), which the renderer now does; some sheets with two such cells, and the 0- and 17-count sheets whose cells renumbered past the list, crash Excel with system error 10 ([Excel bugs](ExcelBugs.md)). The library resolves formats through `GetOpenedFormatIndex` |
| Nov 2026 | 1.00, 1.01, 1.03 | A sheet with system code 1, one with code 0, and one with a 3-byte extra header and a section table left two bytes short, with alerts on (`pack --alerts`) | 1.01 and 1.03 warn about code 1 (alert 0x106, "All predefined output formats for this foreign file will be converted"); Excel 1.00 does not, and saves no extra header, while the later releases save code 0 (`System Code 1` samples). Driver's `ERROR(FALSE)` had hidden the alert from every earlier run. All three open the 3-byte header and save it as the 1-byte one, ignoring the out-of-step table; the library, which read the windows from the table, now falls back to the end of the cell data (spec §5, `Extra Header Long`) |
| Nov 2026 | 1.00 | Nine library charts with the drawing no capture had shown: minor ticks inside, outside and across, medium and thick series lines, axes and column borders, legends with a border, background, thick border and shadow, and data labels on stacked columns and lines; the tick, pen, legend and column-label code (`3a.00`–`3a.06`, `38.00`–`38.06`, `57.04`, `39.01`) decompiled | All nine match pixel for pixel once the renderer draws minor ticks (a 100th of the plot area's smaller side, at every minor unit), lines and frames with the weight's pen, stacked lines at their running totals, and stacked columns' labels centred on their part; the layout adds a legend's shadow to the room it takes (Draw Minor Ticks and the others; [Display](Display.md#drawing-a-chart)) |
| Nov 2026 | 1.00 | Six more library charts: thick and medium gridlines, drop lines and hi-lo lines, and labels on stacked bars and on a one-series stacked column; the gridline clip (`3a.08`, `3a.0c`, `3a.0f`) decompiled | Gridlines, drop and hi-lo lines take their weight's pen; gridlines are clipped to the plot area widened by half the pen and skip the one on the other axis's line. All six match pixel for pixel once drop lines are clipped as `3c.06` clips them, 4 pixels wider left and right only, and stacked bars' labels stand over the middle of their part on the bar's upper edge (`39.01`, `39.04`) ([Display](Display.md#drawing-a-chart)) |
| Nov 2026 | 1.00 | The currency value labels of `Draw Labels Format Currency` again, the last chart window that differed | They match once a label's box takes its whole text, trailing spaces included, and the text is centred in it by its width without them: `$4 ` stands half a space right of `($3)`. All 104 chart windows now match ([Display](Display.md#drawing-a-chart)) |
| Nov 2026 | 1.00 | Library charts whose chart area has a medium border, a shadow, and a thick border with a shadow | Excel's layout takes the border's weight and two pixels off each side and the shadow off the right and bottom, as the library had inferred; on screen the automatic title stands below the border, which the renderer now does. All three match (`Draw Chart Area Border` and the others; [Display](Display.md#laying-out-a-chart)) |
| Nov 2026 | 1.00 | Seven sheets split by dragging their split boxes (`run --drag`): across, down, both ways, with a selection, with the panes scrolled apart, in Geneva 12 and without headings, each saved and captured | Excel saves the split two pixels before where the button was let go and starts the second panes at the row or column the split cuts through. Offsets 13 and 15 differ when a column is cut off: the byte is the last column shown and the word the last shown whole. The pattern phases are per pane, upper left to lower right, the lower right the sum of the two between; why scrolling 6,396 rows down adds 7 is unknown. `ExcelRenderer` now draws the panes, the split bars and split scroll bars, and all seven match pixel for pixel (spec §13, [Display](Display.md); the `Render Split` samples) |
| Nov 2026 | 1.00 | General numbers in columns 6 to 136 pixels wide (eight sheets), and 24 sheets of random values, number formats, alignments, styles and column widths from fixed seeds, each window captured; each differing cell matched against candidate texts drawn by `ExcelRenderer` | General's width is right, but a bold TRUE, FALSE or error leaves the bold digit width behind for the rest of the redraw (Excel bugs). Also: fills repeat (run − 2) ÷ the text's width, not − 3; text runs over hidden columns even when they hold a value; a heading letter wider than its column starts at its left edge; and a tiny negative number with room for no digits shows `0`. All eight width sheets and 19 of the random ones now match pixel for pixel; the other five differ only in `*` fills, an open question ([Display](Display.md); the `Render General` and `Render Random` samples) |
| Nov 2026 | 1.00 | Sheets with manual page breaks (SET.PAGE.BREAK), one and two each way, without gridlines and in Geneva 12; then the same kind of sheet printed with the Print dialog's Preview box ticked (`--click Preview`, `--capture-modal`) | Excel draws each break over its gridline in a pattern black but for one pixel in eight, with or without gridlines, and `ExcelRenderer` now matches all four windows ([Display](Display.md); the `Render Page Break` samples). Print Preview works under MAME once the boot disk has the `Imagewriter` driver: a "Preview: Page 1" window with the page drawn small, its header and footer, and Next and Cancel buttons. Nothing draws it yet |
| Nov 2026 | 1.00 | The System's scroll bar control (`CDEF` 1 on Excel 1.00's Data disk) disassembled | The thumb's position is (value − minimum) × travel ÷ (maximum − minimum), rounded up only past half, with the travel the bar's length less three times its width: the rule `ExcelRenderer` already followed, so the vertical thumb is no longer inferred ([Display](Display.md)) |
| Nov 2026 | 1.00 | The five random sheets with `*` fills, against `19.08`'s drawing code | A value with a fill is drawn in two parts, up to the end of the fill from the left of the room and the rest against its right, whatever the alignment; Excel clears only under a cell's text, not its whole clip. All 24 random sheets now match pixel for pixel ([Display](Display.md)) |
| Nov 2026 | 1.03 | Every 1.00 `Draw` chart opened, saved and captured in Excel 1.03 under System 3.2 (`run --excel 1.03`); 1.03's code read for its font descriptors | 1.03 titles a chart automatically in Geneva 10, the default font it reads from its resources, where 1.00 uses Geneva 9, and its windows have a zoom box. With both, 103 of 106 windows match `ChartRenderer` pixel for pixel; the `Font Codes` charts' New York 12 labels sit a pixel off ([Display](Display.md); the `… 1.03` samples, `charts-1.03.txt`) |
| Nov 2026 | 1.5 | The same charts in Excel 1.5 (`pack --excel 1.5`, `run --excel 1.5`), under System 3.2 from Excel 1.04's disk, the ones that differed captured again nine to a disk | 1.5's saves left byte 4 of the header 0 (the count is a word there), so the renderer drew every category chart with one category; it now counts the series' points when byte 4 is 0. 1.5 also starts automatic patterns at black with drop lines. With 27 windows to a disk a few captures caught the wrong window or one cut short; nine to a disk they did not. 88 of 105 windows match; the rest are a pixel or so off, listed in [Display](Display.md)'s open questions (the `… 1.5` samples, `charts-1.5.txt`) |
| Nov 2026 | 1.03, 1.5 | The `Font Codes` charts' labels against System 3.2's fonts | System 3.2 has no New York, so its New York labels are drawn in Geneva, which the Font Manager substitutes; `MacFontSet` now does too, and all 106 1.03 windows and 91 of 105 1.5 windows match ([Display](Display.md)) |
| Nov 2026 | 1.5 | 1.5's `33.0a` against 1.00's, on the 1.5 chart windows still differing | 1.5 erases behind text an eighth of the font's line height further right; 100 of 105 windows now match. Five with labels in the System font at size 0 erase a pixel less than that ([Display](Display.md) open questions) |
| Nov 2026 | 1.00, 1.5 | A column chart of 1, −2, 3 with data labels (Geneva 9) and its axes' font Chicago 12 or size 0, Geneva 9, 12, 18 and 24 or size 0, Monaco 24 or size 0, in Excel 1.00 and 1.5 (`newchart --labels values --axis-font`) | 1.5 erases a pixel past every tick label's text whatever the font (the category labels lie over the column that runs down), where `33.0a`'s eighth of the line height would give 1 to 4: `33.1d` clips the text's drawing to its box (`31.06`), a pixel wider than the text, which settles the five 1.5 windows left. Monaco labels showed that Excel aligns a line by its words' widths (`33.21`): a negative label in scaled Monaco stands a pixel right. All 105 1.5 `Draw` windows now match, and all 10 new windows (`Draw Labels Font …`) once `39.04` showed Excel halving each column edge before adding them for a label's middle, which moved the Geneva 18 chart's tallest column's label a pixel |
| Nov 2026 | 1.00, 1.03, 1.5 | Every captured chart window drawn again with the chart area's foot at the bottom margin (what is left less the top margin) instead of the top margin | 39 windows differ, the 12 `Draw Geneva 9 Window` charts among them, so a drawing's odd spare twip lies above the chart area; every chart sample's margins are half what the chart area leaves, rounded down ([Display](Display.md)) |
| Nov 2026 | 1.01, 1.04, 1.06 | The 151 originals of the `… 1.03` samples re-saved in the French 1.01, 1.04 and 1.06 (`pack --excel … --no-probe`, six 800K disks each), compared with 1.03's and 1.00's saves; three 1.01 charts captured | 1.04 saves what 1.03 does but for its embedded code and bytes left over from memory, and 1.06 what 1.04 does; the French 1.01 saves what 1.00 did, plus its five names. The chart-set header's last word is a byte from memory and `0x11`, not `0x0011` (spec §16.6). 1.01 lays out vertical text a W wide (`33.1e`, `33.1b`), not from 1.03 as thought, and shows its own currency format, `#,##0 $` (its `FRMT` 256, spec §7), which the library now has (`ExcelVersion.Excel101`); all 444 saves lay out as saved and the three windows match. Two 1.04 saves lost a sector (`Print Titles`, `Print Zoom`) and were run again. Saves sharing their first 25 characters (`Draw Excel Pie Percentages` and `… 4`) overwrite each other and were left out |
| Nov 2026 | 1.00, 1.01, 1.03, 1.04, 1.06, 1.5 | A column chart with a centred vertical value-axis title in Geneva 24 and one in Geneva 12 (library charts, `Draw Vertical Title Geneva 24` and `12`) in every release, and six 1.00 samples in 1.04 and 1.06, all captured | All 26 windows match. Drawn with an M column where Excel used a W, or the reverse, the title windows differ by 104 to 416 pixels, so the W from 1.01 on (`33.1e`, `33.1b`) now has screens behind it as well as the saved layouts. 1.04 and 1.06 draw as 1.03 (`charts-1.04.txt`, `charts-1.06.txt`) |
| Nov 2026 | 1.03, 1.5 | Every plain chart sample 1.03 and 1.5 saved, laid out with their release and System 3.2's fonts; 1.5's legend layout (`5e.04`) against 1.00's `57.04` | All lay out as saved but those with fractional value labels in font 1 at size 10, a pixel short. 1.5 gives a legend at the side 120 twips more, and `PROFIT CHART` takes `BREAKEVEN`'s user format `0.0%` for its labels (`NumberFormatSource`) ([Display](Display.md)) |
| Nov 2026 | 1.03, 1.5 | Nine `Render` sheets and nine scrolled ones opened, saved and captured in each release (Expenses captured again alone in 1.5 after two saves came back with a zeroed sector); 1.03's `17.0e` and 1.5's `18.0c` and `18.01` read | Both releases' windows have a zoom box; 1.03 no longer carries the bold digit width over (`17.0e` restores it on every path); 1.5's scroll bars run to the last row and column in use, at least row 19 and column 7, with the top row and left column as the values. All 36 windows match ([Display](Display.md); the `… 1.03` and `… 1.5` `Render` samples, `sheets-1.03.txt`, `sheets-1.5.txt`) |
| Nov 2026 | 1.00, 1.03 | The charts that laid out a pixel off in 1.03, narrowed down: 18 library charts in fonts 1, 3 and 4 at sizes 9 to 12, six value formats, four tick types, `Draw Arrow` without its texts, its series name, its category labels, and rebuilt fresh, each in 1.00 and 1.03; then 1.00's chart and text procedures diffed against 1.03's | The pixel is vertical text: 1.03 measures and draws its columns a W wide where 1.00 used an M (`31.1e`, `31.1b`), and `Draw Arrow` has a vertical value-axis title. A scatter chart's X labels take the categories' format, not the values' (`37.3d`), and a user format without its source sheet is General. Every 1.03 and 1.5 chart sample now lays out as saved ([Display](Display.md)) |
| Nov 2026 | 1.00 | 17 sheets printed with Preview (`--click Preview`, `--capture-modal` page by page, `--memory`): values, styles, alignments and borders, header and footer codes, margins that are not whole dots, gridlines or headings alone, several pages, manual breaks with hidden and wide columns, three-digit rows, text running on, formulas shown, Geneva 12 and 14 and Monaco 9; 27 pages captured, each page's picture cut out of the Mac's memory | Excel records each page as a QuickDraw picture in the printer's dots and draws it shrunk to a third; `ExcelPrintPreview` records the same pictures byte for byte and draws all 27 windows pixel for pixel. Along the way: the Font Manager draws a size with no bitmap from twice it, half it, the next larger or the next smaller size, in that order; margins round to the nearest dot, halves to even; text running on widens the printed columns; long text is recorded in pieces of 48 characters by the System's StdText patch ([Display](Display.md); the `Print` samples) |
| Nov 2026 | 1.00 | Print areas of one and two ranges (SET.PRINT.AREA), title rows, title columns and both (SET.PRINT.TITLES), a print area with titles, and the preview's page clicked to see it full size; 12 pages captured, each with its picture | A print area prints each range in turn; titles print as the panes of a split window without bars, taking rows and width from each page, and the page's own rows still start at row 1; a click on the paper shows it full size with the clicked spot under the pointer and no buttons. `ExcelPrintPreview` now does both, matching all 12 pictures byte for byte and windows pixel for pixel. A first capture of a long page caught Excel still drawing, so the script now waits for the screen to settle ([Display](Display.md); the `Print Area`, `Print Title` and `Print Zoom` samples) |
| Nov 2026 | 1.00 | One sheet printed with each of the ImageWriter's papers and options picked in Page Setup (`--click "US Legal"` and so on): US Legal, A4 Letter, International Fanfold, Computer Paper, Wide, Tall Adjusted, 50 percent, US Legal Wide and No breaks between pages; page 1 of each captured with its picture | Each gives a print record of its own (table in [Display](Display.md)); every picture matched the library's byte for byte at once, and the windows once the preview's patterns were lined up with the window's local coordinates rather than the screen, which US Letter had hidden. US Legal previews at a third of the scale, the rest at 3. No disk has a TTY driver, so a TTY printer's pages stay open (`Print Legal`, `Print A4`, `Print Landscape` and the other paper samples) |
| Nov 2026 | 1.03, 1.5 | The 25 Print samples, and a new one of borders shared and in runs (`Print Borders`, also in 1.00), printed with Preview in Excel 1.03 and 1.5 under System 3.2; 41 pages captured in each with their pictures | 1.03 records and draws every page as 1.00 does. 1.5 does too, but for its borders, which it gathers into lines and draws a line at a time, verticals first (read from `09.05` in 1.5), and its window's four buttons, Next, Previous, Cancel and Print (`58.26` in 1.5). Geneva 14 comes out differently in both because System 3.2 has no Geneva 14. `ExcelPrintPreviewOptions.Version` now draws each release's; all pages but Geneva 14 match byte for byte and pixel for pixel ([Display](Display.md); the `Print … 1.03` and `Print … 1.5` samples) |
| Nov 2026 | 1.00 | 877 formulas of the math functions and powers over wide ranges of arguments, with a fixed seed (`tests/Data/calc-math-1.00.txt`), in nine worksheets marked for recalculation, opened and saved | Excel's results and `ExcelCalculator`'s agree bit for bit in all 877, after porting `SQRT`, `LN`, `EXP`, the trigonometric functions and the power operator from Excel's code (docs/Calculation.md); the sheets as built, before Excel saved them, agree in 5 (`Calc Math 01`–`09`) |
| Nov 2026 | 1.00, 1.03 | 694 formulas of DATE, TIME and the date parts in and out of range (`tests/Data/calc-dates-1.00.txt`), and twelve intersections in 1.00 and 1.03 (`calc-intersections.txt`) | All agree with `ExcelCalculator` bit for bit once its rules followed Excel's: the interpreter's number-to-integer conversion drops the sign and keeps a signed 16-bit word, `TIME` holds its parts at 32767, and a memory area is taken from its stored areas (`Recalculated`'s =A1 B1 is #VALUE!, a typed one #NULL!). One sheet lost a sector and was run again (`Calc Dates 01`–`07`, `Calc Intersections`, `Calc Intersections 1.03`) |
| Nov 2026 | 1.00 | 75 number constants of 14 to 20 significant digits, long fractions and exponents, and 8 VALUEs of number text, typed in (`tests/Data/typed-numbers.txt`) | Excel keeps 14 significant digits and drops the rest without rounding, then takes the nearest double to them; the library's parser had read every digit, giving a different double for about 60. The parser and `VALUE` now read number text as Excel does, and all 83 agree bit for bit (`Typed Numbers`) |
| Nov 2026 | 1.00 | 306 formulas of RATE, IRR and MIRR from a fixed seed and at their edges, over arrays and over ranges holding text, a blank, TRUE and an error (`tests/Data/calc-finance-1.00.txt`), in four worksheets marked for recalculation | All agree with `ExcelCalculator` bit for bit once its rules followed `4a.02`: IRR searches on NPV's sum before its last division, which gives a different path and #NUM! where a search on NPV would find a rate, any error among IRR's values is #VALUE!, and Excel's negation never makes −0 (`RATE(10,-100,1000,0,0,0)` is +0). A search on NPV itself differed from Excel in 86 of them (`Calc Finance 01`–`04`) |
| Nov 2026 | 1.00 | 231 formulas of the seven database functions over a database of text, numbers, logical values, an error, blanks and formula results, under 87 criteria ranges of every kind; then 145 more for constants after an operator, computed criteria over areas and outside the database, and accented text; then 14 for header formulas, a computed criterion on the next record, and dates and times (the `value` setup line for constant cells) | All agree with `ExcelCalculator` bit for bit but two, Excel's own bug with a header formula still holding its old result ([Excel bugs](ExcelBugs.md)): wildcards only with no operator, `=` or `<>`; text read as a typed entry after the operator; relative rows in the database's columns moved by the record's distance from the first ([Calculation](Calculation.md); `Database 01`–`04`, `Database Headers`) |
| Nov 2026 | 1.00 | 160 array and normal formulas over ranges of every shape with operators, IF, ROW and COLUMN, aggregates and the five array functions; then 46 more for left-out and mixed arguments, unions and IF over arrays (`{=F} 3x2` in a list covers several columns); then IF array formulas with and without recalculation | All 281 cells agree with `ExcelCalculator` bit for bit: each cell takes its element by the stored token classes, a dimension of one repeats and past the end is #N/A, and the regressions follow `41.00`. Recalculating an array formula whose IF condition is a range rewrites the skips after its branches to flags `00` in place (spec §15.2) ([Calculation](Calculation.md); `Array Formulas`, `Array Formulas 2`) |
| Nov 2026 | 1.00 | Four tables made by the TABLE command (`FILE.commands`: SELECT, then TABLE with `!` references): a column input with formulas, a constant and an error formula over a number, text, a blank, TRUE and an error; a row input; both; and an input cell holding a formula | All 59 table cells agree with `ExcelCalculator`: each is its formula worked out with the input cells holding the table's values, everything depending on them following; an empty formula cell gives 0 (`Tables`) |
| Nov 2026 | 1.00 | 34 RAND calls and three NOW formulas in each of two sheets opened one after the other | RAND is the ROM's `Random` from seed 1, its word unsigned over 65,536, and the second sheet carries on at the 35th number; all 66 agree bit for bit. NOW is whole seconds, and a clock set to that second gives Excel's double (`Rand Now 1`, `Rand Now 2`) |
| Nov 2026 | 1.00, 1.03, 1.5 | Twelve function macros on a macro sheet kept open (`--keep-open`), called 28 ways from a worksheet: ARGUMENT with types, missing and extra arguments, RESULT, RETURN, GOTO, blank cells, no RETURN, nesting, and a macro reading another's cell | All 28 agree with `ExcelCalculator` in each release. Excel 1.00 gave #REF! until the link named the sheet with its volume (`Test:FM saved`), and 1.5 gave #NAME? for some names until the link's name list was sorted (spec §10). A macro's cells and names keep their values between calls (`Function Macros`, `FM saved`) |
| Nov 2026 | 1.00 | Function macros using OFFSET, ABSREF, RELREF, DEREF, SET.VALUE, CALLER, GET.FORMULA, GET.NAME and HALT, reference arguments and RETURN of references with and without RESULT(8), called 30 and 27 ways (the second run moved the macros out of columns A and B, which the sheet builder's headings overwrite) | All agree with `ExcelCalculator`: a returned range is read in the macro sheet as a value and on the calling sheet when taken whole under RESULT(8); SET.VALUE's values last between calls; HALT gives #N/A ([Calculation](Calculation.md); `Macro Functions`, `Macro References`) |
| Nov 2026 | 1.00 | A 41-step command macro run with `RUN` on a worksheet: SELECT, FORMULA with R1C1 and A1 text and typed values, ACTIVE.CELL and SELECTION, a GOTO loop, a nested macro, DEFINE.NAME with a reference and with text, CLEAR(3), DELETE.NAME, CALCULATE.NOW | `ExcelMacroRunner` leaves the sheet as Excel saved it, every cell and name: FORMULA fills only the active cell, refuses A1 text, reads typed dates with the m/d/yy format; DELETE.NAME leaves the name undefined (`Command Macros`, `CM saved`) |
| Nov 2026 | 1.00 | Two command macros run with `RUN`: FILL.DOWN, FILL.RIGHT, COPY and PASTE (once and tiled, and up off the sheet), CUT and PASTE, FORMAT.NUMBER with a built-in and a new format, STYLE, ALIGNMENT, CLEAR(1) and (2); INSERT and EDIT.DELETE of a row, a column and cells shifted down and left, with formulas and a name referring to them | `ExcelMacroRunner` leaves both sheets as Excel saved them: relative references move with copies, a reference copied off the sheet is #REF!, references follow cut cells, areas grow and shrink with inserted and deleted cells and are #REF! when all are deleted, and an area reaching outside shifted cells stays (`Editing Commands`, `EM saved`) |
| Nov 2026 | 1.00 | A command macro run on a worksheet linking to three open sheets, with Driver and `Worksheet1` open: DOCUMENTS, WINDOWS, LINKS of it, of sheets with none and of one not open; SET.NAME with a number, a range, text, a reference to the worksheet, a worked-out value and none, and inside a function macro; each result written into the worksheet with FORMULA | `ExcelMacroRunner` writes the same: DOCUMENTS in name order, WINDOWS front to back, LINKS in the table's order or #N/A, SET.NAME defining absolute references, external references and values and deleting a name left without one. FORMULA of an error leaves the cell alone, and GET.NAME of a deleted name is an error (`Macro Info`, `IM saved`) |
| Nov 2026 | 1.5 | Two command macros run on a worksheet: FOR up, down, by halves, nested, skipped and with its counter changed by SET.NAME, WHILE, BREAK, and REFTEXT, TEXTREF, INDIRECT and GET.DEF in both reference styles and on another document; results written with FORMULA and stored with SET.VALUE, the macro sheet saving itself | `ExcelMacroRunner` gives the same, from FOR's counter being a name on the macro sheet (saved as an integer or a double as it was worked out, spec §11) to INDIRECT giving a value. WAIT(0) never returned. SET.NAME of a running counter ended its loop at NEXT but left the name #N/A, an open question (`Macro Loops`, `LM saved`) |
| Nov 2026 | 1.5 | GET.CELL types 1–30 on a formatted, a text and a plain cell, an empty cell and columns 76, 78, 150, 0 and 4 pixels wide; GET.DOCUMENT 1–30 of the worksheet and the macro sheet; GET.WINDOW and GET.WORKSPACE 1–30; all stored with SET.VALUE and the macro sheet saving itself | GET.CELL has 23 types, GET.DOCUMENT 26, GET.WINDOW and GET.WORKSPACE 19; the runner gives the same for every type the document can answer. A column's width is its characters rounded, an empty cell's type is 256. Excel saved three cells of the running macro empty, their records left in the cell data, which the library now writes back as read (spec §12; `Macro Get`, `GM saved`) |
| Nov 2026 | 1.5 | ISERR, ISTEXT, ISNUMBER, ISBLANK, ISLOGICAL and ISNONTEXT over a number, text, empty text, TRUE, #N/A, #REF!, cells of each kind, an empty cell and a range, recalculated on opening | The five but ISERR take a reference and look at its first cell; the calculator gives all 84 bit for bit (`IS Functions`) |
| Nov 2026 | 1.00 | 30 text comparisons with accented letters, ligatures, ß and ı, SEARCH and MATCH, recalculated on opening | Text compares as names do, ignoring case and accents, Æ as AE, ß and ı as themselves; SEARCH finds `é` in `cafe`, which the calculator now does too (`Text Accents`) |
| Nov 2026 | 1.5 | Excel 1.5's 37 new worksheet functions over their edges, recalculated on opening (`Functions 1.5 Text`, `Info`, `Math`, `Stats`, `Edges`), with formats and alignments for CELL set by the library; matrix formulas typed into Excel (`Matrices Typed 1.5`); the matrix, depreciation and loan code decompiled (`4b.00`–`4b.02`, `2f.17`–`2f.1c` in 1.5) | All but one of their 342 formulas bit for bit, the other Excel's PPMT bug (it takes an earlier payment). Excel compiles an array-only argument (MDETERM's) in array class, which the library now does; a zero operand makes a product +0; text past 255 characters is cut short; typed times stop at 23:59:59 and dates at 6 February 2040, and `12 AM` and `Jan 2, 1984` are read. Excel saved the Edges sheet's table without the column a CELL formula refers to (spec §18) |
| Nov 2026 | 1.00 | Joins past 255 characters and typed dates and times through VALUE, recalculated on opening | A join is cut at 255 characters, not #VALUE!; typed dates and times follow DATEVALUE's rules in 1.00 too (`Joins and Times`) |
| Nov 2026 | 1.5 | A command macro with 16 INPUTs of every type answered with `--answer`, an ALERT, FOR loops whose counter SET.NAME sets to 1.5, 10 and 2, and MOVE, SIZE and GET.WINDOW 1–19 | INPUT works out formula answers, keeps text where the type takes it, reads the rest as typed entries and asks again for an answer the type cannot take; type 0 gives R1C1 text (`RC[4]`, no plus sign). NEXT reads the counter back from its definition (`67.09`); `r` and `r2` read as references, so Excel refuses them as names to set (`15.08`), their FOR starting no loop. GET.WINDOW's place and size follow the saved rectangle (left + 1, top − 17, height + 18), its columns and rows showing are fractions. The runner gives the same (`Macro Open Items`) |
| Nov 2026 | 1.00, 1.5 | Sheets with one formula referring to D20, built with tables grown to cover it: =D20 in a hidden column, ROW, ISREF, AREAS, COLUMNS, INDEX, CELL, and D20 beside NOW and ROWS | Excel keeps the table for the plain ones and shrinks it for every volatile formula, whose references Open never sees; the library now does the same (spec §6.1; the `Grow` samples) |
| Nov 2026 | 1.5 | Three windows split by SPLIT across and down, across, and down, each running a macro whose array formulas take GET.WINDOW 13 to 16, one value for each pane, with 17 to 19 | The panes come upper left, upper right (or lower left), lower left, lower right; a pane ends at the split and the next starts 4 pixels past it. The runner gives every pane's value (`Split Windows`) |
| Nov 2026 | 1.00 | Five command macros run with `RUN` (`Format Commands`): COLUMN.WIDTH, BORDER, CELL.PROTECTION, DELETE.FORMAT, PASTE.SPECIAL (values, values added, formulas, formats, and a third argument), CANCEL.COPY, FORMULA.FILL, DATA.SERIES, CREATE.NAMES, SET.DATABASE, SET.CRITERIA; FORMULA.ARRAY, DISPLAY, PROTECT.DOCUMENT; seven column widths then FONT twice; PRECISION, CALCULATION and A1.R1C1. FONT alone on new sheets in ten more fonts and sizes, nine of them scaled (`Fonts`) | `ExcelMacroRunner` leaves every sheet as Excel saved it, and `ExcelSheetState.SetStandardFont` caches each font's metrics and rescales the widths byte for byte. The packed metric at 0x250 is the widest character × 255 + half the ascent, with the widest character QuickDraw's `widMax` in bold italic (Monaco 18, doubled from Monaco 9, settles that bold's pixel is scaled with it); every sample's cached metrics agree but Expenses'. The row height has a floor of 8 on the Mac Plus, which Geneva 5 reaches. PASTE.SPECIAL's third argument does nothing on a worksheet in 1.00 or 1.5. CALCULATION, PRECISION and A1.R1C1 are Excel's own: a document opened later saves them |
| Nov 2026 | 1.00 | SORT of D1:H14 by a key over numbers, text, TRUE, FALSE, errors, formulas of each and a blank, ascending and descending, by two keys, and of D1:H3's columns, with formulas referring to their own row, the next row and absolutely (`Sort Commands`); DATA.FIND, .NEXT and .PREV from D1 and from a matching record, each step's result and active cell written into the sheet; EXTRACT and DATA.DELETE (`Database Commands`) | `ExcelMacroRunner` leaves every sheet, its names and the selection as Excel did. SORT orders as `2a.01` compares (numbers, text, FALSE, TRUE, errors, blanks last in both orders, ties keeping their order) and moves cells as a copy moves their relative references; references from outside the range stay. DATA.FIND starts below the active cell's row and selects the record across the database; NEXT and PREV give FALSE past the ends. FORMULA enters `#N/A` as the error value |
| Nov 2026 | 1.00 | FORMULA.FIND, .NEXT and .PREV every way (formulas and values, whole and part, wildcards, rows and columns, next and previous, in a selection, hidden columns, empty text); SORT of whole rows and of whole columns with widths; DATA.FIND from outside the database and NEXT out of find mode; EXTRACT of formulas onto filled cells and of unique records; DATA.FIND and DATA.DELETE with a computed criterion; PASTE.SPECIAL's operations on text, blanks and formulas; date series by days, weekdays, months and years; searches that find nothing (`Edge Commands`). TABLE checked against `Tables` | `ExcelMacroRunner` leaves every sheet, its names, widths and selection as Excel did, and builds `Tables`' four table records but for the bytes left over from memory. FORMULA.FIND matches as the criteria do (`4c.1f`), formulas as A1 text and values as displayed, skipping hidden columns for values. EXTRACT empties the cells below its names even with no match. `Tables`, saved straight after TABLE, keeps its tables' list pointers, which the spec had as always 0 and `FF FF` |
| Nov 2026 | 1.00 | The cases the edge run left open (`Open Commands`): DATA.FIND.PREV from outside the database; PASTE.SPECIAL operations with a blank copied cell, onto a formula, TRUE and an error, and of everything over formatted cells; date series from a time, by 1.5 months, back by months and weekdays, by 0 years, from a Saturday; FORMULA.FIND in a selection of three ranges; EXTRACT over formatted cells and of `b` and `B`; BORDER on borders and BORDER(); CREATE.NAMES with a corner label and numbers for labels. Then FORMULA of twelve typed dates and times, and ROWS and COLUMNS of unions (`Typed Formats`) | `ExcelMacroRunner` leaves every sheet as Excel did. PREV from outside finds the last match. An operation onto a formula makes one: `=(1+1)+5`; blanks and TRUE or errors landed on stay, and everything takes the copied formats. Date series keep the time, truncate step × place for months and years, run a month's end on (back: 12/31/83, 12/1/83), and step weekdays by a weekend rule (Saturday on one is Tuesday). FORMULA.FIND goes range by range. EXTRACT keeps formats and treats `b` and `B` as one. BORDER changes only the edges given. CREATE.NAMES in 1.00 takes only top and left, names the interior after the corner, and skips labels that are not text. A typed date or time gets the format of its form, a date with a time m/d/yy h:mm. ROWS and COLUMNS of several areas are #REF!, and FORMULA of a cell holding an error is not carried out |
| Nov 2026 | 1.00 | The last open cases (`Last Commands`): PASTE.SPECIAL operations with copied TRUE, FALSE, #N/A and `=1>0`; date series by weekdays at 1.5, −0.5, 0.5 and 2.7, months at −1.5 and years at −0.5; BORDER's outline over edges given FALSE; CREATE.NAMES of labels with spaces, digits, hyphens and references; FORMULA.GOTO to a visible cell, a far one, a range, a union, nothing, and on and back; TABLE with one argument after different commands | `ExcelMacroRunner` leaves every sheet, selection and scroll as Excel did. Copied logical values and errors leave targets alone, a copied formula combines. Calendar series move by ⌊place × step⌋ from the first date. Outline wins over FALSE edges. Spaces in labels become underscores and labels that are not names are skipped. FORMULA.GOTO scrolls only as far as it must, the pattern phase moving by the pixels scrolled right less those down. TABLE(!Y7) made no table first, and took W479 after another TABLE: its second input is leftover stack |
| Nov 2026 | 1.00 | CREATE.NAMES of labels with é, É, ï, Ü, ß, Â, Œ and ñ; FORMULA.GOTO given a name as text, R1C1 text, A1 text, an unknown name and relative R1C1 text, a reference on another document, and three targets in a split window (`Goto Commands`, macros in `tests/Data/goto-commands.txt`) | Accented letters make names (`Café`, `Élan`, `naïve`, `Œuvre`, `Ünit`, `Señor_Pay`), while `ß` and `Â` labels name nothing, as spec §11's name characters say. FORMULA.GOTO reads text as a name or R1C1 text (`"Rng"` and `"R100C26"` go to Z100, `"R[5]C[3]"` from A1 to D6); A1 text and an unknown name are errors, changing nothing. A reference on another document activates it and goes there as on the active one. In a split window the upper-left pane scrolls (Z100: top row 93, left column Y). `ExcelMacroRunner` does not carry these out yet |

The files Excel saved in these experiments are samples in `tests/Samples` (named for what they show, such as
`Errors`, `Column Widths` and `Pie Exploded`), and `tests/ExperimentTests.cs` checks what each one showed. Every
sample is also read, written back byte for byte and, for formulas, recompiled by the unit tests.

Bugs and quirks of Excel found this way are in [Excel bugs and quirks](ExcelBugs.md).
