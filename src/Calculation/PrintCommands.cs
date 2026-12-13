namespace MacExcelReader;

/// <summary>
/// The print commands (docs/Calculation.md, "Print commands"; `Print Commands`): manual page breaks, the print area and
/// titles, and Page Setup.
/// </summary>
internal sealed partial class CommandSession
{
    /// <summary>
    /// SET.PAGE.BREAK() (50.00 in 1.00): a manual page break above the active cell and one left of it, kept in order
    /// and once each; none above row 1 or left of column A (`Print Commands` PB01–PB09).
    /// </summary>
    private Operand SetPageBreak(ExcelCalculator? active)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        var (document, cell) = (active.Document, Runner.ActiveCell);
        if (cell.Row > 0)
        {
            AddBreak(document.RowPageBreaks, (ushort)(cell.Row - 1));
        }

        if (cell.Column > 0)
        {
            AddBreak(document.ColumnPageBreaks, (byte)(cell.Column - 1));
        }

        Runner.Changed.Add(document);
        return Operand.Of(true);

        static void AddBreak<T>(List<T> breaks, T before)
        {
            int at = breaks.BinarySearch(before);
            if (at < 0)
            {
                breaks.Insert(~at, before);
            }
        }
    }

    /// <summary>
    /// REMOVE.PAGE.BREAK() (50.01 in 1.00): removes the manual page breaks above and left of the active cell; #VALUE!
    /// when there is neither (`Print Commands` PB10–PB13).
    /// </summary>
    private Operand RemovePageBreak(ExcelCalculator? active)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        var (document, cell) = (active.Document, Runner.ActiveCell);
        int row = cell.Row > 0 ? document.RowPageBreaks.BinarySearch((ushort)(cell.Row - 1)) : -1;
        int column = cell.Column > 0 ? document.ColumnPageBreaks.BinarySearch((byte)(cell.Column - 1)) : -1;
        if (row < 0 && column < 0)
        {
            return Operand.Of(ExcelError.Value);
        }

        if (row >= 0)
        {
            document.RowPageBreaks.RemoveAt(row);
        }

        if (column >= 0)
        {
            document.ColumnPageBreaks.RemoveAt(column);
        }

        Runner.Changed.Add(document);
        return Operand.Of(true);
    }

    /// <summary>
    /// Moves the manual page breaks with the whole rows or columns inserted or deleted (50.06, 50.07 in 1.00): a break
    /// goes with the row or column after it, and goes when that one is deleted. Moving cells, whole rows included, and
    /// shifting part of a row or column move none (`Print Commands` PB14–PB27).
    /// </summary>
    private static void ShiftPageBreaks(ExcelDocument document, bool rows, int at, int count)
    {
        if (rows)
        {
            Shift(document.RowPageBreaks, at, count, ExcelCellGrid.MaxRows, value => value, value => (ushort)value);
        }
        else
        {
            Shift(document.ColumnPageBreaks, at, count, ExcelCellGrid.MaxColumns, value => value, value => (byte)value);
        }

        static void Shift<T>(List<T> breaks, int at, int count, int limit, Func<T, int> read, Func<int, T> write)
        {
            int kept = 0;
            for (int i = 0; i < breaks.Count; i++)
            {
                // The break's row or column: the one after it.
                int after = read(breaks[i]) + 1;
                if (after >= at)
                {
                    if (count < 0 && after < at - count)
                    {
                        continue;
                    }

                    after += count;
                    if (after >= limit)
                    {
                        continue;
                    }
                }

                breaks[kept++] = write(after - 1);
            }

            breaks.RemoveRange(kept, breaks.Count - kept);
        }
    }

    /// <summary>
    /// SET.PRINT.AREA() (51.35 in 1.00): defines <c>Print_Area</c> as the selection, every range of it (`Print Commands`
    /// PA01–PA05).
    /// </summary>
    private Operand SetPrintArea(ExcelCalculator? active)
        => active is null ? Operand.Missing : DefinePrintName(active, Runner.Language.PrintAreaName, Runner.Selection);

    /// <summary>
    /// SET.PRINT.TITLES() (51.36 in 1.00): defines <c>Print_Titles</c> as the selection when it can be print titles,
    /// whole rows, whole columns or one of each; #VALUE! otherwise (`Print Commands` PT01–PT08).
    /// </summary>
    private Operand SetPrintTitles(ExcelCalculator? active)
    {
        if (active is null)
        {
            return Operand.Missing;
        }

        return PrintNames.AreTitles(Runner.Selection) ? DefinePrintName(active, Runner.Language.PrintTitlesName, Runner.Selection) : Operand.Of(ExcelError.Value);
    }

    private Operand DefinePrintName(ExcelCalculator active, string nameText, IReadOnlyList<ExcelRange> ranges)
    {
        var document = active.Document;
        var name = FindName(document, nameText);
        if (name is null)
        {
            name = new ExcelDefinedName(nameText);
            document.Names.Add(name);
        }

        var text = new System.Text.StringBuilder("=");
        for (int i = 0; i < ranges.Count; i++)
        {
            var range = ranges[i];
            text.Append(i == 0 ? "" : ",").Append(Absolute(new CellArea(range.FirstRow, range.LastRow, range.FirstColumn, range.LastColumn)));
        }

        name.SetDefinition(text.ToString(), default, document);
        PrintNames.Update(document, Runner.Printer.Type);
        Recalculate(active);
        return Operand.Of(true);
    }

    /// <summary>
    /// PAGE.SETUP(header, footer, left, right, top, bottom, headings, gridlines) (51.04 in 1.00): sets what is given,
    /// starting from Page Setup's defaults on a document with none, and the printable area the margins leave. #VALUE!,
    /// changing nothing, for a margin that is negative or not a number, margins that leave no room, or headings or
    /// gridlines that are not logical. Given gridlines also become the printer message, as the text TRUE or FALSE
    /// (docs/ExcelBugs.md; `Print Commands` PS01–PS37). With a TTY printer chosen it is PAGE.SETUP(header, footer, left,
    /// width, top, length, headings, message), the TTY settings in characters and lines (`TTY Setup`).
    /// </summary>
    private Operand PageSetup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        var (headerArgument, footerArgument, leftArgument, rightArgument, topArgument, bottomArgument, headingsArgument, gridlinesArgument) = arguments;
        if (active is null)
        {
            return Operand.Missing;
        }

        var document = active.Document;
        var current = document.PrintSetup;
        var setup = current is null ? ExcelPrintSetup.CreateDefault() : new ExcelPrintSetup(current.Record.ToArray())
        {
            Header = current.Header,
            Footer = current.Footer,
            PrinterMessage = current.PrinterMessage,
        };

        if (Runner.Printer.Type == ExcelPrinterType.Tty)
        {
            // With a TTY printer, the margins are the TTY left margin, print width, top margin and print length, whole
            // numbers of characters and lines, and the eighth argument is the printer message (51.05).
            var (messageArgument, ttyMessage) = (gridlinesArgument, (string?)null);
            if (!TryText(headerArgument, out string? ttyHeader) || !TryText(footerArgument, out string? ttyFooter)
                || !TryWord(e, leftArgument, (short)setup.TtyLeftMargin, -short.MaxValue, short.MaxValue, out int ttyLeft)
                || !TryWord(e, rightArgument, (short)setup.TtyPrintWidth, -short.MaxValue, short.MaxValue, out int ttyWidth)
                || !TryWord(e, topArgument, (short)setup.TtyTopMargin, -short.MaxValue, short.MaxValue, out int ttyTop)
                || !TryWord(e, bottomArgument, (short)setup.TtyPrintLength, -short.MaxValue, short.MaxValue, out int ttyLength)
                || !TryLogical(headingsArgument, setup.PrintHeadings, out bool ttyHeadings) || !TryText(messageArgument, out ttyMessage)
                || !setup.UpdatePrintableArea())
            {
                return Operand.Of(ExcelError.Value);
            }

            (setup.TtyLeftMargin, setup.TtyPrintWidth, setup.TtyTopMargin, setup.TtyPrintLength) = ((ushort)ttyLeft, (ushort)ttyWidth, (ushort)ttyTop, (ushort)ttyLength);
            setup.PrintHeadings = ttyHeadings;
            if (headerArgument.IsGiven())
            {
                setup.Header = ttyHeader;
            }

            if (footerArgument.IsGiven())
            {
                setup.Footer = ttyFooter;
            }

            if (messageArgument.IsGiven())
            {
                setup.PrinterMessage = ttyMessage;
            }

            document.PrintSetup = setup;
            Runner.Changed.Add(document);
            return Operand.Of(true);
        }

        if (!TryText(headerArgument, out string? header) || !TryText(footerArgument, out string? footer)
            || !TryMargin(leftArgument, setup.LeftMargin, out double left) || !TryMargin(rightArgument, setup.RightMargin, out double right)
            || !TryMargin(topArgument, setup.TopMargin, out double top) || !TryMargin(bottomArgument, setup.BottomMargin, out double bottom)
            || !TryLogical(headingsArgument, setup.PrintHeadings, out bool headings) || !TryLogical(gridlinesArgument, setup.PrintGridlines, out bool gridlines))
        {
            return Operand.Of(ExcelError.Value);
        }

        (setup.LeftMargin, setup.RightMargin, setup.TopMargin, setup.BottomMargin) = (left, right, top, bottom);
        if (!setup.UpdatePrintableArea())
        {
            return Operand.Of(ExcelError.Value);
        }

        if (headerArgument.IsGiven())
        {
            setup.Header = header;
        }

        if (footerArgument.IsGiven())
        {
            setup.Footer = footer;
        }
        (setup.PrintHeadings, setup.PrintGridlines) = (headings, gridlines);
        if (gridlinesArgument.IsGiven())
        {
            setup.PrinterMessage = Runner.Language.BooleanText(gridlines);
        }

        document.PrintSetup = setup;
        Runner.Changed.Add(document);
        return Operand.Of(true);

        // Empty text is no header or footer.
        bool TryText(in Operand argument, out string? text)
        {
            text = null;
            if (!argument.IsGiven())
            {
                return true;
            }

            if (!e.TryText(e.ToValue(argument), out string value, out _))
            {
                return false;
            }

            text = value.Length == 0 ? null : value;
            return true;
        }

        bool TryMargin(in Operand argument, double now, out double margin)
        {
            margin = now;
            return !argument.IsGiven() || e.TryNumber(e.ToValue(argument), out margin, out _) && margin >= 0;
        }

        bool TryLogical(in Operand argument, bool now, out bool value)
        {
            value = now;
            return !argument.IsGiven() || FormulaEvaluator.TryBoolean(e.ToValue(argument), e.Language, out value, out _);
        }
    }

    /// <summary>
    /// PRINTER.SETUP(type, port, baud) (51.03 in 1.00): the printer, 1 Macintosh or 2 TTY, and for a TTY printer its
    /// port, 1 printer or 2 modem, and baud rate, 1 to 6 for 300 to 9600. Each is a number taken as a word, the one chosen
    /// when left out; with a Macintosh printer the port and baud rate are not looked at, though each given must still be
    /// a number. One out of its range is #VALUE! and changes nothing (`Printer Setup`).
    /// </summary>
    private Operand PrinterSetup(FormulaEvaluator e, ReadOnlySpan<Operand> arguments)
    {
        const int Types = 2, Ports = 2, BaudRates = 6;
        var (typeArgument, portArgument, baudArgument) = arguments;
        var current = Runner.Printer;
        if (!TryChoice(typeArgument, (int)current.Type, Types, out int? type)
            | !TryChoice(portArgument, (int)current.Port, Ports, out int? port)
            | !TryChoice(baudArgument, (int)current.BaudRate, BaudRates, out int? baud)
            || type is not { } chosen)
        {
            return Operand.Of(ExcelError.Value);
        }

        if ((ExcelPrinterType)chosen == ExcelPrinterType.Tty)
        {
            if (port is not { } chosenPort || baud is not { } chosenBaud)
            {
                return Operand.Of(ExcelError.Value);
            }

            Runner.Printer = new(ExcelPrinterType.Tty, (ExcelBaudRate)chosenBaud, (ExcelPrinterPort)chosenPort);
        }
        else
        {
            Runner.Printer = current with { Type = ExcelPrinterType.Macintosh };
        }

        return Operand.Of(true);

        // The choice from 0 an argument from 1 to count gives, taken whole; null for a number out of range, and false
        // for an argument that is not a number at all.
        bool TryChoice(in Operand argument, int missing, int count, out int? choice)
        {
            choice = missing;
            if (!argument.IsGiven())
            {
                return true;
            }

            if (!e.TryNumber(e.ToValue(argument), out double number, out _))
            {
                return false;
            }

            int whole = ToWord(number);
            choice = whole >= 1 && whole <= count ? whole - 1 : null;
            return true;
        }
    }

    /// <summary>
    /// PRINT(range, from, to, copies, feed) (51.07 in 1.00): range 1 all pages or 2 from page to page (1 and 9999 when
    /// left out, to not before from), up to 32767 copies, and feed 1 (continuous) or 2 (cut sheets, fed by hand), each a
    /// number taken as a word; from and to are looked at only for a range of pages, and a feed left out is the last
    /// PRINT's. Excel 1.5 (58.07) takes PRINT(range, from, to, copies, draft, preview, what, color, feed): a logical
    /// fifth argument is passed over (a number there is the feed, as in 1.00), the preview and color are logical values,
    /// and what is not looked at. One out of range gives #VALUE!. Printing gives a document without Page Setup's
    /// settings the defaults, as PAGE.SETUP does, and TRUE (`Print Commands`). The pages, every one for each copy, go to
    /// the host's Print as Excel draws them (`51.18`, `51.1c`; `Print Macro`); nothing comes up when the range is past
    /// the last page. A chart prints on one page, which the host draws with the System's fonts (<see
/// cref="ExcelPrintJob.GetChartPicture"/>); the runner does not preview one.
    /// </summary>
    private Operand Print(FormulaEvaluator e, ReadOnlySpan<Operand> arguments, ExcelCalculator? active)
    {
        const int AllPages = 1, PageRange = 2, FirstPage = 1, LastPage = 9999, MostPages = short.MaxValue;
        const int Continuous = 1, CutSheets = 2;
        var (rangeArgument, fromArgument, toArgument, copiesArgument, feedOrDraftArgument, previewArgument, _, _, feedArgument) = arguments;
        foreach (var argument in arguments)
        {
            if (argument.IsGiven() && !e.TryNumber(e.ToValue(argument), out _, out _))
            {
                return Operand.Of(ExcelError.Value);
            }
        }

        if (!TryWord(e, rangeArgument, AllPages, AllPages, PageRange, out int range))
        {
            return Operand.Of(ExcelError.Value);
        }

        int from = FirstPage, to = LastPage;
        if (range == PageRange && (!TryWord(e, fromArgument, FirstPage, 0, MostPages, out from)
            || !TryWord(e, toArgument, LastPage, 0, MostPages, out to) || to < from))
        {
            return Operand.Of(ExcelError.Value);
        }

        int lastFeed = Runner.ManualFeed ? CutSheets : Continuous;
        bool feedIsDraft = Runner.Version >= ExcelVersion.Excel150 && e.ToValue(feedOrDraftArgument).Kind == ExcelValueKind.Boolean;
        int feed = lastFeed;
        if (!TryWord(e, copiesArgument, 1, 0, MostPages, out int copies)
            || !feedIsDraft && !TryWord(e, feedOrDraftArgument, lastFeed, Continuous, CutSheets, out feed)
            || !TryWord(e, feedArgument, feed, Continuous, CutSheets, out feed))
        {
            return Operand.Of(ExcelError.Value);
        }

        bool preview = previewArgument.IsGiven() && FormulaEvaluator.TryBoolean(e.ToValue(previewArgument), e.Language, out bool previewing, out _) && previewing;
        if (Runner.ActiveChart is { } chart)
        {
            // A chart prints on one page whatever the range, each copy its page 1 (51.34). Print Preview refuses a
            // chart with an alert, which the runner does not carry out.
            if (preview)
            {
                return Operand.Missing;
            }

            Runner.ManualFeed = feed == CutSheets;
            Runner.Print?.Invoke(new ExcelPrintJob(chart, Runner.Windows.Count > 0 ? Runner.Windows[0] : "Chart1", e.LocalNow, copies, Runner.ManualFeed));
            return Operand.Of(true);
        }

        if (active is null)
        {
            return Operand.Missing;
        }

        var document = active.Document;
        if (Runner.Printer.Type == ExcelPrinterType.Tty)
        {
            // A TTY printer prints from Excel's own settings when the document has no print record, and gives it none
            // (6d.07). The printer message goes out even when there are no pages.
            Runner.ManualFeed = feed == CutSheets;
            if (Runner.Print is { } tty)
            {
                var layout = new Rendering.ExcelPrintLayout(document, 0, Runner.Version, tty: true);
                var pages = layout.Paginate();
                pages.RemoveAll(page => page.Number < from || page.Number > to);
                string title = Runner.Windows.Count > 0 ? Runner.Windows[0] : document.Kind == ExcelDocumentKind.MacroSheet ? "Macro1" : "Worksheet1";
                tty(new ExcelPrintJob(document, layout, pages, title, e.LocalNow, copies, Runner.ManualFeed, ExcelPrinterType.Tty));
            }

            return Operand.Of(true);
        }

        if (document.PrintSetup is null)
        {
            var setup = ExcelPrintSetup.CreateDefault();
            setup.UpdatePrintableArea();
            document.PrintSetup = setup;
            Runner.Changed.Add(document);
        }

        Runner.ManualFeed = feed == CutSheets;
        if (Runner.Print is { } print)
        {
            // Excel prints the pages numbered from the first to the last asked for, of those the sheet has (`51.1c`).
            var layout = new Rendering.ExcelPrintLayout(document, 0, Runner.Version);
            var pages = layout.Paginate();
            pages.RemoveAll(page => page.Number < from || page.Number > to);
            if (pages.Count > 0)
            {
                string title = Runner.Windows.Count > 0 ? Runner.Windows[0] : document.Kind == ExcelDocumentKind.MacroSheet ? "Macro1" : "Worksheet1";
                print(new ExcelPrintJob(document, layout, pages, title, e.LocalNow, copies, Runner.ManualFeed, preview));
            }
        }

        return Operand.Of(true);
    }
}
