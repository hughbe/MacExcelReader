namespace MacExcelReader;

/// <summary>The printer Printer Setup chooses (spec Appendix B).</summary>
public enum ExcelPrinterType : ushort
{
    /// <summary>A Macintosh printer, an ImageWriter, through the Printing Manager.</summary>
    Macintosh = 0,

    /// <summary>A TTY printer on a serial port, which Excel prints to as plain text.</summary>
    Tty = 1,
}

/// <summary>The serial port a TTY printer is on (spec Appendix B).</summary>
public enum ExcelPrinterPort : ushort
{
    /// <summary>The printer port.</summary>
    Printer = 0,

    /// <summary>The modem port.</summary>
    Modem = 1,
}

/// <summary>A TTY printer's baud rate (spec Appendix B).</summary>
public enum ExcelBaudRate : ushort
{
    /// <summary>300 baud.</summary>
    Baud300 = 0,

    /// <summary>600 baud.</summary>
    Baud600 = 1,

    /// <summary>1200 baud.</summary>
    Baud1200 = 2,

    /// <summary>2400 baud.</summary>
    Baud2400 = 3,

    /// <summary>4800 baud.</summary>
    Baud4800 = 4,

    /// <summary>9600 baud.</summary>
    Baud9600 = 5,
}

/// <summary>
/// The Printer Setup a workspace keeps, which PRINTER.SETUP sets: the printer, and a TTY printer's port and baud rate.
/// </summary>
/// <param name="Type">The printer.</param>
/// <param name="BaudRate">A TTY printer's baud rate.</param>
/// <param name="Port">A TTY printer's port.</param>
public readonly record struct ExcelPrinterSetup(ExcelPrinterType Type, ExcelBaudRate BaudRate, ExcelPrinterPort Port)
{
    /// <summary>What Excel starts with: a Macintosh printer, and 9600 baud on the printer port for a TTY printer.</summary>
    public static ExcelPrinterSetup Default => new(ExcelPrinterType.Macintosh, ExcelBaudRate.Baud9600, ExcelPrinterPort.Printer);
}
