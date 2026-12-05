namespace MacExcelReader.Internal;

/// <summary>
/// The number a function token stores (spec §15.3, Appendix A), named after the function: 0–207 from Excel 1.00, 208
/// from 1.04 and 209 on from 1.5. The chart-only placeholders 176, 203 and 204 have no name of their own.
/// </summary>
internal enum FunctionNumber
{
    /// <summary>COUNT</summary>
    Count = 0,
    /// <summary>IF</summary>
    If = 1,
    /// <summary>ISNA</summary>
    Isna = 2,
    /// <summary>ISERROR</summary>
    Iserror = 3,
    /// <summary>SUM</summary>
    Sum = 4,
    /// <summary>AVERAGE</summary>
    Average = 5,
    /// <summary>MIN</summary>
    Min = 6,
    /// <summary>MAX</summary>
    Max = 7,
    /// <summary>ROW</summary>
    Row = 8,
    /// <summary>COLUMN</summary>
    Column = 9,
    /// <summary>NA</summary>
    Na = 10,
    /// <summary>NPV</summary>
    Npv = 11,
    /// <summary>STDEV</summary>
    Stdev = 12,
    /// <summary>DOLLAR</summary>
    Dollar = 13,
    /// <summary>FIXED</summary>
    Fixed = 14,
    /// <summary>SIN</summary>
    Sin = 15,
    /// <summary>COS</summary>
    Cos = 16,
    /// <summary>TAN</summary>
    Tan = 17,
    /// <summary>ATAN</summary>
    Atan = 18,
    /// <summary>PI</summary>
    Pi = 19,
    /// <summary>SQRT</summary>
    Sqrt = 20,
    /// <summary>EXP</summary>
    Exp = 21,
    /// <summary>LN</summary>
    Ln = 22,
    /// <summary>LOG10</summary>
    Log10 = 23,
    /// <summary>ABS</summary>
    Abs = 24,
    /// <summary>INT</summary>
    Int = 25,
    /// <summary>SIGN</summary>
    Sign = 26,
    /// <summary>ROUND</summary>
    Round = 27,
    /// <summary>LOOKUP</summary>
    Lookup = 28,
    /// <summary>INDEX</summary>
    Index = 29,
    /// <summary>REPT</summary>
    Rept = 30,
    /// <summary>MID</summary>
    Mid = 31,
    /// <summary>LEN</summary>
    Len = 32,
    /// <summary>VALUE</summary>
    Value = 33,
    /// <summary>TRUE</summary>
    True = 34,
    /// <summary>FALSE</summary>
    False = 35,
    /// <summary>AND</summary>
    And = 36,
    /// <summary>OR</summary>
    Or = 37,
    /// <summary>NOT</summary>
    Not = 38,
    /// <summary>MOD</summary>
    Mod = 39,
    /// <summary>DCOUNT</summary>
    Dcount = 40,
    /// <summary>DSUM</summary>
    Dsum = 41,
    /// <summary>DAVERAGE</summary>
    Daverage = 42,
    /// <summary>DMIN</summary>
    Dmin = 43,
    /// <summary>DMAX</summary>
    Dmax = 44,
    /// <summary>DSTDEV</summary>
    Dstdev = 45,
    /// <summary>VAR</summary>
    Var = 46,
    /// <summary>DVAR</summary>
    Dvar = 47,
    /// <summary>TEXT</summary>
    Text = 48,
    /// <summary>LINEST</summary>
    Linest = 49,
    /// <summary>TREND</summary>
    Trend = 50,
    /// <summary>LOGEST</summary>
    Logest = 51,
    /// <summary>GROWTH</summary>
    Growth = 52,
    /// <summary>GOTO</summary>
    Goto = 53,
    /// <summary>HALT</summary>
    Halt = 54,
    /// <summary>RETURN</summary>
    Return = 55,
    /// <summary>COLUMN.WIDTH</summary>
    ColumnWidth = 56,
    /// <summary>FORMULA</summary>
    Formula = 57,
    /// <summary>PV</summary>
    Pv = 58,
    /// <summary>FV</summary>
    Fv = 59,
    /// <summary>NPER</summary>
    Nper = 60,
    /// <summary>PMT</summary>
    Pmt = 61,
    /// <summary>RATE</summary>
    Rate = 62,
    /// <summary>MIRR</summary>
    Mirr = 63,
    /// <summary>IRR</summary>
    Irr = 64,
    /// <summary>RAND</summary>
    Rand = 65,
    /// <summary>MATCH</summary>
    Match = 66,
    /// <summary>DATE</summary>
    Date = 67,
    /// <summary>TIME</summary>
    Time = 68,
    /// <summary>DAY</summary>
    Day = 69,
    /// <summary>MONTH</summary>
    Month = 70,
    /// <summary>YEAR</summary>
    Year = 71,
    /// <summary>WEEKDAY</summary>
    Weekday = 72,
    /// <summary>HOUR</summary>
    Hour = 73,
    /// <summary>MINUTE</summary>
    Minute = 74,
    /// <summary>SECOND</summary>
    Second = 75,
    /// <summary>NOW</summary>
    Now = 76,
    /// <summary>AREAS</summary>
    Areas = 77,
    /// <summary>ROWS</summary>
    Rows = 78,
    /// <summary>COLUMNS</summary>
    Columns = 79,
    /// <summary>OFFSET</summary>
    Offset = 80,
    /// <summary>ABSREF</summary>
    Absref = 81,
    /// <summary>RELREF</summary>
    Relref = 82,
    /// <summary>ARGUMENT</summary>
    Argument = 83,
    /// <summary>SEARCH</summary>
    Search = 84,
    /// <summary>FORMAT.NUMBER</summary>
    FormatNumber = 85,
    /// <summary>ALIGNMENT</summary>
    Alignment = 86,
    /// <summary>STYLE</summary>
    Style = 87,
    /// <summary>BORDER</summary>
    Border = 88,
    /// <summary>CELL.PROTECTION</summary>
    CellProtection = 89,
    /// <summary>CLEAR</summary>
    Clear = 90,
    /// <summary>EDIT.DELETE</summary>
    EditDelete = 91,
    /// <summary>INSERT</summary>
    Insert = 92,
    /// <summary>CUT</summary>
    Cut = 93,
    /// <summary>COPY</summary>
    Copy = 94,
    /// <summary>PASTE</summary>
    Paste = 95,
    /// <summary>FILL.RIGHT</summary>
    FillRight = 96,
    /// <summary>FILL.DOWN</summary>
    FillDown = 97,
    /// <summary>TRANSPOSE</summary>
    Transpose = 98,
    /// <summary>ERROR</summary>
    Error = 99,
    /// <summary>SELECT</summary>
    Select = 100,
    /// <summary>STEP</summary>
    Step = 101,
    /// <summary>DEFINE.NAME</summary>
    DefineName = 102,
    /// <summary>TYPE</summary>
    Type = 103,
    /// <summary>ECHO</summary>
    Echo = 104,
    /// <summary>NEW</summary>
    New = 105,
    /// <summary>OPEN</summary>
    Open = 106,
    /// <summary>DELETE.NAME</summary>
    DeleteName = 107,
    /// <summary>SAVE</summary>
    Save = 108,
    /// <summary>A1.R1C1</summary>
    A1R1C1 = 109,
    /// <summary>FILE.DELETE</summary>
    FileDelete = 110,
    /// <summary>PRINTER.SETUP</summary>
    PrinterSetup = 111,
    /// <summary>NEW.WINDOW</summary>
    NewWindow = 112,
    /// <summary>SELECT.LAST.CELL</summary>
    SelectLastCell = 113,
    /// <summary>SHOW.ACTIVE.CELL</summary>
    ShowActiveCell = 114,
    /// <summary>DISPLAY</summary>
    Display = 115,
    /// <summary>FONT</summary>
    Font = 116,
    /// <summary>ACTIVATE</summary>
    Activate = 117,
    /// <summary>CLOSE</summary>
    Close = 118,
    /// <summary>SET.NAME</summary>
    SetName = 119,
    /// <summary>CALLER</summary>
    Caller = 120,
    /// <summary>PASTE.SPECIAL</summary>
    PasteSpecial = 121,
    /// <summary>OPEN.LINKS</summary>
    OpenLinks = 122,
    /// <summary>PAGE.SETUP</summary>
    PageSetup = 123,
    /// <summary>PRINT</summary>
    Print = 124,
    /// <summary>UNDO</summary>
    Undo = 125,
    /// <summary>CREATE.NAMES</summary>
    CreateNames = 126,
    /// <summary>FORMULA.FIND</summary>
    FormulaFind = 127,
    /// <summary>DATA.FIND</summary>
    DataFind = 128,
    /// <summary>EXTRACT</summary>
    Extract = 129,
    /// <summary>DATA.DELETE</summary>
    DataDelete = 130,
    /// <summary>SET.DATABASE</summary>
    SetDatabase = 131,
    /// <summary>SET.CRITERIA</summary>
    SetCriteria = 132,
    /// <summary>SORT</summary>
    Sort = 133,
    /// <summary>DATA.SERIES</summary>
    DataSeries = 134,
    /// <summary>TABLE</summary>
    Table = 135,
    /// <summary>CALCULATE.NOW</summary>
    CalculateNow = 136,
    /// <summary>PRECISION</summary>
    Precision = 137,
    /// <summary>CALCULATION</summary>
    Calculation = 138,
    /// <summary>PROTECT.DOCUMENT</summary>
    ProtectDocument = 139,
    /// <summary>FORMULA.GOTO</summary>
    FormulaGoto = 140,
    /// <summary>SET.PRINT.AREA</summary>
    SetPrintArea = 141,
    /// <summary>SET.PRINT.TITLES</summary>
    SetPrintTitles = 142,
    /// <summary>SET.PAGE.BREAK</summary>
    SetPageBreak = 143,
    /// <summary>DELETE.FORMAT</summary>
    DeleteFormat = 144,
    /// <summary>RUN</summary>
    Run = 145,
    /// <summary>DEREF</summary>
    Deref = 146,
    /// <summary>SHOW.CLIPBOARD</summary>
    ShowClipboard = 147,
    /// <summary>WINDOWS</summary>
    Windows = 148,
    /// <summary>MESSAGE</summary>
    Message = 149,
    /// <summary>HLINE</summary>
    Hline = 150,
    /// <summary>SERIES</summary>
    Series = 151,
    /// <summary>REMOVE.PAGE.BREAK</summary>
    RemovePageBreak = 152,
    /// <summary>SAVE.AS</summary>
    SaveAs = 153,
    /// <summary>DOCUMENTS</summary>
    Documents = 154,
    /// <summary>VSCROLL</summary>
    Vscroll = 155,
    /// <summary>ACTIVATE.NEXT</summary>
    ActivateNext = 156,
    /// <summary>ACTIVATE.PREV</summary>
    ActivatePrev = 157,
    /// <summary>DATA.FIND.NEXT</summary>
    DataFindNext = 158,
    /// <summary>DATA.FIND.PREV</summary>
    DataFindPrev = 159,
    /// <summary>FORMULA.FIND.NEXT</summary>
    FormulaFindNext = 160,
    /// <summary>FORMULA.FIND.PREV</summary>
    FormulaFindPrev = 161,
    /// <summary>GALLERY.AREA</summary>
    GalleryArea = 162,
    /// <summary>GALLERY.LINE</summary>
    GalleryLine = 163,
    /// <summary>GALLERY.SCATTER</summary>
    GalleryScatter = 164,
    /// <summary>GALLERY.COLUMN</summary>
    GalleryColumn = 165,
    /// <summary>GALLERY.BAR</summary>
    GalleryBar = 166,
    /// <summary>GALLERY.PIE</summary>
    GalleryPie = 167,
    /// <summary>COMBINATION</summary>
    Combination = 168,
    /// <summary>ACTIVE.CELL</summary>
    ActiveCell = 169,
    /// <summary>SELECTION</summary>
    Selection = 170,
    /// <summary>RESULT</summary>
    Result = 171,
    /// <summary>MAIN.CHART.TYPE</summary>
    MainChartType = 172,
    /// <summary>OVERLAY.CHART.TYPE</summary>
    OverlayChartType = 173,
    /// <summary>COPY.CHART</summary>
    CopyChart = 174,
    /// <summary>COPY.PICTURE</summary>
    CopyPicture = 175,
    /// <summary>7</summary>
    ChartPlaceholder7 = 176,
    /// <summary>ATAN2</summary>
    Atan2 = 177,
    /// <summary>ASIN</summary>
    Asin = 178,
    /// <summary>ACOS</summary>
    Acos = 179,
    /// <summary>CHOOSE</summary>
    Choose = 180,
    /// <summary>HLOOKUP</summary>
    Hlookup = 181,
    /// <summary>VLOOKUP</summary>
    Vlookup = 182,
    /// <summary>LINKS</summary>
    Links = 183,
    /// <summary>ALERT</summary>
    Alert = 184,
    /// <summary>INPUT</summary>
    Input = 185,
    /// <summary>BEEP</summary>
    Beep = 186,
    /// <summary>ISREF</summary>
    Isref = 187,
    /// <summary>GET.FORMULA</summary>
    GetFormula = 188,
    /// <summary>GET.NAME</summary>
    GetName = 189,
    /// <summary>LEGEND</summary>
    Legend = 190,
    /// <summary>PREFERRED</summary>
    Preferred = 191,
    /// <summary>HSCROLL</summary>
    Hscroll = 192,
    /// <summary>VPAGE</summary>
    Vpage = 193,
    /// <summary>SET.VALUE</summary>
    SetValue = 194,
    /// <summary>FORMULA.ARRAY</summary>
    FormulaArray = 195,
    /// <summary>FORMULA.FILL</summary>
    FormulaFill = 196,
    /// <summary>SELECT.CHART</summary>
    SelectChart = 197,
    /// <summary>HPAGE</summary>
    Hpage = 198,
    /// <summary>VLINE</summary>
    Vline = 199,
    /// <summary>MOVE</summary>
    Move = 200,
    /// <summary>SIZE</summary>
    Size = 201,
    /// <summary>FULL</summary>
    Full = 202,
    /// <summary>8</summary>
    ChartPlaceholder8 = 203,
    /// <summary>9</summary>
    ChartPlaceholder9 = 204,
    /// <summary>CANCEL.COPY</summary>
    CancelCopy = 205,
    /// <summary>UNLOCKED.NEXT</summary>
    UnlockedNext = 206,
    /// <summary>UNLOCKED.PREV</summary>
    UnlockedPrev = 207,
    /// <summary>CHANGE.LINK</summary>
    ChangeLink = 208,
    /// <summary>DIALOG.BOX</summary>
    DialogBox = 209,
    /// <summary>ADD.MENU</summary>
    AddMenu = 210,
    /// <summary>ADD.COMMAND</summary>
    AddCommand = 211,
    /// <summary>ADD.BAR</summary>
    AddBar = 212,
    /// <summary>SHOW.BAR</summary>
    ShowBar = 213,
    /// <summary>ENABLE.COMMAND</summary>
    EnableCommand = 214,
    /// <summary>CHECK.COMMAND</summary>
    CheckCommand = 215,
    /// <summary>RENAME.COMMAND</summary>
    RenameCommand = 216,
    /// <summary>DELETE.MENU</summary>
    DeleteMenu = 217,
    /// <summary>DELETE.COMMAND</summary>
    DeleteCommand = 218,
    /// <summary>GET.BAR</summary>
    GetBar = 219,
    /// <summary>SLN</summary>
    Sln = 220,
    /// <summary>SYD</summary>
    Syd = 221,
    /// <summary>DDB</summary>
    Ddb = 222,
    /// <summary>IPMT</summary>
    Ipmt = 223,
    /// <summary>PPMT</summary>
    Ppmt = 224,
    /// <summary>REPLACE</summary>
    Replace = 225,
    /// <summary>SUBSTITUTE</summary>
    Substitute = 226,
    /// <summary>CODE</summary>
    Code = 227,
    /// <summary>FIND</summary>
    Find = 228,
    /// <summary>MDETERM</summary>
    Mdeterm = 229,
    /// <summary>MINVERSE</summary>
    Minverse = 230,
    /// <summary>MMULT</summary>
    Mmult = 231,
    /// <summary>LOG</summary>
    Log = 232,
    /// <summary>WAIT</summary>
    Wait = 234,
    /// <summary>SPLIT</summary>
    Split = 235,
    /// <summary>FREEZE.PANES</summary>
    FreezePanes = 236,
    /// <summary>GET.CELL</summary>
    GetCell = 237,
    /// <summary>GET.DOCUMENT</summary>
    GetDocument = 238,
    /// <summary>GET.WINDOW</summary>
    GetWindow = 239,
    /// <summary>GET.WORKSPACE</summary>
    GetWorkspace = 240,
    /// <summary>GET.DEF</summary>
    GetDef = 241,
    /// <summary>FILES</summary>
    Files = 242,
    /// <summary>DIRECTORY</summary>
    Directory = 243,
    /// <summary>QUIT</summary>
    Quit = 244,
    /// <summary>CHAR</summary>
    Char = 251,
    /// <summary>LOWER</summary>
    Lower = 252,
    /// <summary>UPPER</summary>
    Upper = 253,
    /// <summary>PROPER</summary>
    Proper = 254,
    /// <summary>LEFT</summary>
    Left = 256,
    /// <summary>RIGHT</summary>
    Right = 257,
    /// <summary>EXACT</summary>
    Exact = 258,
    /// <summary>TRIM</summary>
    Trim = 259,
    /// <summary>ISERR</summary>
    Iserr = 260,
    /// <summary>ISTEXT</summary>
    Istext = 261,
    /// <summary>ISNUMBER</summary>
    Isnumber = 262,
    /// <summary>ISBLANK</summary>
    Isblank = 263,
    /// <summary>T</summary>
    T = 264,
    /// <summary>N</summary>
    N = 265,
    /// <summary>DATEVALUE</summary>
    Datevalue = 266,
    /// <summary>TIMEVALUE</summary>
    Timevalue = 267,
    /// <summary>CLEAN</summary>
    Clean = 268,
    /// <summary>COUNTA</summary>
    Counta = 269,
    /// <summary>PRODUCT</summary>
    Product = 270,
    /// <summary>FACT</summary>
    Fact = 271,
    /// <summary>DPRODUCT</summary>
    Dproduct = 272,
    /// <summary>ISNONTEXT</summary>
    Isnontext = 273,
    /// <summary>TRUNC</summary>
    Trunc = 274,
    /// <summary>ISLOGICAL</summary>
    Islogical = 275,
    /// <summary>DCOUNTA</summary>
    Dcounta = 276,
    /// <summary>STDEVP</summary>
    Stdevp = 277,
    /// <summary>DSTDEVP</summary>
    Dstdevp = 278,
    /// <summary>VARP</summary>
    Varp = 279,
    /// <summary>DVARP</summary>
    Dvarp = 280,
    /// <summary>DELETE.BAR</summary>
    DeleteBar = 283,
    /// <summary>FOR</summary>
    For = 284,
    /// <summary>WHILE</summary>
    While = 285,
    /// <summary>BREAK</summary>
    Break = 286,
    /// <summary>NEXT</summary>
    Next = 287,
    /// <summary>REFTEXT</summary>
    Reftext = 288,
    /// <summary>TEXTREF</summary>
    Textref = 289,
    /// <summary>INDIRECT</summary>
    Indirect = 290,
    /// <summary>CELL</summary>
    Cell = 291,
    /// <summary>A call to a function macro or a name used as a function (spec §15.4).</summary>
    UserDefined = 255,
}
