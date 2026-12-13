namespace MacExcelReader;

/// <summary>
/// How Excel 1.00 draws a cell's value in its row (docs/Display.md), from
/// <see cref="ExcelValueFormatter.LayoutCell(ExcelDocument, int, int, ExcelVersion, ExcelLanguage?)"/>. Positions are in pixels from the left edge
/// of column A, with the sheet's columns side by side and hidden ones taking no room.
/// </summary>
/// <param name="Text">The text drawn: the formatted value, a row of <c>#</c> for one too wide for its column, or a
/// fill's text repeated.</param>
/// <param name="Alignment">The alignment it is drawn with: never General, and Center for a row of <c>#</c>.</param>
/// <param name="X">Where the text starts. It can be left of <paramref name="ClipLeft"/>.</param>
/// <param name="Width">The text's width, with the room Excel allows for italic.</param>
/// <param name="ClipLeft">The first pixel the text may cover: the left edge of the cell, or of the leftmost blank
/// cell it runs into.</param>
/// <param name="ClipRight">The pixel the text stops before: the right gridline of the cell, or of the rightmost cell
/// it runs into.</param>
/// <param name="TailStart">For a number format with a fill (<c>*</c>), where the text after the fill starts; -1
/// otherwise. Excel draws the text before it from <paramref name="X"/> and the rest from <paramref name="TailX"/>,
/// against the right of the cell.</param>
/// <param name="TailX">Where the text after the fill starts, when <paramref name="TailStart"/> is not -1.</param>
/// <param name="Color">The colour Excel 1.5 draws the text in on a colour screen, from its number format's section
/// (<c>[red]</c>), or null for the window's own, black.</param>
public readonly record struct ExcelCellDisplay(string Text, ExcelAlignment Alignment, int X, int Width, int ClipLeft, int ClipRight, int TailStart = -1, int TailX = 0, ExcelColor? Color = null);
