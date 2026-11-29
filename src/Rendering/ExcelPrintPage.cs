namespace MacExcelReader.Rendering;

/// <summary>
/// One printed page of a worksheet or macro sheet, as Excel 1.00 splits a sheet into pages
/// (<see cref="ExcelPrintPreview.GetPages(ExcelDocument, int)"/>): a block of rows and columns, numbered in the order
/// Excel prints them, down each band of columns and then across.
/// </summary>
/// <param name="Number">The page's number, from 1, as its footer's <c>&amp;p</c> and the preview's title give it.</param>
/// <param name="FirstRow">The first row on the page, from 0.</param>
/// <param name="LastRow">The last row on the page, from 0.</param>
/// <param name="FirstColumn">The first column on the page, from 0.</param>
/// <param name="LastColumn">The last column on the page, from 0.</param>
public readonly record struct ExcelPrintPage(int Number, int FirstRow, int LastRow, int FirstColumn, int LastColumn);
