# macexcel

`macexcel` converts Microsoft Excel 1.x for Macintosh documents, from Excel 1.00 (1985) to Excel 1.5 (1988), to
workbooks that Excel opens today. A worksheet becomes an .xlsx workbook, a macro sheet an .xlsm workbook, and a
chart a workbook of one chart sheet. With `--format xls` they become Excel 97–2003 .xls workbooks.

```sh
dotnet tool install --global MacExcelReader.Tool
macexcel convert Expenses
macexcel convert "Old disk" --recursive --output Converted --attach-charts --report report.csv
```

It takes files, folders and names with `*` or `?`, and lists what each conversion could not carry over, such as a
formula written as its value. It also finds the documents inside MacBinary, BinHex and AppleSingle files, Disk Copy
4.2 and raw HFS or MFS disk images, and StuffIt archives, so `macexcel convert "Excel 1.04.dsk"` converts every
document on the disk. Run `macexcel --help` for every option.

The conversion is done by the [MacExcelReader](https://www.nuget.org/packages/MacExcelReader) library. Its
[README](https://github.com/hughbe/MacExcelReader#converting-documents) describes the options, and
[Exporting](https://github.com/hughbe/MacExcelReader/blob/main/docs/Export.md) what carries over.
