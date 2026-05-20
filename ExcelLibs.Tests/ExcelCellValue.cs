namespace ExcelLibs.Tests;

public sealed record ExcelCellValue(
    string SheetName,
    int RowNumber,
    int ColumnNumber,
    string Address,
    string Value);
