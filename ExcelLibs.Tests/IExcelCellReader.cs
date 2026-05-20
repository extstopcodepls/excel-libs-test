namespace ExcelLibs.Tests;

public interface IExcelCellReader
{
    IReadOnlyList<ExcelCellValue> ReadAllCells(string path);
}
