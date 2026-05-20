using ClosedXML.Excel;

namespace ExcelLibs.Tests.Readers;

public sealed class ClosedXmlCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        using var workbook = new XLWorkbook(path);
        var cells = new List<ExcelCellValue>();

        foreach (var worksheet in workbook.Worksheets)
        {
            foreach (var cell in worksheet.CellsUsed())
            {
                var value = ReaderValue.ToStringValue(cell.Value);

                if (!ReaderValue.HasValue(value))
                {
                    continue;
                }

                cells.Add(new ExcelCellValue(
                    worksheet.Name,
                    cell.Address.RowNumber,
                    cell.Address.ColumnNumber,
                    cell.Address.ToStringRelative(),
                    value));
            }
        }

        return cells;
    }
}
