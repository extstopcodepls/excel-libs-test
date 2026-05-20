using NanoXLSX.Extensions;

namespace ExcelLibs.Tests.Readers;

public sealed class NanoXlsxCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        var workbook = WorkbookReader.Load(path);
        var cells = new List<ExcelCellValue>();

        foreach (var worksheet in workbook.Worksheets)
        {
            foreach (var cell in worksheet.Cells.Values)
            {
                var value = ReaderValue.ToStringValue(cell.Value);
                if (!ReaderValue.HasValue(value))
                {
                    continue;
                }

                var rowNumber = cell.RowNumber + 1;
                var columnNumber = cell.ColumnNumber + 1;

                cells.Add(new ExcelCellValue(
                    worksheet.SheetName,
                    rowNumber,
                    columnNumber,
                    ExcelCellAddress.FromRowColumn(rowNumber, columnNumber),
                    value));
            }
        }

        return cells;
    }
}
