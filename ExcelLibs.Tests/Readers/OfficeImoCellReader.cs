using OfficeIMO.Excel;

namespace ExcelLibs.Tests.Readers;

public sealed class OfficeImoCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        using var document = ExcelDocument.Load(path);
        using var reader = document.CreateReader(new ExcelReadOptions());
        var cells = new List<ExcelCellValue>();

        foreach (var sheetName in reader.GetSheetNames())
        {
            var sheet = reader.GetSheet(sheetName);
            foreach (var cell in sheet.EnumerateCells())
            {
                var value = ReaderValue.ToStringValue(cell.Value);
                if (!ReaderValue.HasValue(value))
                {
                    continue;
                }

                cells.Add(new ExcelCellValue(
                    sheet.Name,
                    cell.Row,
                    cell.Column,
                    ExcelCellAddress.FromRowColumn(cell.Row, cell.Column),
                    value));
            }
        }

        return cells;
    }
}
