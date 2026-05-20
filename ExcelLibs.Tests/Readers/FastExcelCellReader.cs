namespace ExcelLibs.Tests.Readers;

public sealed class FastExcelCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        using var fastExcel = new FastExcel.FastExcel(new FileInfo(path), readOnly: true);
        var cells = new List<ExcelCellValue>();

        foreach (var worksheet in fastExcel.Worksheets)
        {
            worksheet.Read();

            foreach (var row in worksheet.Rows)
            {
                foreach (var cell in row.Cells)
                {
                    var value = ReaderValue.ToStringValue(cell.Value);

                    if (!ReaderValue.HasValue(value))
                    {
                        continue;
                    }

                    cells.Add(new ExcelCellValue(
                        worksheet.Name,
                        cell.RowNumber,
                        cell.ColumnNumber,
                        cell.CellName,
                        value));
                }
            }
        }

        return cells;
    }
}
