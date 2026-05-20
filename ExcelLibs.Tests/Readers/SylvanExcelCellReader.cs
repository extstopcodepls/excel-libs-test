using Sylvan.Data.Excel;
using SylvanExcelDataReader = Sylvan.Data.Excel.ExcelDataReader;

namespace ExcelLibs.Tests.Readers;

public sealed class SylvanExcelCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        var options = new ExcelDataReaderOptions
        {
            Schema = ExcelSchema.NoHeaders
        };

        using var reader = SylvanExcelDataReader.Create(path, options);
        var cells = new List<ExcelCellValue>();

        do
        {
            var sheetName = reader.WorksheetName ?? string.Empty;

            while (reader.Read())
            {
                var rowNumber = reader.RowNumber;

                for (var columnIndex = 0; columnIndex < reader.RowFieldCount; columnIndex++)
                {
                    if (reader.IsDBNull(columnIndex))
                    {
                        continue;
                    }

                    var value = ReaderValue.ToStringValue(reader.GetValue(columnIndex));

                    if (!ReaderValue.HasValue(value))
                    {
                        continue;
                    }

                    var columnNumber = columnIndex + 1;
                    cells.Add(new ExcelCellValue(
                        sheetName,
                        rowNumber,
                        columnNumber,
                        ExcelCellAddress.FromRowColumn(rowNumber, columnNumber),
                        value));
                }
            }
        }
        while (reader.NextResult());

        return cells;
    }
}
