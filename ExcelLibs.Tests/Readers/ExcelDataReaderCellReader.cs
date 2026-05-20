using ExcelDataReader;
using System.Text;

namespace ExcelLibs.Tests.Readers;

public sealed class ExcelDataReaderCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        using var stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        using var reader = ExcelReaderFactory.CreateOpenXmlReader(stream);
        var cells = new List<ExcelCellValue>();

        do
        {
            var sheetName = reader.Name;

            while (reader.Read())
            {
                var rowNumber = reader.Depth + 1;

                for (var columnIndex = 0; columnIndex < reader.FieldCount; columnIndex++)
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
