using Ganss.Excel;

namespace ExcelLibs.Tests.Readers;

public sealed class ExcelMapperCellReader : IExcelCellReader
{
    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        var mapper = new ExcelMapper(path)
        {
            HeaderRow = false,
            SkipBlankRows = false,
            TrackObjects = false
        };

        var cells = new List<ExcelCellValue>();

        foreach (var sheetName in mapper.FetchSheetNames())
        {
            var rowNumber = 1;

            foreach (var row in mapper.Fetch(sheetName))
            {
                if (row is not IDictionary<string, object?> values)
                {
                    rowNumber++;
                    continue;
                }

                foreach (var (columnName, rawValue) in values)
                {
                    if (columnName == "__indexes__" ||
                        !ExcelCellAddress.TryGetColumnNumber(columnName, out var columnNumber))
                    {
                        continue;
                    }

                    var value = ReaderValue.ToStringValue(rawValue);

                    if (!ReaderValue.HasValue(value))
                    {
                        continue;
                    }

                    cells.Add(new ExcelCellValue(
                        sheetName,
                        rowNumber,
                        columnNumber,
                        ExcelCellAddress.FromRowColumn(rowNumber, columnNumber),
                        value));
                }

                rowNumber++;
            }
        }

        return cells;
    }
}
