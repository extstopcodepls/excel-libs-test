namespace ExcelLibs.Tests;

internal static class ExcelCellAddress
{
    public static string FromRowColumn(int rowNumber, int columnNumber)
    {
        return $"{GetColumnName(columnNumber)}{rowNumber}";
    }

    public static string GetColumnName(int columnNumber)
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(columnNumber);

        Span<char> buffer = stackalloc char[16];
        var index = buffer.Length;
        var column = columnNumber;

        while (column > 0)
        {
            column--;
            buffer[--index] = (char)('A' + column % 26);
            column /= 26;
        }

        return new string(buffer[index..]);
    }

    public static bool TryGetColumnNumber(string columnName, out int columnNumber)
    {
        columnNumber = 0;

        if (string.IsNullOrWhiteSpace(columnName))
        {
            return false;
        }

        foreach (var character in columnName)
        {
            if (character < 'A' || character > 'Z')
            {
                return false;
            }

            columnNumber = checked(columnNumber * 26 + character - 'A' + 1);
        }

        return true;
    }
}
