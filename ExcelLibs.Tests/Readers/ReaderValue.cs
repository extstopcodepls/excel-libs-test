using System.Globalization;

namespace ExcelLibs.Tests.Readers;

internal static class ReaderValue
{
    public static string? ToStringValue(object? value)
    {
        if (value is null or DBNull)
        {
            return null;
        }

        return Convert.ToString(value, CultureInfo.InvariantCulture);
    }

    public static bool HasValue([System.Diagnostics.CodeAnalysis.NotNullWhen(true)] string? value)
    {
        return !string.IsNullOrEmpty(value);
    }
}
