using System.Reflection;
using System.Runtime.Loader;

namespace ExcelLibs.Tests.Readers;

public sealed class SpreadsheetLightCellReader : IExcelCellReader
{
    private static readonly Lazy<SpreadsheetLightReflectionApi> Api = new(() => new SpreadsheetLightReflectionApi());

    public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
    {
        return Api.Value.ReadAllCells(path);
    }

    private sealed class SpreadsheetLightReflectionApi
    {
        private readonly Type documentType;
        private readonly ConstructorInfo documentConstructor;
        private readonly MethodInfo getWorksheetNames;
        private readonly MethodInfo selectWorksheet;
        private readonly MethodInfo getWorksheetStatistics;
        private readonly MethodInfo getCellValueAsString;

        public SpreadsheetLightReflectionApi()
        {
            var loadContext = new SpreadsheetLightLoadContext();
            var assembly = loadContext.LoadFromAssemblyName(new AssemblyName("SpreadsheetLight"));

            documentType = assembly.GetType("SpreadsheetLight.SLDocument", throwOnError: true)!;
            documentConstructor = documentType.GetConstructor([typeof(string)])
                ?? throw new MissingMethodException(documentType.FullName, ".ctor(string)");
            getWorksheetNames = GetMethod(nameof(getWorksheetNames), "GetWorksheetNames", Type.EmptyTypes);
            selectWorksheet = GetMethod(nameof(selectWorksheet), "SelectWorksheet", [typeof(string)]);
            getWorksheetStatistics = GetMethod(nameof(getWorksheetStatistics), "GetWorksheetStatistics", Type.EmptyTypes);
            getCellValueAsString = GetMethod(nameof(getCellValueAsString), "GetCellValueAsString", [typeof(int), typeof(int)]);
        }

        public IReadOnlyList<ExcelCellValue> ReadAllCells(string path)
        {
            using var document = (IDisposable)documentConstructor.Invoke([path]);
            var sheetNames = ((IEnumerable<string>)getWorksheetNames.Invoke(document, null)!).ToArray();
            var cells = new List<ExcelCellValue>();

            foreach (var sheetName in sheetNames)
            {
                selectWorksheet.Invoke(document, [sheetName]);
                var statistics = getWorksheetStatistics.Invoke(document, null)!;

                var startRowIndex = GetInt32Property(statistics, "StartRowIndex");
                var startColumnIndex = GetInt32Property(statistics, "StartColumnIndex");

                if (startRowIndex < 1 || startColumnIndex < 1)
                {
                    continue;
                }

                var endRowIndex = GetInt32Property(statistics, "EndRowIndex");
                var endColumnIndex = GetInt32Property(statistics, "EndColumnIndex");

                for (var rowNumber = startRowIndex; rowNumber <= endRowIndex; rowNumber++)
                {
                    for (var columnNumber = startColumnIndex; columnNumber <= endColumnIndex; columnNumber++)
                    {
                        var value = (string?)getCellValueAsString.Invoke(document, [rowNumber, columnNumber]);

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
                }
            }

            return cells;
        }

        private MethodInfo GetMethod(string fieldName, string methodName, Type[] parameterTypes)
        {
            return documentType.GetMethod(methodName, parameterTypes)
                ?? throw new MissingMethodException(documentType.FullName, $"{methodName} for {fieldName}");
        }

        private static int GetInt32Property(object source, string propertyName)
        {
            var property = source.GetType().GetProperty(propertyName)
                ?? throw new MissingMemberException(source.GetType().FullName, propertyName);

            return (int)property.GetValue(source)!;
        }
    }

    private sealed class SpreadsheetLightLoadContext : AssemblyLoadContext
    {
        private static readonly string PackageRoot = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".nuget",
            "packages");

        private static readonly IReadOnlyDictionary<string, string> PrivateAssemblyPaths =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["SpreadsheetLight"] = Path.Combine(PackageRoot, "spreadsheetlight", "3.5.0", "lib", "netstandard2.0", "SpreadsheetLight.dll"),
                ["DocumentFormat.OpenXml"] = Path.Combine(PackageRoot, "documentformat.openxml", "2.11.3", "lib", "netstandard2.0", "DocumentFormat.OpenXml.dll"),
                ["System.IO.Packaging"] = Path.Combine(PackageRoot, "system.io.packaging", "8.0.1", "lib", "netstandard2.0", "System.IO.Packaging.dll")
            };

        protected override Assembly? Load(AssemblyName assemblyName)
        {
            if (assemblyName.Name is not null &&
                PrivateAssemblyPaths.TryGetValue(assemblyName.Name, out var assemblyPath) &&
                File.Exists(assemblyPath))
            {
                return LoadFromAssemblyPath(assemblyPath);
            }

            return null;
        }
    }
}
