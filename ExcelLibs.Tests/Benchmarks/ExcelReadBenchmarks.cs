using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Columns;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Order;
using ExcelLibs.Tests.Readers;

namespace ExcelLibs.Tests.Benchmarks;

[SimpleJob(warmupCount: 3, iterationCount: 3, invocationCount: 1)]
[MemoryDiagnoser]
[RankColumn]
[Orderer(SummaryOrderPolicy.FastestToSlowest)]
public class ExcelReadBenchmarks
{
    public const string WorkbookPathEnvironmentVariable = "EXCEL_BENCHMARK_XLSX_PATH";

    private static readonly ClosedXmlCellReader ClosedXmlReader = new();
    private static readonly ExcelDataReaderCellReader ExcelDataReaderReader = new();
    private static readonly SpreadsheetLightCellReader SpreadsheetLightReader = new();
    private static readonly ExcelMapperCellReader ExcelMapperReader = new();
    private static readonly SylvanExcelCellReader SylvanReader = new();
    private static readonly FastExcelCellReader FastExcelReader = new();
    private static readonly NanoXlsxCellReader NanoXlsxReader = new();
    private static readonly OfficeImoCellReader OfficeImoReader = new();

    public static string WorkbookPath { get; set; } = string.Empty;

    [GlobalSetup]
    public void Setup()
    {
        if (string.IsNullOrWhiteSpace(WorkbookPath))
        {
            WorkbookPath = Environment.GetEnvironmentVariable(WorkbookPathEnvironmentVariable) ?? string.Empty;
        }

        if (string.IsNullOrWhiteSpace(WorkbookPath))
        {
            throw new InvalidOperationException("Workbook path was not provided.");
        }

        if (!File.Exists(WorkbookPath))
        {
            throw new FileNotFoundException("Workbook file was not found.", WorkbookPath);
        }
    }

    [Benchmark(Baseline = true)]
    public IReadOnlyList<ExcelCellValue> ClosedXML()
    {
        return ClosedXmlReader.ReadAllCells(WorkbookPath);
    }

    [Benchmark]
    public IReadOnlyList<ExcelCellValue> ExcelDataReader()
    {
        return ExcelDataReaderReader.ReadAllCells(WorkbookPath);
    }

    public IReadOnlyList<ExcelCellValue> SpreadsheetLight()
    {
        return SpreadsheetLightReader.ReadAllCells(WorkbookPath);
    }

    public IReadOnlyList<ExcelCellValue> ExcelMapper()
    {
        return ExcelMapperReader.ReadAllCells(WorkbookPath);
    }

    [Benchmark]
    public IReadOnlyList<ExcelCellValue> SylvanDataExcel()
    {
        return SylvanReader.ReadAllCells(WorkbookPath);
    }

    [Benchmark]
    public IReadOnlyList<ExcelCellValue> FastExcel()
    {
        return FastExcelReader.ReadAllCells(WorkbookPath);
    }

    [Benchmark]
    public IReadOnlyList<ExcelCellValue> NanoXLSX()
    {
        return NanoXlsxReader.ReadAllCells(WorkbookPath);
    }

    [Benchmark]
    public IReadOnlyList<ExcelCellValue> OfficeIMO()
    {
        return OfficeImoReader.ReadAllCells(WorkbookPath);
    }
}
