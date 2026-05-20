using BenchmarkDotNet.Running;
using ExcelLibs.Tests.Benchmarks;

if (args.Length == 0)
{
    Console.WriteLine("Usage: ExcelLibs.Tests <path-to-xlsx> [BenchmarkDotNet args]");
    Console.WriteLine("Example: dotnet run -c Release -- .\\data\\large.xlsx --filter *");
    return;
}

var workbookPath = Path.GetFullPath(args[0]);
ExcelReadBenchmarks.WorkbookPath = workbookPath;
Environment.SetEnvironmentVariable(ExcelReadBenchmarks.WorkbookPathEnvironmentVariable, workbookPath);

BenchmarkSwitcher
    .FromAssembly(typeof(Program).Assembly)
    .Run(args.Skip(1).ToArray());
