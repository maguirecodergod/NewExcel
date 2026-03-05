using System.Runtime.CompilerServices;
using BenchmarkDotNet.Attributes;
using BenchmarkDotNet.Configs;
using BenchmarkDotNet.Jobs;
using BenchmarkDotNet.Running;
using ExcelCore.Abstractions;
using ExcelCore.Api;
using ExcelCore.Format;

BenchmarkSwitcher.FromAssembly(typeof(ExportBenchmark).Assembly).Run(args);

[MemoryDiagnoser]
[SimpleJob(RuntimeMoniker.Net90)]
[MarkdownExporterAttribute.GitHub]
public class ExportBenchmark
{
    private string _tempDir = null!;

    [GlobalSetup]
    public void Setup()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"bench_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    [GlobalCleanup]
    public void Cleanup()
    {
        try { Directory.Delete(_tempDir, true); } catch { }
    }

    [Params(1_000, 10_000, 100_000)]
    public int RowCount { get; set; }

    [Params(5, 20)]
    public int ColumnCount { get; set; }

    [Benchmark]
    public async Task<long> StreamingExport()
    {
        await using var client = ExcelCoreFactory.CreateHighPerformance();
        var path = Path.Combine(_tempDir, $"bench_{RowCount}_{ColumnCount}.xlsx");

        var config = new ExportConfiguration
        {
            OutputPath = path,
            Sheets = [new SheetExportConfig { SheetName = "Bench" }],
            EnableProgressTracking = false
        };

        var result = await client.ExportAsync(config, _ => GenerateRows(RowCount, ColumnCount));
        return result.TotalRows;
    }

    private static async IAsyncEnumerable<RowData> GenerateRows(
        int count, int cols, [EnumeratorCancellation] CancellationToken ct = default)
    {
        for (int i = 0; i < count; i++)
        {
            var row = RowData.Create(cols);
            row.RowIndex = i;
            for (int c = 0; c < cols; c++)
            {
                row.SetValue(c, c % 3 == 0
                    ? CellValue.FromString($"V_{i}_{c}")
                    : CellValue.FromNumber(i * 1000.0 + c));
            }
            yield return row;
            await Task.CompletedTask;
        }
    }
}

[MemoryDiagnoser]
[SimpleJob(RuntimeMoniker.Net90)]
public class StylePoolBenchmark
{
    private StylePool _pool = null!;
    private CellStyle[] _styles = null!;

    [GlobalSetup]
    public void Setup()
    {
        _pool = new StylePool();
        _styles = Enumerable.Range(0, 100).Select(i => new CellStyle
        {
            Bold = i % 2 == 0,
            FontSize = 10 + i % 5,
            FontName = i % 3 == 0 ? "Arial" : "Calibri"
        }).ToArray();
    }

    [Benchmark]
    public void RegisterStyles_100Unique()
    {
        var pool = new StylePool();
        foreach (var style in _styles)
        {
            pool.Register(style);
        }
    }

    [Benchmark]
    public void RegisterStyles_Deduplicated()
    {
        var pool = new StylePool();
        var style = new CellStyle { Bold = true, FontSize = 12 };
        for (int i = 0; i < 10_000; i++)
        {
            pool.Register(style);
        }
    }
}

[MemoryDiagnoser]
[SimpleJob(RuntimeMoniker.Net90)]
public class CellValueBenchmark
{
    [Benchmark]
    public CellValue CreateNumber() => CellValue.FromNumber(42.5);

    [Benchmark]
    public CellValue CreateString() => CellValue.FromString("Hello World");

    [Benchmark]
    public double ReadNumber()
    {
        var cell = CellValue.FromNumber(42.5);
        return cell.AsNumber();
    }

    [Benchmark]
    public void RowDataLifecycle()
    {
        var row = RowData.Rent(20);
        for (int i = 0; i < 20; i++)
            row.SetValue(i, CellValue.FromNumber(i));
        row.Dispose();
    }
}
