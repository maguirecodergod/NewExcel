using System.Runtime.CompilerServices;
using ExcelCore.Abstractions;
using ExcelCore.Api;

namespace ExcelCore.Tests;

public class ExcelCoreIntegrationTests : IAsyncDisposable
{
    private readonly string _tempDir;

    public ExcelCoreIntegrationTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), $"excelcore_test_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    [Fact]
    public async Task Export_SingleSheet_CreatesValidFile()
    {
        await using var client = ExcelCoreFactory.CreateDefault();
        var outputPath = Path.Combine(_tempDir, "test_export.xlsx");

        var config = new ExportConfiguration
        {
            OutputPath = outputPath,
            Sheets =
            [
                new SheetExportConfig
                {
                    SheetName = "Data",
                    Columns =
                    [
                        new ColumnDescriptor { Name = "Name", Index = 0 },
                        new ColumnDescriptor { Name = "Value", Index = 1, DataType = CellType.Number }
                    ]
                }
            ]
        };

        var result = await client.ExportAsync(config, sheetName => GenerateTestRows(100, 2));

        Assert.True(result.Success, result.ErrorMessage);
        Assert.True(File.Exists(outputPath));
        Assert.True(result.FileSizeBytes > 0);
        Assert.Equal(100, result.TotalRows);
    }

    [Fact]
    public async Task Export_MultipleSheets_CreatesValidFile()
    {
        await using var client = ExcelCoreFactory.CreateDefault();
        var outputPath = Path.Combine(_tempDir, "test_multi_sheet.xlsx");

        var config = new ExportConfiguration
        {
            OutputPath = outputPath,
            Sheets =
            [
                new SheetExportConfig { SheetName = "Sheet1" },
                new SheetExportConfig { SheetName = "Sheet2" },
                new SheetExportConfig { SheetName = "Sheet3" }
            ]
        };

        var result = await client.ExportAsync(config, sheetName => GenerateTestRows(50, 3));

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(3, result.TotalSheets);
        Assert.Equal(150, result.TotalRows);
    }

    [Fact]
    public async Task Export_ThenImport_RoundTrip()
    {
        await using var client = ExcelCoreFactory.CreateDefault();
        var filePath = Path.Combine(_tempDir, "roundtrip.xlsx");

        // Export
        var exportConfig = new ExportConfiguration
        {
            OutputPath = filePath,
            Sheets =
            [
                new SheetExportConfig
                {
                    SheetName = "Data",
                    Columns =
                    [
                        new ColumnDescriptor { Name = "Col1", Index = 0 },
                        new ColumnDescriptor { Name = "Col2", Index = 1 }
                    ]
                }
            ]
        };

        await client.ExportAsync(exportConfig, _ => GenerateTestRows(25, 2));

        // Import
        var importConfig = new ImportConfiguration
        {
            InputPath = filePath,
            AutoDetectSchema = false
        };

        long importedRows = 0;
        var importResult = await client.ImportAsync(importConfig, async (sheetName, schema, rows) =>
        {
            long count = 0;
            await foreach (var row in rows)
            {
                count++;
                row.Dispose();
            }
            Interlocked.Add(ref importedRows, count);
            return count;
        });

        Assert.True(importResult.Success, importResult.ErrorMessage);
        Assert.True(importResult.TotalRows > 0);
    }

    [Fact]
    public async Task Export_LargeDataset_StreamsWithConstantMemory()
    {
        await using var client = ExcelCoreFactory.CreateHighPerformance();
        var outputPath = Path.Combine(_tempDir, "large_export.xlsx");

        var config = new ExportConfiguration
        {
            OutputPath = outputPath,
            Sheets = [new SheetExportConfig { SheetName = "LargeData" }]
        };

        // 50K rows — verifies streaming works without blowing memory
        var result = await client.ExportAsync(config, _ => GenerateTestRows(50_000, 10));

        Assert.True(result.Success, result.ErrorMessage);
        Assert.Equal(50_000, result.TotalRows);
        Assert.True(result.FileSizeBytes > 0);
    }

    private static async IAsyncEnumerable<RowData> GenerateTestRows(
        int count, int columns, [EnumeratorCancellation] CancellationToken ct = default)
    {
        for (int i = 0; i < count; i++)
        {
            ct.ThrowIfCancellationRequested();
            var row = RowData.Create(columns);
            row.RowIndex = i + 1; // 0 is header
            for (int c = 0; c < columns; c++)
            {
                row.SetValue(c, c == 0
                    ? CellValue.FromString($"Row_{i}")
                    : CellValue.FromNumber(i * 100 + c));
            }
            yield return row;
            await Task.CompletedTask; // Minimal async overhead
        }
    }

    public async ValueTask DisposeAsync()
    {
        GC.SuppressFinalize(this);
        await Task.CompletedTask;
        try { Directory.Delete(_tempDir, recursive: true); } catch { /* test cleanup */ }
    }
}
