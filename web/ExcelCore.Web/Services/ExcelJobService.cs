using System.Collections.Concurrent;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Threading.Channels;
using ExcelCore.Abstractions;
using ExcelCore.Api;
using ExcelCore.Web.Shared;
using ExcelCore.Web.Hubs;
using Microsoft.AspNetCore.SignalR;

namespace ExcelCore.Web.Services;

public sealed class ExcelJobService : BackgroundService
{
    private readonly Channel<ExcelJob> _queue = Channel.CreateBounded<ExcelJob>(100);
    private readonly ConcurrentDictionary<string, JobDto> _jobs = new();
    private readonly IServiceProvider _services;
    private readonly ILogger<ExcelJobService> _logger;

    public ExcelJobService(IServiceProvider services, ILogger<ExcelJobService> logger)
    {
        _services = services;
        _logger = logger;
    }

    // ── Public API ──────────────────────────────────────────────────

    public async Task<string> QueueExportAsync(ExportRequestDto request)
    {
        var jobId = Guid.NewGuid().ToString("N")[..12];
        var job = new JobDto
        {
            JobId = jobId,
            Type = JobType.Export,
            Status = JobStatus.Queued,
            FileName = request.FileName,
            TotalSheets = request.Sheets.Count,
            TotalRecords = request.RowCount * request.Sheets.Count,
            CreatedAt = DateTimeOffset.UtcNow,
            Phase = "Queued"
        };
        _jobs[jobId] = job;

        await _queue.Writer.WriteAsync(new ExcelJob(jobId, JobType.Export, request, null));
        return jobId;
    }

    public async Task<string> QueueImportAsync(string filePath, string originalName)
    {
        var jobId = Guid.NewGuid().ToString("N")[..12];
        var job = new JobDto
        {
            JobId = jobId,
            Type = JobType.Import,
            Status = JobStatus.Queued,
            FileName = originalName,
            CreatedAt = DateTimeOffset.UtcNow,
            Phase = "Queued"
        };
        _jobs[jobId] = job;

        await _queue.Writer.WriteAsync(new ExcelJob(jobId, JobType.Import, null, filePath));
        return jobId;
    }

    public JobDto? GetJob(string jobId) => _jobs.GetValueOrDefault(jobId);

    public IReadOnlyList<JobDto> GetAllJobs() =>
        _jobs.Values.OrderByDescending(j => j.CreatedAt).ToList();

    public DashboardDto GetDashboard()
    {
        var all = _jobs.Values.ToList();
        return new DashboardDto
        {
            TotalExports = all.Count(j => j.Type == JobType.Export),
            TotalImports = all.Count(j => j.Type == JobType.Import),
            ActiveJobs = all.Count(j => j.Status is JobStatus.Running or JobStatus.Queued),
            TotalRowsProcessed = all.Where(j => j.Status == JobStatus.Completed).Sum(j => j.CurrentRecord),
            AvgExportDurationMs = all.Where(j => j is { Type: JobType.Export, DurationMs: not null })
                .Select(j => j.DurationMs!.Value).DefaultIfEmpty(0).Average(),
            RecentJobs = all.OrderByDescending(j => j.CreatedAt).Take(10).ToList()
        };
    }

    public string GetDownloadPath(string jobId) =>
        Path.Combine(GetOutputDir(), $"{jobId}.xlsx");

    // ── Background processing ───────────────────────────────────────

    protected override async Task ExecuteAsync(CancellationToken stoppingToken)
    {
        await foreach (var job in _queue.Reader.ReadAllAsync(stoppingToken))
        {
            _ = ProcessJobAsync(job, stoppingToken);
        }
    }

    private async Task ProcessJobAsync(ExcelJob excelJob, CancellationToken ct)
    {
        try
        {
            if (excelJob.Type == JobType.Export)
                await ProcessExportAsync(excelJob, ct);
            else
                await ProcessImportAsync(excelJob, ct);
        }
        catch (Exception ex)
        {
            _logger.LogError(ex, "Job {JobId} failed", excelJob.JobId);
            if (_jobs.TryGetValue(excelJob.JobId, out var j))
            {
                j.Status = JobStatus.Failed;
                j.ErrorMessage = ex.Message;
                j.Phase = "Failed";
            }

            using var scope = _services.CreateScope();
            var hub = scope.ServiceProvider.GetRequiredService<IHubContext<ProgressHub>>();
            await hub.SendJobFailed(excelJob.JobId, ex.Message);
        }
    }

    private async Task ProcessExportAsync(ExcelJob excelJob, CancellationToken ct)
    {
        var request = excelJob.ExportRequest!;
        var jobId = excelJob.JobId;
        var sw = Stopwatch.StartNew();

        UpdateJob(jobId, j => { j.Status = JobStatus.Running; j.Phase = "Initializing"; });

        await using var client = ExcelCoreFactory.CreateHighPerformance();
        var outputPath = Path.Combine(GetOutputDir(), $"{jobId}.xlsx");

        var sheets = request.Sheets.Count > 0
            ? request.Sheets.Select(s => new SheetExportConfig
            {
                SheetName = s.SheetName,
                Columns = s.Columns.Select(c => new ColumnDescriptor
                {
                    Name = c.Name,
                    Index = c.Index,
                    DataType = Enum.TryParse<CellType>(c.DataType, true, out var dt) ? dt : CellType.Text
                }).ToList(),
                FreezeFirstRow = s.FreezeFirstRow,
                AutoFilter = s.AutoFilter
            }).ToList()
            : [new SheetExportConfig { SheetName = "Data" }];

        var config = new ExportConfiguration
        {
            OutputPath = outputPath,
            Sheets = sheets,
            EnableProgressTracking = request.EnableProgress,
            JobId = jobId
        };

        var rowsPerSheet = request.RowCount;
        var totalRows = rowsPerSheet * sheets.Count;
        long globalRowCount = 0;

        using var scope = _services.CreateScope();
        var hub = scope.ServiceProvider.GetRequiredService<IHubContext<ProgressHub>>();

        var result = await client.ExportAsync(config, sheetName =>
            GenerateData(sheetName, rowsPerSheet, sheets, () =>
            {
                var current = Interlocked.Increment(ref globalRowCount);
                if (current % 500 == 0)
                {
                    var pct = totalRows > 0 ? (double)current / totalRows * 100 : 0;
                    UpdateJob(jobId, j =>
                    {
                        j.CurrentRecord = current;
                        j.PercentComplete = pct;
                        j.Phase = "Writing";
                    });
                    _ = hub.SendProgress(new ProgressDto
                    {
                        JobId = jobId,
                        Phase = "Writing",
                        CurrentRecord = current,
                        TotalRecords = totalRows,
                        PercentComplete = pct,
                        RecordsPerSecond = current / sw.Elapsed.TotalSeconds,
                        CurrentSheet = _jobs[jobId].CurrentSheet,
                        TotalSheets = sheets.Count,
                        Status = JobStatus.Running
                    });
                }
            }), ct);

        sw.Stop();
        var fi = new FileInfo(outputPath);

        UpdateJob(jobId, j =>
        {
            j.Status = result.Success ? JobStatus.Completed : JobStatus.Failed;
            j.Phase = result.Success ? "Completed" : "Failed";
            j.CurrentRecord = result.TotalRows;
            j.TotalRecords = result.TotalRows;
            j.PercentComplete = 100;
            j.CompletedAt = DateTimeOffset.UtcNow;
            j.DurationMs = sw.Elapsed.TotalMilliseconds;
            j.FileSizeBytes = fi.Exists ? fi.Length : 0;
            j.ErrorMessage = result.ErrorMessage;
        });

        await hub.SendJobCompleted(_jobs[jobId]);
    }

    private async Task ProcessImportAsync(ExcelJob excelJob, CancellationToken ct)
    {
        var jobId = excelJob.JobId;
        var filePath = excelJob.ImportFilePath!;
        var sw = Stopwatch.StartNew();

        UpdateJob(jobId, j => { j.Status = JobStatus.Running; j.Phase = "Reading"; });

        await using var client = ExcelCoreFactory.CreateDefault();
        var importConfig = new ImportConfiguration
        {
            InputPath = filePath,
            AutoDetectSchema = true
        };

        using var scope = _services.CreateScope();
        var hub = scope.ServiceProvider.GetRequiredService<IHubContext<ProgressHub>>();
        long totalRows = 0;

        var result = await client.ImportAsync(importConfig, async (sheetName, schema, rows) =>
        {
            long count = 0;
            await foreach (var row in rows.WithCancellation(ct))
            {
                count++;
                if (count % 500 == 0)
                {
                    var current = Interlocked.Add(ref totalRows, 0) + count;
                    _ = hub.SendProgress(new ProgressDto
                    {
                        JobId = jobId,
                        Phase = "Reading",
                        CurrentRecord = current,
                        Status = JobStatus.Running
                    });
                }
                row.Dispose();
            }
            Interlocked.Add(ref totalRows, count);
            return count;
        }, ct);

        sw.Stop();

        UpdateJob(jobId, j =>
        {
            j.Status = result.Success ? JobStatus.Completed : JobStatus.Failed;
            j.Phase = result.Success ? "Completed" : "Failed";
            j.CurrentRecord = result.TotalRows;
            j.TotalRecords = result.TotalRows;
            j.PercentComplete = 100;
            j.TotalSheets = result.TotalSheets;
            j.CompletedAt = DateTimeOffset.UtcNow;
            j.DurationMs = sw.Elapsed.TotalMilliseconds;
            j.ErrorMessage = result.ErrorMessage;
        });

        await hub.SendJobCompleted(_jobs[jobId]);
    }

    // ── Helpers ─────────────────────────────────────────────────────

    private void UpdateJob(string jobId, Action<JobDto> update)
    {
        if (_jobs.TryGetValue(jobId, out var job))
            update(job);
    }

    private string GetOutputDir()
    {
        var dir = Path.Combine(Path.GetTempPath(), "excelcore_web");
        Directory.CreateDirectory(dir);
        return dir;
    }

    private static async IAsyncEnumerable<RowData> GenerateData(
        string sheetName,
        int rowCount,
        List<SheetExportConfig> sheets,
        Action? onRow = null,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        var sheetCfg = sheets.FirstOrDefault(s => s.SheetName == sheetName);
        var colCount = sheetCfg?.Columns?.Count ?? 5;
        if (colCount == 0) colCount = 5;

        for (int i = 0; i < rowCount; i++)
        {
            ct.ThrowIfCancellationRequested();
            var row = RowData.Create(colCount);
            row.RowIndex = i + 1;

            for (int c = 0; c < colCount; c++)
            {
                row.SetValue(c, c switch
                {
                    0 => CellValue.FromString($"{sheetName}_Row_{i + 1}"),
                    1 => CellValue.FromNumber((i + 1) * 100.0 + c),
                    2 => CellValue.FromDateTime(DateTime.UtcNow.AddDays(-i)),
                    3 => CellValue.FromBoolean(i % 2 == 0),
                    _ => CellValue.FromNumber(Random.Shared.NextDouble() * 10000)
                });
            }

            onRow?.Invoke();
            yield return row;
            if (i % 1000 == 0) await Task.Yield();
        }
    }
}

internal sealed record ExcelJob(string JobId, JobType Type, ExportRequestDto? ExportRequest, string? ImportFilePath);
