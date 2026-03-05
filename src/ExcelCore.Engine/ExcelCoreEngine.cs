using System.Diagnostics;
using System.Runtime.CompilerServices;
using ExcelCore.Abstractions;
using ExcelCore.Streaming;

namespace ExcelCore.Engine;

/// <summary>
/// Core orchestration engine. Coordinates adapter, streaming, progress, schema, resilience.
///
/// This is the central coordinator — it does NOT contain business logic.
/// It wires the subsystems together and manages job lifecycle.
///
/// Architecture:
///   ExcelCoreEngine
///     ├── IExcelAdapter (pluggable: OpenXML, ClosedXML, EPPlus)
///     ├── StreamingPipeline (bounded channel + backpressure)
///     ├── StreamingExportPipeline (bounded write + flush control)
///     ├── IProgressTracker (in-memory / distributed)
///     ├── IResiliencePolicy (retry + checkpoint)
///     ├── IStylePool (dedup styles)
///     ├── ISchemaDetector (auto-detect)
///     └── ITemplateEngine (precompiled templates)
/// </summary>
public sealed class ExcelCoreEngine
{
    private readonly IExcelAdapter _adapter;
    private readonly IProgressTracker _progress;
    private readonly IResiliencePolicy _resilience;
    private readonly ICheckpointStore _checkpointStore;
    private readonly IStylePool _stylePool;
    private readonly ISchemaDetector _schemaDetector;
    private readonly ITemplateEngine? _templateEngine;
    private readonly StreamingOptions _streamingOptions;

    public ExcelCoreEngine(
        IExcelAdapter adapter,
        IProgressTracker progress,
        IResiliencePolicy resilience,
        ICheckpointStore checkpointStore,
        IStylePool stylePool,
        ISchemaDetector schemaDetector,
        ITemplateEngine? templateEngine = null,
        StreamingOptions? streamingOptions = null)
    {
        _adapter = adapter;
        _progress = progress;
        _resilience = resilience;
        _checkpointStore = checkpointStore;
        _stylePool = stylePool;
        _schemaDetector = schemaDetector;
        _templateEngine = templateEngine;
        _streamingOptions = streamingOptions ?? StreamingOptions.Default;
    }

    /// <summary>
    /// Export data to Excel file with streaming writes.
    /// Supports multi-sheet, progress tracking, and resilience.
    /// </summary>
    public async Task<ExportResult> ExportAsync(
        ExportConfiguration config,
        Func<string, IAsyncEnumerable<RowData>> dataSourceFactory,
        CancellationToken ct = default)
    {
        var jobId = config.JobId ?? Guid.NewGuid().ToString("N");
        var sw = Stopwatch.StartNew();
        var sheetResults = new List<SheetExportResult>();
        long totalRows = 0;

        try
        {
            await _progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Initializing",
                TotalSheets = config.Sheets.Count,
                StartedAt = DateTimeOffset.UtcNow,
                State = ProgressState.Running
            }, ct).ConfigureAwait(false);

            await using var fileStream = new FileStream(config.OutputPath, FileMode.Create,
                FileAccess.ReadWrite, FileShare.None, bufferSize: 81920, useAsync: true);

            IWorkbookWriter workbookWriter;
            if (config.TemplateId is not null && _templateEngine is not null)
            {
                workbookWriter = await _templateEngine.CreateFromTemplateAsync(
                    config.TemplateId, fileStream, ct).ConfigureAwait(false);
            }
            else
            {
                workbookWriter = await _adapter.OpenWriteAsync(fileStream, ct).ConfigureAwait(false);
            }

            await using (workbookWriter)
            {
                var exportPipeline = new StreamingExportPipeline(_streamingOptions);

                for (int i = 0; i < config.Sheets.Count; i++)
                {
                    var sheetConfig = config.Sheets[i];
                    var sheetSw = Stopwatch.StartNew();

                    try
                    {
                        var descriptor = new SheetDescriptor
                        {
                            Name = sheetConfig.SheetName,
                            Index = i,
                            Columns = sheetConfig.Columns
                        };

                        var sheetWriter = await workbookWriter.CreateSheetAsync(descriptor, ct).ConfigureAwait(false);
                        var dataSource = dataSourceFactory(sheetConfig.SheetName);

                        // Write header row if columns defined
                        if (sheetConfig.Columns is { Count: > 0 })
                        {
                            var headerRow = RowData.Create(sheetConfig.Columns.Count);
                            headerRow.RowIndex = 0;
                            for (int c = 0; c < sheetConfig.Columns.Count; c++)
                            {
                                headerRow.SetValue(c, CellValue.FromString(sheetConfig.Columns[c].Name));
                            }
                            await sheetWriter.WriteRowAsync(headerRow, ct).ConfigureAwait(false);
                            headerRow.Dispose();
                        }

                        var sheetRows = await exportPipeline.WriteAsync(
                            sheetWriter, dataSource, _progress, jobId, ct: ct).ConfigureAwait(false);

                        totalRows += sheetRows;
                        sheetSw.Stop();

                        sheetResults.Add(new SheetExportResult
                        {
                            SheetName = sheetConfig.SheetName,
                            RowCount = sheetRows,
                            Duration = sheetSw.Elapsed,
                            Success = true
                        });
                    }
                    catch (Exception ex) when (ex is not OperationCanceledException)
                    {
                        sheetSw.Stop();
                        sheetResults.Add(new SheetExportResult
                        {
                            SheetName = sheetConfig.SheetName,
                            Duration = sheetSw.Elapsed,
                            Success = false,
                            ErrorMessage = ex.Message
                        });
                    }
                }

                await workbookWriter.FinalizeAsync(ct).ConfigureAwait(false);
            }

            sw.Stop();

            var fileInfo = new FileInfo(config.OutputPath);

            await _progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Completed",
                CurrentRecord = totalRows,
                TotalRecords = totalRows,
                TotalSheets = config.Sheets.Count,
                CurrentSheet = config.Sheets.Count,
                StartedAt = DateTimeOffset.UtcNow.Subtract(sw.Elapsed),
                State = ProgressState.Completed
            }, ct).ConfigureAwait(false);

            return new ExportResult
            {
                JobId = jobId,
                OutputPath = config.OutputPath,
                TotalRows = totalRows,
                TotalSheets = config.Sheets.Count,
                FileSizeBytes = fileInfo.Length,
                Duration = sw.Elapsed,
                Success = true,
                SheetResults = sheetResults
            };
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            sw.Stop();

            await _progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Failed",
                StartedAt = DateTimeOffset.UtcNow.Subtract(sw.Elapsed),
                State = ProgressState.Failed,
                ErrorMessage = ex.Message
            }, ct).ConfigureAwait(false);

            return new ExportResult
            {
                JobId = jobId,
                OutputPath = config.OutputPath,
                Duration = sw.Elapsed,
                Success = false,
                ErrorMessage = ex.Message,
                SheetResults = sheetResults
            };
        }
    }

    /// <summary>
    /// Import data from Excel file with streaming reads.
    /// Returns an async stream of rows per sheet for consumer to process.
    /// </summary>
    public async Task<ImportResult> ImportAsync(
        ImportConfiguration config,
        Func<string, SchemaDefinition, IAsyncEnumerable<RowData>, Task<long>> rowConsumer,
        CancellationToken ct = default)
    {
        var jobId = config.JobId ?? Guid.NewGuid().ToString("N");
        var sw = Stopwatch.StartNew();
        var sheetResults = new List<SheetImportResult>();
        long totalRows = 0;

        try
        {
            await using var fileStream = new FileStream(config.InputPath, FileMode.Open,
                FileAccess.Read, FileShare.Read, bufferSize: 81920, useAsync: true);

            await using var workbookReader = await _adapter.OpenReadAsync(fileStream, ct).ConfigureAwait(false);
            var sheets = await workbookReader.GetSheetsAsync(ct).ConfigureAwait(false);

            // Filter sheets
            var sheetsToProcess = FilterSheets(sheets, config);

            await _progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Reading",
                TotalSheets = sheetsToProcess.Count,
                StartedAt = DateTimeOffset.UtcNow,
                State = ProgressState.Running
            }, ct).ConfigureAwait(false);

            var pipeline = new StreamingPipeline(_streamingOptions);

            for (int i = 0; i < sheetsToProcess.Count; i++)
            {
                var sheetDesc = sheetsToProcess[i];
                var sheetSw = Stopwatch.StartNew();

                try
                {
                    await using var sheetReader = await workbookReader.OpenSheetAsync(
                        sheetDesc.Index, ct).ConfigureAwait(false);

                    // Auto-detect schema if enabled
                    SchemaDefinition schema;
                    if (config.AutoDetectSchema)
                    {
                        // We need a separate reader for schema detection
                        await using var schemaReader = await workbookReader.OpenSheetAsync(
                            sheetDesc.Index, ct).ConfigureAwait(false);
                        schema = await _schemaDetector.DetectAsync(schemaReader, ct: ct).ConfigureAwait(false);
                    }
                    else
                    {
                        schema = new SchemaDefinition
                        {
                            SchemaId = $"default_{sheetDesc.Name}",
                            Columns = []
                        };
                    }

                    // Stream rows through pipeline with backpressure
                    var rows = pipeline.StreamRowsAsync(sheetReader, _progress, jobId, ct);

                    // Skip header rows
                    var dataRows = SkipRows(rows, config.DataStartRowIndex, ct);

                    // Apply row limit if configured
                    if (config.MaxRowsToRead.HasValue)
                    {
                        dataRows = TakeRows(dataRows, config.MaxRowsToRead.Value, ct);
                    }

                    // Save checkpoint periodically
                    var checkpointedRows = WithCheckpointing(dataRows, jobId, sheetDesc.Name, ct);

                    var consumed = await rowConsumer(sheetDesc.Name, schema, checkpointedRows)
                        .ConfigureAwait(false);

                    totalRows += consumed;
                    sheetSw.Stop();

                    sheetResults.Add(new SheetImportResult
                    {
                        SheetName = sheetDesc.Name,
                        RowCount = consumed,
                        Duration = sheetSw.Elapsed,
                        Success = true,
                        DetectedSchema = schema
                    });
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    sheetSw.Stop();
                    sheetResults.Add(new SheetImportResult
                    {
                        SheetName = sheetDesc.Name,
                        Duration = sheetSw.Elapsed,
                        Success = false,
                        ErrorMessage = ex.Message
                    });
                }
            }

            sw.Stop();

            await _progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Completed",
                CurrentRecord = totalRows,
                TotalRecords = totalRows,
                TotalSheets = sheetsToProcess.Count,
                CurrentSheet = sheetsToProcess.Count,
                StartedAt = DateTimeOffset.UtcNow.Subtract(sw.Elapsed),
                State = ProgressState.Completed
            }, ct).ConfigureAwait(false);

            // Clean up checkpoints
            await _checkpointStore.DeleteAsync(jobId, ct).ConfigureAwait(false);

            return new ImportResult
            {
                JobId = jobId,
                InputPath = config.InputPath,
                TotalRows = totalRows,
                TotalSheets = sheetsToProcess.Count,
                Duration = sw.Elapsed,
                Success = true,
                SheetResults = sheetResults
            };
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            sw.Stop();
            return new ImportResult
            {
                JobId = jobId,
                InputPath = config.InputPath,
                Duration = sw.Elapsed,
                Success = false,
                ErrorMessage = ex.Message,
                SheetResults = sheetResults
            };
        }
    }

    /// <summary>Get progress for a specific job.</summary>
    public ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default)
        => _progress.GetProgressAsync(jobId, ct);

    /// <summary>Subscribe to real-time progress updates.</summary>
    public IAsyncEnumerable<ProgressReport> SubscribeProgressAsync(string jobId, CancellationToken ct = default)
        => _progress.SubscribeAsync(jobId, ct);

    private static IReadOnlyList<SheetDescriptor> FilterSheets(
        IReadOnlyList<SheetDescriptor> allSheets,
        ImportConfiguration config)
    {
        if (config.SheetNames is { Count: > 0 })
        {
            var nameSet = new HashSet<string>(config.SheetNames, StringComparer.OrdinalIgnoreCase);
            return allSheets.Where(s => nameSet.Contains(s.Name)).ToList();
        }

        if (config.SheetIndices is { Count: > 0 })
        {
            var indexSet = new HashSet<int>(config.SheetIndices);
            return allSheets.Where(s => indexSet.Contains(s.Index)).ToList();
        }

        return allSheets;
    }

    private static async IAsyncEnumerable<RowData> SkipRows(
        IAsyncEnumerable<RowData> rows, int skipCount, [EnumeratorCancellation] CancellationToken ct = default)
    {
        int skipped = 0;
        await foreach (var row in rows.WithCancellation(ct).ConfigureAwait(false))
        {
            if (skipped < skipCount)
            {
                skipped++;
                row.Dispose();
                continue;
            }
            yield return row;
        }
    }

    private static async IAsyncEnumerable<RowData> TakeRows(
        IAsyncEnumerable<RowData> rows, long maxRows, [EnumeratorCancellation] CancellationToken ct = default)
    {
        long taken = 0;
        await foreach (var row in rows.WithCancellation(ct).ConfigureAwait(false))
        {
            if (taken >= maxRows)
            {
                row.Dispose();
                yield break;
            }
            taken++;
            yield return row;
        }
    }

    private async IAsyncEnumerable<RowData> WithCheckpointing(
        IAsyncEnumerable<RowData> rows,
        string jobId,
        string sheetName,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        long rowCount = 0;
        await foreach (var row in rows.WithCancellation(ct).ConfigureAwait(false))
        {
            rowCount++;
            if (rowCount % 100_000 == 0) // Checkpoint every 100K rows
            {
                await _checkpointStore.SaveAsync(new ProcessingCheckpoint
                {
                    JobId = jobId,
                    SheetName = sheetName,
                    LastProcessedRow = rowCount
                }, ct).ConfigureAwait(false);
            }
            yield return row;
        }
    }
}

/// <summary>
/// Builder for ExcelCoreEngine with fluent API.
/// </summary>
public sealed class ExcelCoreEngineBuilder
{
    private IExcelAdapter? _adapter;
    private IProgressTracker? _progress;
    private IResiliencePolicy? _resilience;
    private ICheckpointStore? _checkpointStore;
    private IStylePool? _stylePool;
    private ISchemaDetector? _schemaDetector;
    private ITemplateEngine? _templateEngine;
    private StreamingOptions? _streamingOptions;

    public ExcelCoreEngineBuilder WithAdapter(IExcelAdapter adapter) { _adapter = adapter; return this; }
    public ExcelCoreEngineBuilder WithProgressTracker(IProgressTracker progress) { _progress = progress; return this; }
    public ExcelCoreEngineBuilder WithResilience(IResiliencePolicy resilience) { _resilience = resilience; return this; }
    public ExcelCoreEngineBuilder WithCheckpointStore(ICheckpointStore store) { _checkpointStore = store; return this; }
    public ExcelCoreEngineBuilder WithStylePool(IStylePool stylePool) { _stylePool = stylePool; return this; }
    public ExcelCoreEngineBuilder WithSchemaDetector(ISchemaDetector detector) { _schemaDetector = detector; return this; }
    public ExcelCoreEngineBuilder WithTemplateEngine(ITemplateEngine? engine) { _templateEngine = engine; return this; }
    public ExcelCoreEngineBuilder WithStreamingOptions(StreamingOptions? options) { _streamingOptions = options; return this; }

    public ExcelCoreEngine Build()
    {
        return new ExcelCoreEngine(
            _adapter ?? throw new InvalidOperationException("Adapter is required"),
            _progress ?? new NullProgressTracker(),
            _resilience ?? new NullResiliencePolicy(),
            _checkpointStore ?? new NullCheckpointStore(),
            _stylePool ?? throw new InvalidOperationException("StylePool is required"),
            _schemaDetector ?? throw new InvalidOperationException("SchemaDetector is required"),
            _templateEngine,
            _streamingOptions
        );
    }
}

// Null object implementations for optional dependencies
internal sealed class NullProgressTracker : IProgressTracker
{
    public ValueTask ReportAsync(ProgressReport report, CancellationToken ct = default) => ValueTask.CompletedTask;
    public ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default) => ValueTask.FromResult<ProgressReport?>(null);
    public async IAsyncEnumerable<ProgressReport> SubscribeAsync(string jobId, [EnumeratorCancellation] CancellationToken ct = default) { await Task.CompletedTask; yield break; }
}

internal sealed class NullResiliencePolicy : IResiliencePolicy
{
    public Task<T> ExecuteAsync<T>(Func<CancellationToken, Task<T>> action, CancellationToken ct = default) => action(ct);
    public Task ExecuteAsync(Func<CancellationToken, Task> action, CancellationToken ct = default) => action(ct);
}

internal sealed class NullCheckpointStore : ICheckpointStore
{
    public ValueTask SaveAsync(ProcessingCheckpoint checkpoint, CancellationToken ct = default) => ValueTask.CompletedTask;
    public ValueTask<ProcessingCheckpoint?> LoadAsync(string jobId, string sheetName, CancellationToken ct = default) => ValueTask.FromResult<ProcessingCheckpoint?>(null);
    public ValueTask DeleteAsync(string jobId, CancellationToken ct = default) => ValueTask.CompletedTask;
}
