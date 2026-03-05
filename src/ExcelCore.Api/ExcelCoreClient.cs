using ExcelCore.Abstractions;
using ExcelCore.Engine;

namespace ExcelCore.Api;

/// <summary>
/// ExcelCore — Public API surface. Thread-safe, async-first, non-blocking.
///
/// This is the ONLY class consumers interact with.
/// All complexity is hidden behind this facade.
///
/// Deployment modes:
///   - Library: new ExcelCoreClient(builder.Build())
///   - Microservice: wrap with gRPC/REST controller
///   - Serverless: wrap with Azure Function / AWS Lambda handler
///   - Container: wrap with ASP.NET Minimal API
///
/// Usage:
///   var client = ExcelCoreClient.CreateDefault();
///   var result = await client.ExportAsync(config, dataSourceFactory);
///   var progress = await client.GetProgressAsync(jobId);
/// </summary>
public sealed class ExcelCoreClient : IAsyncDisposable
{
    private readonly ExcelCoreEngine _engine;
    private readonly IExcelAdapter _adapter;

    public ExcelCoreClient(ExcelCoreEngine engine, IExcelAdapter adapter)
    {
        _engine = engine;
        _adapter = adapter;
    }

    // ─────────────────────────────────────────────
    //  EXPORT API
    // ─────────────────────────────────────────────

    /// <summary>
    /// Create and execute an export job.
    /// Data is streamed from the factory — no full materialization in memory.
    /// </summary>
    /// <param name="config">Export configuration (sheets, output path, options)</param>
    /// <param name="dataSourceFactory">Factory that returns async row stream per sheet name</param>
    /// <param name="ct">Cancellation token</param>
    public Task<ExportResult> ExportAsync(
        ExportConfiguration config,
        Func<string, IAsyncEnumerable<RowData>> dataSourceFactory,
        CancellationToken ct = default)
    {
        return _engine.ExportAsync(config, dataSourceFactory, ct);
    }

    // ─────────────────────────────────────────────
    //  IMPORT API
    // ─────────────────────────────────────────────

    /// <summary>
    /// Stream import: reads Excel file and streams rows to the consumer.
    /// No full file load into memory — streaming O(1) memory.
    /// </summary>
    /// <param name="config">Import configuration</param>
    /// <param name="rowConsumer">Consumer function: (sheetName, schema, rows) → processed count</param>
    /// <param name="ct">Cancellation token</param>
    public Task<ImportResult> ImportAsync(
        ImportConfiguration config,
        Func<string, SchemaDefinition, IAsyncEnumerable<RowData>, Task<long>> rowConsumer,
        CancellationToken ct = default)
    {
        return _engine.ImportAsync(config, rowConsumer, ct);
    }

    // ─────────────────────────────────────────────
    //  PROGRESS API
    // ─────────────────────────────────────────────

    /// <summary>Get current progress snapshot for a job.</summary>
    public ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default)
    {
        return _engine.GetProgressAsync(jobId, ct);
    }

    /// <summary>Subscribe to real-time progress updates (WebSocket/gRPC friendly).</summary>
    public IAsyncEnumerable<ProgressReport> SubscribeProgressAsync(string jobId, CancellationToken ct = default)
    {
        return _engine.SubscribeProgressAsync(jobId, ct);
    }

    // ─────────────────────────────────────────────
    //  LIFECYCLE
    // ─────────────────────────────────────────────

    public async ValueTask DisposeAsync()
    {
        await _adapter.DisposeAsync().ConfigureAwait(false);
    }
}
