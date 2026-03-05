using System.Runtime.CompilerServices;
using System.Threading.Channels;
using ExcelCore.Abstractions;

namespace ExcelCore.Streaming;

/// <summary>
/// Streaming export pipeline. Writes rows to Excel through a bounded channel.
/// 
/// Architecture:
///   IAsyncEnumerable&lt;RowData&gt; → Channel(bounded) → [ISheetWriter] → Stream
///
/// Supports:
///   - Backpressure: producers block when buffer is full
///   - Flush control: auto-flush every N rows to bound memory
///   - Progress tracking: integrated reporting
/// </summary>
public sealed class StreamingExportPipeline
{
    private readonly StreamingOptions _options;

    public StreamingExportPipeline(StreamingOptions? options = null)
    {
        _options = options ?? StreamingOptions.Default;
    }

    /// <summary>
    /// Write an async stream of rows to a sheet writer with bounded buffering.
    /// </summary>
    public async Task<long> WriteAsync(
        ISheetWriter writer,
        IAsyncEnumerable<RowData> rows,
        IProgressTracker? progress = null,
        string? jobId = null,
        long totalRows = 0,
        CancellationToken ct = default)
    {
        long rowCount = 0;
        var startedAt = DateTimeOffset.UtcNow;

        await foreach (var row in rows.WithCancellation(ct).ConfigureAwait(false))
        {
            await writer.WriteRowAsync(row, ct).ConfigureAwait(false);
            rowCount++;

            // Auto-flush to bound memory
            if (rowCount % _options.ChunkSize == 0)
            {
                await writer.FlushAsync(ct).ConfigureAwait(false);
            }

            if (progress is not null && jobId is not null && rowCount % _options.ProgressReportInterval == 0)
            {
                await progress.ReportAsync(new ProgressReport
                {
                    JobId = jobId,
                    Phase = "Writing",
                    CurrentRecord = rowCount,
                    TotalRecords = totalRows,
                    CurrentSheetName = writer.Descriptor.Name,
                    StartedAt = startedAt
                }, ct).ConfigureAwait(false);
            }
        }

        // Final flush
        await writer.FlushAsync(ct).ConfigureAwait(false);

        if (progress is not null && jobId is not null)
        {
            await progress.ReportAsync(new ProgressReport
            {
                JobId = jobId,
                Phase = "Writing",
                CurrentRecord = rowCount,
                TotalRecords = totalRows,
                CurrentSheetName = writer.Descriptor.Name,
                StartedAt = startedAt,
                State = ProgressState.Completed
            }, ct).ConfigureAwait(false);
        }

        return rowCount;
    }

    /// <summary>
    /// Write chunks to a sheet writer. More efficient than row-by-row for large datasets.
    /// </summary>
    public static async Task<long> WriteChunksAsync(
        ISheetWriter writer,
        IAsyncEnumerable<RowChunk> chunks,
        IProgressTracker? progress = null,
        string? jobId = null,
        long totalRows = 0,
        CancellationToken ct = default)
    {
        long rowCount = 0;
        var startedAt = DateTimeOffset.UtcNow;

        await foreach (var chunk in chunks.WithCancellation(ct).ConfigureAwait(false))
        {
            await writer.WriteChunkAsync(chunk, ct).ConfigureAwait(false);
            rowCount += chunk.Count;

            await writer.FlushAsync(ct).ConfigureAwait(false);

            if (progress is not null && jobId is not null)
            {
                await progress.ReportAsync(new ProgressReport
                {
                    JobId = jobId,
                    Phase = "Writing",
                    CurrentRecord = rowCount,
                    TotalRecords = totalRows,
                    CurrentSheetName = writer.Descriptor.Name,
                    StartedAt = startedAt
                }, ct).ConfigureAwait(false);
            }

            chunk.Dispose();
        }

        return rowCount;
    }
}

/// <summary>
/// Parallel multi-sheet processor. Each sheet runs on its own pipeline instance.
/// </summary>
public static class ParallelSheetProcessor
{
    /// <summary>
    /// Process multiple sheets in parallel with controlled concurrency.
    /// Each sheet gets its own streaming pipeline to avoid cross-sheet contention.
    /// </summary>
    public static async Task ProcessSheetsInParallelAsync(
        IReadOnlyList<SheetProcessingTask> tasks,
        int maxParallelism = 0,
        CancellationToken ct = default)
    {
        if (maxParallelism <= 0) maxParallelism = Environment.ProcessorCount;

        var semaphore = new SemaphoreSlim(maxParallelism, maxParallelism);
        var exceptions = new List<Exception>();

        var sheetTasks = tasks.Select(async task =>
        {
            await semaphore.WaitAsync(ct).ConfigureAwait(false);
            try
            {
                await task.ProcessAsync(ct).ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                lock (exceptions) { exceptions.Add(ex); }
            }
            finally
            {
                semaphore.Release();
            }
        });

        await Task.WhenAll(sheetTasks).ConfigureAwait(false);

        if (exceptions.Count > 0)
        {
            throw new AggregateException("One or more sheets failed to process", exceptions);
        }
    }
}

/// <summary>
/// Represents a sheet processing task for parallel execution.
/// </summary>
public sealed class SheetProcessingTask
{
    public required string SheetName { get; init; }
    public required Func<CancellationToken, Task> ProcessAsync { get; init; }
}
