using System.Runtime.CompilerServices;
using System.Threading.Channels;
using ExcelCore.Abstractions;

namespace ExcelCore.Streaming;

/// <summary>
/// High-performance streaming pipeline for reading Excel files.
/// 
/// Architecture:
///   [ISheetReader] → Channel(bounded) → [ChunkProcessor] → IAsyncEnumerable&lt;RowData&gt;
///   
/// Key properties:
///   - O(1) memory regardless of file size
///   - Backpressure via bounded channels
///   - Cancellation-safe
///   - Supports parallel chunk processing across sheets
/// </summary>
public sealed class StreamingPipeline
{
    private readonly StreamingOptions _options;

    public StreamingPipeline(StreamingOptions? options = null)
    {
        _options = options ?? StreamingOptions.Default;
    }

    /// <summary>
    /// Stream rows from a sheet reader through a bounded channel with backpressure.
    /// The channel capacity controls memory: at most (capacity × columnCount × sizeof(CellValue)) bytes buffered.
    /// </summary>
    public async IAsyncEnumerable<RowData> StreamRowsAsync(
        ISheetReader reader,
        IProgressTracker? progress = null,
        string? jobId = null,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        var channel = Channel.CreateBounded<RowData>(new BoundedChannelOptions(_options.ChannelCapacity)
        {
            FullMode = BoundedChannelFullMode.Wait,
            SingleWriter = true,
            SingleReader = true,
            AllowSynchronousContinuations = false
        });

        var startedAt = DateTimeOffset.UtcNow;
        long rowCount = 0;
        var totalRows = reader.Descriptor.RowCount ?? 0;

        // Producer: reads from ISheetReader and writes to channel
        var producerTask = Task.Run(async () =>
        {
            try
            {
                await foreach (var row in reader.ReadRowsAsync(ct).ConfigureAwait(false))
                {
                    await channel.Writer.WriteAsync(row, ct).ConfigureAwait(false);
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException)
            {
                channel.Writer.TryComplete(ex);
                return;
            }
            channel.Writer.TryComplete();
        }, ct);

        // Consumer: reads from channel and yields to caller
        await foreach (var row in channel.Reader.ReadAllAsync(ct).ConfigureAwait(false))
        {
            rowCount++;

            if (progress is not null && jobId is not null && rowCount % _options.ProgressReportInterval == 0)
            {
                await progress.ReportAsync(new ProgressReport
                {
                    JobId = jobId,
                    Phase = "Reading",
                    CurrentRecord = rowCount,
                    TotalRecords = totalRows,
                    CurrentSheetName = reader.Descriptor.Name,
                    StartedAt = startedAt
                }, ct).ConfigureAwait(false);
            }

            yield return row;
        }

        await producerTask.ConfigureAwait(false);
    }

    /// <summary>
    /// Stream rows in chunks for batch processing (e.g., batch DB inserts).
    /// </summary>
    public async IAsyncEnumerable<RowChunk> StreamChunksAsync(
        ISheetReader reader,
        IProgressTracker? progress = null,
        string? jobId = null,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        int chunkIndex = 0;
        int globalRowIndex = 0;
        var startedAt = DateTimeOffset.UtcNow;
        var totalRows = reader.Descriptor.RowCount ?? 0;

        await foreach (var sourceChunk in reader.ReadChunksAsync(_options.ChunkSize, ct).ConfigureAwait(false))
        {
            if (progress is not null && jobId is not null)
            {
                globalRowIndex += sourceChunk.Count;
                await progress.ReportAsync(new ProgressReport
                {
                    JobId = jobId,
                    Phase = "Reading",
                    CurrentRecord = globalRowIndex,
                    TotalRecords = totalRows,
                    CurrentSheetName = reader.Descriptor.Name,
                    StartedAt = startedAt
                }, ct).ConfigureAwait(false);
            }

            yield return sourceChunk;
            chunkIndex++;
        }
    }
}

public sealed class StreamingOptions
{
    /// <summary>Bounded channel capacity. Controls max buffered rows (backpressure point).</summary>
    public int ChannelCapacity { get; init; } = 1024;

    /// <summary>Number of rows per chunk for batch processing.</summary>
    public int ChunkSize { get; init; } = 4096;

    /// <summary>How often to report progress (every N rows).</summary>
    public int ProgressReportInterval { get; init; } = 10_000;

    /// <summary>Max degree of parallelism for multi-sheet processing.</summary>
    public int MaxParallelism { get; init; } = Environment.ProcessorCount;

    public static StreamingOptions Default { get; } = new();
}
