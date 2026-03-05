namespace ExcelCore.Abstractions;

/// <summary>
/// Progress tracking abstraction. Supports local, distributed, and real-time push scenarios.
/// </summary>
public interface IProgressTracker
{
    /// <summary>Report progress for a specific job.</summary>
    ValueTask ReportAsync(ProgressReport report, CancellationToken ct = default);

    /// <summary>Get current progress for a job.</summary>
    ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default);

    /// <summary>Subscribe to progress updates as an async stream.</summary>
    IAsyncEnumerable<ProgressReport> SubscribeAsync(string jobId, CancellationToken ct = default);
}

/// <summary>
/// Immutable progress snapshot.
/// </summary>
public sealed record ProgressReport
{
    public required string JobId { get; init; }
    public required string Phase { get; init; }
    public long CurrentRecord { get; init; }
    public long TotalRecords { get; init; }
    public int CurrentSheet { get; init; }
    public int TotalSheets { get; init; }
    public string? CurrentSheetName { get; init; }
    public DateTimeOffset StartedAt { get; init; }
    public DateTimeOffset Timestamp { get; init; } = DateTimeOffset.UtcNow;
    public ProgressState State { get; init; } = ProgressState.Running;
    public string? ErrorMessage { get; init; }
    public IReadOnlyDictionary<string, object>? Metadata { get; init; }

    /// <summary>Percent complete: (CurrentRecord / TotalRecords) * 100</summary>
    public double PercentComplete => TotalRecords > 0
        ? Math.Min(100.0, (double)CurrentRecord / TotalRecords * 100.0)
        : 0;

    /// <summary>
    /// ETA estimate based on elapsed time and records processed.
    /// Formula: ETA = (ElapsedTime / CurrentRecord) * (TotalRecords - CurrentRecord)
    /// </summary>
    public TimeSpan? EstimatedTimeRemaining
    {
        get
        {
            if (CurrentRecord <= 0 || TotalRecords <= 0) return null;
            var elapsed = Timestamp - StartedAt;
            if (elapsed.TotalMilliseconds <= 0) return null;
            var msPerRecord = elapsed.TotalMilliseconds / CurrentRecord;
            var remaining = (TotalRecords - CurrentRecord) * msPerRecord;
            return TimeSpan.FromMilliseconds(remaining);
        }
    }

    /// <summary>Records per second throughput.</summary>
    public double RecordsPerSecond
    {
        get
        {
            var elapsed = (Timestamp - StartedAt).TotalSeconds;
            return elapsed > 0 ? CurrentRecord / elapsed : 0;
        }
    }
}

public enum ProgressState : byte
{
    Pending = 0,
    Running = 1,
    Paused = 2,
    Completed = 3,
    Failed = 4,
    Cancelled = 5
}
