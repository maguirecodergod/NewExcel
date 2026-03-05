using System.Collections.Concurrent;
using System.Runtime.CompilerServices;
using System.Threading.Channels;
using ExcelCore.Abstractions;

namespace ExcelCore.Progress;

/// <summary>
/// In-memory progress tracker using Channels for event-driven updates.
/// Supports multiple concurrent subscribers per job (WebSocket push, gRPC stream, etc.).
///
/// Architecture:
///   ReportAsync → ConcurrentDictionary (latest snapshot)
///                → Channel per subscriber (fan-out)
///
/// For distributed scenarios, derive from this and override ReportAsync
/// to publish to Redis/Kafka/SignalR backplane.
/// </summary>
public class InMemoryProgressTracker : IProgressTracker, IDisposable
{
    private readonly ConcurrentDictionary<string, ProgressReport> _snapshots = new();
    private readonly ConcurrentDictionary<string, ConcurrentBag<Channel<ProgressReport>>> _subscribers = new();
    private bool _disposed;

    public ValueTask ReportAsync(ProgressReport report, CancellationToken ct = default)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);

        // Update latest snapshot (lock-free)
        _snapshots.AddOrUpdate(report.JobId, report, (_, _) => report);

        // Fan-out to all subscribers for this job
        if (_subscribers.TryGetValue(report.JobId, out var channels))
        {
            foreach (var channel in channels)
            {
                // TryWrite is non-blocking; if subscriber is slow, we drop (latest-wins semantics)
                channel.Writer.TryWrite(report);
            }
        }

        // Clean up completed jobs' subscribers
        if (report.State is ProgressState.Completed or ProgressState.Failed or ProgressState.Cancelled)
        {
            if (_subscribers.TryRemove(report.JobId, out var completedChannels))
            {
                foreach (var ch in completedChannels)
                {
                    ch.Writer.TryComplete();
                }
            }
        }

        return ValueTask.CompletedTask;
    }

    public ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default)
    {
        _snapshots.TryGetValue(jobId, out var report);
        return ValueTask.FromResult(report);
    }

    public async IAsyncEnumerable<ProgressReport> SubscribeAsync(
        string jobId,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        var channel = Channel.CreateBounded<ProgressReport>(new BoundedChannelOptions(64)
        {
            FullMode = BoundedChannelFullMode.DropOldest,
            SingleWriter = false,
            SingleReader = true
        });

        var bag = _subscribers.GetOrAdd(jobId, _ => []);
        bag.Add(channel);

        // Yield current snapshot immediately if available
        if (_snapshots.TryGetValue(jobId, out var current))
        {
            yield return current;
        }

        await foreach (var report in channel.Reader.ReadAllAsync(ct).ConfigureAwait(false))
        {
            yield return report;

            if (report.State is ProgressState.Completed or ProgressState.Failed or ProgressState.Cancelled)
            {
                yield break;
            }
        }
    }

    /// <summary>Remove all progress data for a job.</summary>
    public void ClearJob(string jobId)
    {
        _snapshots.TryRemove(jobId, out _);
        if (_subscribers.TryRemove(jobId, out var channels))
        {
            foreach (var ch in channels) ch.Writer.TryComplete();
        }
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        foreach (var kvp in _subscribers)
        {
            foreach (var ch in kvp.Value) ch.Writer.TryComplete();
        }
        _subscribers.Clear();
        _snapshots.Clear();
        GC.SuppressFinalize(this);
    }
}

/// <summary>
/// Aggregates progress from multiple sub-jobs (e.g., multiple sheets) into a single composite progress.
/// Useful for distributed processing where each worker reports independently.
/// </summary>
public sealed class CompositeProgressTracker : IProgressTracker
{
    private readonly IProgressTracker _inner;
    private readonly string _parentJobId;
    private readonly ConcurrentDictionary<string, ProgressReport> _subJobSnapshots = new();
    private readonly int _totalSubJobs;

    public CompositeProgressTracker(IProgressTracker inner, string parentJobId, int totalSubJobs)
    {
        _inner = inner;
        _parentJobId = parentJobId;
        _totalSubJobs = totalSubJobs;
    }

    public async ValueTask ReportAsync(ProgressReport report, CancellationToken ct = default)
    {
        _subJobSnapshots.AddOrUpdate(report.JobId, report, (_, _) => report);

        // Forward to inner tracker
        await _inner.ReportAsync(report, ct).ConfigureAwait(false);

        // Compute aggregate
        long totalRecords = 0, currentRecords = 0;
        int completedJobs = 0;
        var earliest = DateTimeOffset.MaxValue;

        foreach (var sub in _subJobSnapshots.Values)
        {
            totalRecords += sub.TotalRecords;
            currentRecords += sub.CurrentRecord;
            if (sub.StartedAt < earliest) earliest = sub.StartedAt;
            if (sub.State is ProgressState.Completed or ProgressState.Failed) completedJobs++;
        }

        var aggregateState = completedJobs >= _totalSubJobs ? ProgressState.Completed : ProgressState.Running;

        await _inner.ReportAsync(new ProgressReport
        {
            JobId = _parentJobId,
            Phase = "Aggregate",
            CurrentRecord = currentRecords,
            TotalRecords = totalRecords,
            TotalSheets = _totalSubJobs,
            CurrentSheet = completedJobs,
            StartedAt = earliest == DateTimeOffset.MaxValue ? DateTimeOffset.UtcNow : earliest,
            State = aggregateState
        }, ct).ConfigureAwait(false);
    }

    public ValueTask<ProgressReport?> GetProgressAsync(string jobId, CancellationToken ct = default)
        => _inner.GetProgressAsync(jobId, ct);

    public IAsyncEnumerable<ProgressReport> SubscribeAsync(string jobId, CancellationToken ct = default)
        => _inner.SubscribeAsync(jobId, ct);
}
