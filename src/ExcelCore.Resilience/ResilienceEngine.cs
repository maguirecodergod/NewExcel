using System.Collections.Concurrent;
using ExcelCore.Abstractions;

namespace ExcelCore.Resilience;

/// <summary>
/// Retry policy with exponential backoff and jitter.
/// Designed for transient failures: IO errors, temp file locks, network blips.
/// </summary>
public sealed class RetryPolicy : IResiliencePolicy
{
    private readonly RetryOptions _options;

    public RetryPolicy(RetryOptions? options = null)
    {
        _options = options ?? RetryOptions.Default;
    }

    public async Task<T> ExecuteAsync<T>(Func<CancellationToken, Task<T>> action, CancellationToken ct = default)
    {
        int attempt = 0;
        while (true)
        {
            try
            {
                return await action(ct).ConfigureAwait(false);
            }
            catch (Exception ex) when (attempt < _options.MaxRetries && IsTransient(ex) && !ct.IsCancellationRequested)
            {
                attempt++;
                var delay = ComputeDelay(attempt);
                await Task.Delay(delay, ct).ConfigureAwait(false);
            }
        }
    }

    public async Task ExecuteAsync(Func<CancellationToken, Task> action, CancellationToken ct = default)
    {
        await ExecuteAsync<object?>(async token =>
        {
            await action(token).ConfigureAwait(false);
            return null;
        }, ct).ConfigureAwait(false);
    }

    private TimeSpan ComputeDelay(int attempt)
    {
        // Exponential backoff with jitter:  base * 2^attempt + random(0, jitter)
        var baseDelay = _options.BaseDelay.TotalMilliseconds * Math.Pow(2, attempt - 1);
        var jitter = Random.Shared.NextDouble() * _options.JitterMaxMs;
        var totalMs = Math.Min(baseDelay + jitter, _options.MaxDelay.TotalMilliseconds);
        return TimeSpan.FromMilliseconds(totalMs);
    }

    private static bool IsTransient(Exception ex) => ex is
        IOException or
        TimeoutException or
        UnauthorizedAccessException or
        InvalidOperationException;
}

public sealed class RetryOptions
{
    public int MaxRetries { get; init; } = 3;
    public TimeSpan BaseDelay { get; init; } = TimeSpan.FromMilliseconds(200);
    public TimeSpan MaxDelay { get; init; } = TimeSpan.FromSeconds(30);
    public double JitterMaxMs { get; init; } = 100;

    public static RetryOptions Default { get; } = new();
}

/// <summary>
/// In-memory checkpoint store for resumable processing.
/// For distributed scenarios, implement ICheckpointStore with Redis/DB backend.
/// </summary>
public sealed class InMemoryCheckpointStore : ICheckpointStore
{
    private readonly ConcurrentDictionary<string, ProcessingCheckpoint> _checkpoints = new();

    public ValueTask SaveAsync(ProcessingCheckpoint checkpoint, CancellationToken ct = default)
    {
        var key = $"{checkpoint.JobId}::{checkpoint.SheetName}";
        _checkpoints[key] = checkpoint;
        return ValueTask.CompletedTask;
    }

    public ValueTask<ProcessingCheckpoint?> LoadAsync(string jobId, string sheetName, CancellationToken ct = default)
    {
        var key = $"{jobId}::{sheetName}";
        _checkpoints.TryGetValue(key, out var checkpoint);
        return ValueTask.FromResult(checkpoint);
    }

    public ValueTask DeleteAsync(string jobId, CancellationToken ct = default)
    {
        var keysToRemove = _checkpoints.Keys.Where(k => k.StartsWith($"{jobId}::", StringComparison.Ordinal)).ToList();
        foreach (var key in keysToRemove)
        {
            _checkpoints.TryRemove(key, out _);
        }
        return ValueTask.CompletedTask;
    }
}
