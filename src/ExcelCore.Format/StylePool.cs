using System.Collections.Concurrent;
using ExcelCore.Abstractions;

namespace ExcelCore.Format;

/// <summary>
/// Thread-safe style pool with deduplication.
/// Excel has a practical limit of ~64K unique cell formats (XF records).
/// This pool ensures identical style definitions share a single ID,
/// dramatically reducing the number of unique styles in the output file.
///
/// Implementation: ConcurrentDictionary keyed by style content hash.
/// Two identical CellStyle records → same pool key → same style ID.
/// </summary>
public sealed class StylePool : IStylePool
{
    private readonly ConcurrentDictionary<string, StyleEntry> _pool = new();
    private int _nextId;

    public int Count => _pool.Count;

    public string Register(CellStyle style)
    {
        var key = style.ComputePoolKey();
        var entry = _pool.GetOrAdd(key, _ => new StyleEntry
        {
            Id = $"s{Interlocked.Increment(ref _nextId)}",
            Style = style
        });
        return entry.Id;
    }

    public CellStyle? GetStyle(string styleId)
    {
        foreach (var entry in _pool.Values)
        {
            if (entry.Id == styleId) return entry.Style;
        }
        return null;
    }

    public IEnumerable<(string Id, CellStyle Style)> GetAll()
    {
        foreach (var entry in _pool.Values)
        {
            yield return (entry.Id, entry.Style);
        }
    }

    public void Clear()
    {
        _pool.Clear();
        Interlocked.Exchange(ref _nextId, 0);
    }

    private sealed class StyleEntry
    {
        public required string Id { get; init; }
        public required CellStyle Style { get; init; }
    }
}

/// <summary>
/// Shared string table for string deduplication in Excel output.
/// Excel stores strings in a shared table and references them by index.
/// This dramatically reduces file size when many cells contain the same string.
/// </summary>
public sealed class SharedStringTable
{
    private readonly ConcurrentDictionary<string, int> _table = new();
    private int _nextIndex;

    public int Count => _table.Count;

    /// <summary>Get or add a string to the shared table. Returns the index.</summary>
    public int GetOrAdd(string value)
    {
        return _table.GetOrAdd(value, _ => Interlocked.Increment(ref _nextIndex) - 1);
    }

    /// <summary>Check if a string exists in the table.</summary>
    public bool Contains(string value) => _table.ContainsKey(value);

    /// <summary>Get all strings in index order for writing the SST.</summary>
    public IReadOnlyList<string> GetAllOrdered()
    {
        var result = new string[_table.Count];
        foreach (var kvp in _table)
        {
            if (kvp.Value < result.Length)
                result[kvp.Value] = kvp.Key;
        }
        return result;
    }

    public void Clear()
    {
        _table.Clear();
        Interlocked.Exchange(ref _nextIndex, 0);
    }
}

/// <summary>
/// Number format cache. Predefined + custom formats, indexed for fast lookup.
/// </summary>
public sealed class NumberFormatTable
{
    private readonly ConcurrentDictionary<string, int> _formats = new();
    private int _nextCustomId = 164; // Custom formats start at 164 per OOXML spec

    // Built-in format IDs (partial list, per ECMA-376)
    private static readonly Dictionary<string, int> BuiltInFormats = new()
    {
        ["General"] = 0,
        ["0"] = 1,
        ["0.00"] = 2,
        ["#,##0"] = 3,
        ["#,##0.00"] = 4,
        ["0%"] = 9,
        ["0.00%"] = 10,
        ["0.00E+00"] = 11,
        ["mm-dd-yy"] = 14,
        ["d-mmm-yy"] = 15,
        ["d-mmm"] = 16,
        ["mmm-yy"] = 17,
        ["h:mm AM/PM"] = 18,
        ["h:mm:ss AM/PM"] = 19,
        ["h:mm"] = 20,
        ["h:mm:ss"] = 21,
        ["m/d/yy h:mm"] = 22,
        ["@"] = 49
    };

    public int GetOrAdd(string format)
    {
        if (BuiltInFormats.TryGetValue(format, out var builtInId))
            return builtInId;

        return _formats.GetOrAdd(format, _ => Interlocked.Increment(ref _nextCustomId) - 1);
    }

    public IReadOnlyDictionary<int, string> GetCustomFormats()
    {
        var result = new Dictionary<int, string>();
        foreach (var kvp in _formats)
        {
            result[kvp.Value] = kvp.Key;
        }
        return result;
    }
}
