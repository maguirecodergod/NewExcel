using System.Buffers;

namespace ExcelCore.Abstractions;

/// <summary>
/// Represents a single row of cell values. Uses ArrayPool for zero-allocation row processing.
/// This is the fundamental data unit flowing through the streaming pipeline.
/// </summary>
public sealed class RowData : IDisposable
{
    private CellValue[] _cells;
    private int _count;
    private bool _isPooled;
    private bool _disposed;

    public int RowIndex { get; set; }
    public int Count => _count;
    public ReadOnlySpan<CellValue> Cells => _cells.AsSpan(0, _count);

    private RowData(CellValue[] cells, int count, bool isPooled)
    {
        _cells = cells;
        _count = count;
        _isPooled = isPooled;
    }

    /// <summary>
    /// Rent a row from the pool for streaming - avoids GC pressure.
    /// </summary>
    public static RowData Rent(int columnCount)
    {
        var cells = ArrayPool<CellValue>.Shared.Rent(columnCount);
        return new RowData(cells, columnCount, isPooled: true);
    }

    /// <summary>
    /// Create a row that owns its memory (for non-streaming use cases).
    /// </summary>
    public static RowData Create(int columnCount)
    {
        return new RowData(new CellValue[columnCount], columnCount, isPooled: false);
    }

    public static RowData Create(CellValue[] values)
    {
        return new RowData(values, values.Length, isPooled: false);
    }

    public ref CellValue this[int index]
    {
        get
        {
            ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, _count);
            return ref _cells[index];
        }
    }

    public void SetValue(int columnIndex, CellValue value)
    {
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columnIndex, _count);
        _cells[columnIndex] = value;
    }

    public void Reset()
    {
        Array.Clear(_cells, 0, _count);
    }

    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        if (_isPooled)
        {
            ArrayPool<CellValue>.Shared.Return(_cells, clearArray: true);
        }

        _cells = [];
        _count = 0;
    }
}

/// <summary>
/// A chunk of rows for batch processing. Pool-friendly.
/// </summary>
public sealed class RowChunk : IDisposable
{
    private readonly List<RowData> _rows;
    public int ChunkIndex { get; }
    public int StartRowIndex { get; }
    public IReadOnlyList<RowData> Rows => _rows;
    public int Count => _rows.Count;

    public RowChunk(int chunkIndex, int startRowIndex, int capacity = 1024)
    {
        ChunkIndex = chunkIndex;
        StartRowIndex = startRowIndex;
        _rows = new List<RowData>(capacity);
    }

    public void Add(RowData row)
    {
        _rows.Add(row);
    }

    public void Dispose()
    {
        foreach (var row in _rows)
        {
            row.Dispose();
        }
        _rows.Clear();
    }
}
