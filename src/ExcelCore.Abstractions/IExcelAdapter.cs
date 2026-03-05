namespace ExcelCore.Abstractions;

/// <summary>
/// Core adapter interface - abstracts the underlying Excel library.
/// Implementors: OpenXML SDK, ClosedXML, EPPlus, etc.
/// This is the ONLY boundary where library-specific code exists.
/// </summary>
public interface IExcelAdapter : IAsyncDisposable
{
    string AdapterName { get; }

    // Workbook-level operations
    Task<IWorkbookReader> OpenReadAsync(Stream stream, CancellationToken ct = default);
    Task<IWorkbookWriter> OpenWriteAsync(Stream stream, CancellationToken ct = default);
}

/// <summary>
/// Reads an Excel workbook in streaming fashion. 
/// Never loads entire file into memory.
/// </summary>
public interface IWorkbookReader : IAsyncDisposable
{
    /// <summary>Get metadata for all sheets without loading data.</summary>
    Task<IReadOnlyList<SheetDescriptor>> GetSheetsAsync(CancellationToken ct = default);

    /// <summary>Open a specific sheet for streaming read.</summary>
    Task<ISheetReader> OpenSheetAsync(int sheetIndex, CancellationToken ct = default);
    Task<ISheetReader> OpenSheetAsync(string sheetName, CancellationToken ct = default);
}

/// <summary>
/// Streams rows from a sheet one-by-one or in chunks. O(1) memory.
/// </summary>
public interface ISheetReader : IAsyncDisposable
{
    SheetDescriptor Descriptor { get; }

    /// <summary>Read rows as an async stream - supports LINQ, backpressure, cancellation.</summary>
    IAsyncEnumerable<RowData> ReadRowsAsync(CancellationToken ct = default);

    /// <summary>Read rows in chunks for batch processing.</summary>
    IAsyncEnumerable<RowChunk> ReadChunksAsync(int chunkSize = 4096, CancellationToken ct = default);
}

/// <summary>
/// Writes an Excel workbook in streaming fashion.
/// Rows are flushed in chunks to keep memory constant.
/// </summary>
public interface IWorkbookWriter : IAsyncDisposable
{
    /// <summary>Create a new sheet for streaming writes.</summary>
    Task<ISheetWriter> CreateSheetAsync(SheetDescriptor descriptor, CancellationToken ct = default);

    /// <summary>Finalize and flush all buffered data.</summary>
    Task FinalizeAsync(CancellationToken ct = default);
}

/// <summary>
/// Streams rows into a sheet. Supports flush control for backpressure.
/// </summary>
public interface ISheetWriter : IAsyncDisposable
{
    SheetDescriptor Descriptor { get; }

    /// <summary>Write a single row.</summary>
    ValueTask WriteRowAsync(RowData row, CancellationToken ct = default);

    /// <summary>Write a chunk of rows for batch efficiency.</summary>
    ValueTask WriteChunkAsync(RowChunk chunk, CancellationToken ct = default);

    /// <summary>Flush buffered rows to output stream.</summary>
    ValueTask FlushAsync(CancellationToken ct = default);

    /// <summary>Apply style to a range after writing.</summary>
    ValueTask ApplyStyleAsync(string styleId, CellRange range, CancellationToken ct = default);
}

/// <summary>
/// Represents a cell range reference.
/// </summary>
public readonly record struct CellRange(int StartRow, int StartColumn, int EndRow, int EndColumn)
{
    public static CellRange Cell(int row, int col) => new(row, col, row, col);
    public static CellRange Row(int row, int startCol, int endCol) => new(row, startCol, row, endCol);
    public static CellRange Column(int col, int startRow, int endRow) => new(startRow, col, endRow, col);

    public override string ToString()
    {
        static string ColName(int col)
        {
            var result = "";
            while (col >= 0)
            {
                result = (char)('A' + col % 26) + result;
                col = col / 26 - 1;
            }
            return result;
        }

        return $"{ColName(StartColumn)}{StartRow + 1}:{ColName(EndColumn)}{EndRow + 1}";
    }
}
