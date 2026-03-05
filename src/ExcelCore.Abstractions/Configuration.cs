namespace ExcelCore.Abstractions;

/// <summary>
/// Metadata for a single sheet within a workbook.
/// </summary>
public sealed class SheetDescriptor
{
    public required string Name { get; init; }
    public int Index { get; init; }
    public int? ColumnCount { get; init; }
    public long? RowCount { get; init; }
    public bool IsHidden { get; init; }
    public SheetState State { get; init; } = SheetState.Visible;
    public IReadOnlyList<ColumnDescriptor>? Columns { get; init; }
    public IReadOnlyDictionary<string, string>? Properties { get; init; }
}

public sealed class ColumnDescriptor
{
    public required string Name { get; init; }
    public int Index { get; init; }
    public CellType DataType { get; init; } = CellType.Text;
    public double? Width { get; init; }
    public bool IsHidden { get; init; }
    public string? Format { get; init; }
    public string? HeaderStyleId { get; init; }
    public string? DataStyleId { get; init; }
}

public enum SheetState : byte
{
    Visible = 0,
    Hidden = 1,
    VeryHidden = 2
}

/// <summary>
/// Configuration for an export job.
/// </summary>
public sealed class ExportConfiguration
{
    public required string OutputPath { get; init; }
    public required IReadOnlyList<SheetExportConfig> Sheets { get; init; }
    public string? TemplateId { get; init; }
    public CompressionLevel CompressionLevel { get; init; } = CompressionLevel.Optimal;
    public int ChunkSize { get; init; } = 4096;
    public int MaxDegreeOfParallelism { get; init; } = Environment.ProcessorCount;
    public bool EnableProgressTracking { get; init; } = true;
    public string? JobId { get; init; }
    public IReadOnlyDictionary<string, object>? Metadata { get; init; }
}

public sealed class SheetExportConfig
{
    public required string SheetName { get; init; }
    public IReadOnlyList<ColumnDescriptor>? Columns { get; init; }
    public string? StylePresetId { get; init; }
    public bool FreezeFirstRow { get; init; } = true;
    public bool AutoFilter { get; init; }
    public bool AutoFitColumns { get; init; }
}

/// <summary>
/// Configuration for an import job.
/// </summary>
public sealed class ImportConfiguration
{
    public required string InputPath { get; init; }
    public IReadOnlyList<string>? SheetNames { get; init; }
    public IReadOnlyList<int>? SheetIndices { get; init; }
    public bool AutoDetectSchema { get; init; } = true;
    public int HeaderRowIndex { get; init; }
    public int DataStartRowIndex { get; init; } = 1;
    public int ChunkSize { get; init; } = 4096;
    public bool EnableProgressTracking { get; init; } = true;
    public string? JobId { get; init; }
    public long? MaxRowsToRead { get; init; }
}

public enum CompressionLevel : byte
{
    NoCompression = 0,
    Fastest = 1,
    Optimal = 2,
    SmallestSize = 3
}
