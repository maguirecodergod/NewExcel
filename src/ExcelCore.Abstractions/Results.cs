namespace ExcelCore.Abstractions;

/// <summary>
/// Result types for import/export operations.
/// </summary>
public sealed record ExportResult
{
    public required string JobId { get; init; }
    public required string OutputPath { get; init; }
    public long TotalRows { get; init; }
    public int TotalSheets { get; init; }
    public long FileSizeBytes { get; init; }
    public TimeSpan Duration { get; init; }
    public bool Success { get; init; }
    public string? ErrorMessage { get; init; }
    public IReadOnlyList<SheetExportResult>? SheetResults { get; init; }
}

public sealed record SheetExportResult
{
    public required string SheetName { get; init; }
    public long RowCount { get; init; }
    public TimeSpan Duration { get; init; }
    public bool Success { get; init; }
    public string? ErrorMessage { get; init; }
}

public sealed record ImportResult
{
    public required string JobId { get; init; }
    public required string InputPath { get; init; }
    public long TotalRows { get; init; }
    public int TotalSheets { get; init; }
    public TimeSpan Duration { get; init; }
    public bool Success { get; init; }
    public string? ErrorMessage { get; init; }
    public IReadOnlyList<SheetImportResult>? SheetResults { get; init; }
}

public sealed record SheetImportResult
{
    public required string SheetName { get; init; }
    public long RowCount { get; init; }
    public long SkippedRows { get; init; }
    public long ErrorRows { get; init; }
    public TimeSpan Duration { get; init; }
    public bool Success { get; init; }
    public string? ErrorMessage { get; init; }
    public SchemaDefinition? DetectedSchema { get; init; }
}
