namespace ExcelCore.Abstractions;

/// <summary>
/// Dynamic schema definition. Supports versioning, auto-detection, and flexible mapping.
/// </summary>
public sealed class SchemaDefinition
{
    public required string SchemaId { get; init; }
    public int Version { get; init; } = 1;
    public required IReadOnlyList<SchemaColumn> Columns { get; init; }
    public IReadOnlyDictionary<string, string>? ColumnAliases { get; init; }
    public DateTimeOffset CreatedAt { get; init; } = DateTimeOffset.UtcNow;
}

public sealed class SchemaColumn
{
    public required string Name { get; init; }
    public required CellType DataType { get; init; }
    public int? SourceIndex { get; init; }
    public string? SourceName { get; init; }
    public bool IsRequired { get; init; }
    public string? DefaultValue { get; init; }
    public string? Format { get; init; }
    public string? TransformExpression { get; init; }
}

/// <summary>
/// Row mapper that converts RowData to typed objects using source-generated or compiled delegates.
/// No reflection at runtime for hot paths.
/// </summary>
public interface IRowMapper<T>
{
    T MapRow(ReadOnlySpan<CellValue> cells);
    RowData MapObject(T obj, int rowIndex);
}

/// <summary>
/// Schema detection from Excel files - reads header row and samples data rows.
/// </summary>
public interface ISchemaDetector
{
    Task<SchemaDefinition> DetectAsync(ISheetReader reader, int sampleRows = 100, CancellationToken ct = default);
}

/// <summary>
/// Template abstraction for generating Excel files from templates.
/// </summary>
public interface ITemplateEngine
{
    Task<string> RegisterTemplateAsync(Stream templateStream, string templateId, CancellationToken ct = default);
    Task<IWorkbookWriter> CreateFromTemplateAsync(string templateId, Stream outputStream, CancellationToken ct = default);
    Task<bool> TemplateExistsAsync(string templateId, CancellationToken ct = default);
}

/// <summary>
/// Style pool for deduplication. Ensures identical styles share the same internal representation.
/// Critical for performance: Excel has a limit of ~64K unique styles.
/// </summary>
public interface IStylePool
{
    /// <summary>Register a style and get a pooled ID. Same style → same ID.</summary>
    string Register(CellStyle style);

    /// <summary>Get a style by its pooled ID.</summary>
    CellStyle? GetStyle(string styleId);

    /// <summary>Number of unique styles in pool.</summary>
    int Count { get; }

    /// <summary>Clear all pooled styles.</summary>
    void Clear();
}

/// <summary>
/// Resilience policy for retry, circuit-breaking, and checkpoint.
/// </summary>
public interface IResiliencePolicy
{
    Task<T> ExecuteAsync<T>(Func<CancellationToken, Task<T>> action, CancellationToken ct = default);
    Task ExecuteAsync(Func<CancellationToken, Task> action, CancellationToken ct = default);
}

/// <summary>
/// Checkpoint for resumable operations (import/export).
/// </summary>
public sealed record ProcessingCheckpoint
{
    public required string JobId { get; init; }
    public required string SheetName { get; init; }
    public long LastProcessedRow { get; init; }
    public long TotalRows { get; init; }
    public DateTimeOffset Timestamp { get; init; } = DateTimeOffset.UtcNow;
    public IReadOnlyDictionary<string, string>? State { get; init; }
}

public interface ICheckpointStore
{
    ValueTask SaveAsync(ProcessingCheckpoint checkpoint, CancellationToken ct = default);
    ValueTask<ProcessingCheckpoint?> LoadAsync(string jobId, string sheetName, CancellationToken ct = default);
    ValueTask DeleteAsync(string jobId, CancellationToken ct = default);
}
