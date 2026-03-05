namespace ExcelCore.Web.Shared;

// ── Export ────────────────────────────────────────────────────────────────────

public sealed class ExportRequestDto
{
    public string FileName { get; set; } = "export.xlsx";
    public List<SheetConfigDto> Sheets { get; set; } = [];
    public string? TemplateId { get; set; }
    public bool EnableProgress { get; set; } = true;
    public int RowCount { get; set; } = 1000;
    public DataSourceType DataSource { get; set; } = DataSourceType.SampleData;
}

public sealed class SheetConfigDto
{
    public string SheetName { get; set; } = "Sheet1";
    public List<ColumnConfigDto> Columns { get; set; } = [];
    public bool FreezeFirstRow { get; set; } = true;
    public bool AutoFilter { get; set; }
}

public sealed class ColumnConfigDto
{
    public string Name { get; set; } = "";
    public int Index { get; set; }
    public string DataType { get; set; } = "Text";
}

public enum DataSourceType { SampleData, RandomData }

// ── Import ────────────────────────────────────────────────────────────────────

public sealed class ImportResultDto
{
    public string JobId { get; set; } = "";
    public bool Success { get; set; }
    public string? ErrorMessage { get; set; }
    public long TotalRows { get; set; }
    public int TotalSheets { get; set; }
    public double DurationMs { get; set; }
    public List<SheetImportResultDto> Sheets { get; set; } = [];
}

public sealed class SheetImportResultDto
{
    public string SheetName { get; set; } = "";
    public long RowCount { get; set; }
    public List<DetectedColumnDto> DetectedColumns { get; set; } = [];
    public List<List<string>> PreviewRows { get; set; } = [];
}

public sealed class DetectedColumnDto
{
    public string Name { get; set; } = "";
    public int Index { get; set; }
    public string DataType { get; set; } = "Text";
}

// ── Jobs ──────────────────────────────────────────────────────────────────────

public sealed class JobDto
{
    public string JobId { get; set; } = "";
    public JobType Type { get; set; }
    public JobStatus Status { get; set; }
    public string FileName { get; set; } = "";
    public long CurrentRecord { get; set; }
    public long? TotalRecords { get; set; }
    public double PercentComplete { get; set; }
    public double RecordsPerSecond { get; set; }
    public string Phase { get; set; } = "";
    public DateTimeOffset CreatedAt { get; set; }
    public DateTimeOffset? CompletedAt { get; set; }
    public double? DurationMs { get; set; }
    public long? FileSizeBytes { get; set; }
    public string? ErrorMessage { get; set; }
    public int TotalSheets { get; set; }
    public int CurrentSheet { get; set; }
}

public enum JobType { Export, Import }
public enum JobStatus { Queued, Running, Completed, Failed, Cancelled }

// ── Progress (SignalR) ────────────────────────────────────────────────────────

public sealed class ProgressDto
{
    public string JobId { get; set; } = "";
    public string Phase { get; set; } = "";
    public long CurrentRecord { get; set; }
    public long? TotalRecords { get; set; }
    public double PercentComplete { get; set; }
    public double RecordsPerSecond { get; set; }
    public TimeSpan? EstimatedTimeRemaining { get; set; }
    public int CurrentSheet { get; set; }
    public int TotalSheets { get; set; }
    public JobStatus Status { get; set; }
}

// ── Templates ─────────────────────────────────────────────────────────────────

public sealed class TemplateDto
{
    public string Id { get; set; } = "";
    public string Name { get; set; } = "";
    public string? Description { get; set; }
    public long SizeBytes { get; set; }
    public DateTimeOffset UploadedAt { get; set; }
    public int SheetCount { get; set; }
}

// ── Dashboard ─────────────────────────────────────────────────────────────────

public sealed class DashboardDto
{
    public int TotalExports { get; set; }
    public int TotalImports { get; set; }
    public int ActiveJobs { get; set; }
    public int TemplateCount { get; set; }
    public long TotalRowsProcessed { get; set; }
    public double AvgExportDurationMs { get; set; }
    public List<JobDto> RecentJobs { get; set; } = [];
}

// ── API Responses ─────────────────────────────────────────────────────────────

public sealed class ApiResponse<T>
{
    public bool Success { get; set; }
    public T? Data { get; set; }
    public string? Error { get; set; }

    public static ApiResponse<T> Ok(T data) => new() { Success = true, Data = data };
    public static ApiResponse<T> Fail(string error) => new() { Success = false, Error = error };
}

public sealed class ExportStartedDto
{
    public string JobId { get; set; } = "";
    public string Message { get; set; } = "";
}

public sealed class FileUploadResult
{
    public string JobId { get; set; } = "";
    public string FileName { get; set; } = "";
    public long FileSize { get; set; }
}
