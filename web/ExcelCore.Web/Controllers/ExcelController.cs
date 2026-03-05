using ExcelCore.Web.Services;
using ExcelCore.Web.Shared;
using Microsoft.AspNetCore.Mvc;

namespace ExcelCore.Web.Controllers;

[ApiController]
[Route("api/[controller]")]
public sealed class ExcelController : ControllerBase
{
    private readonly ExcelJobService _jobService;

    public ExcelController(ExcelJobService jobService) => _jobService = jobService;

    // ── Dashboard ───────────────────────────────────────────────

    [HttpGet("dashboard")]
    public ActionResult<ApiResponse<DashboardDto>> GetDashboard()
    {
        return Ok(ApiResponse<DashboardDto>.Ok(_jobService.GetDashboard()));
    }

    // ── Export ──────────────────────────────────────────────────

    [HttpPost("export")]
    public async Task<ActionResult<ApiResponse<ExportStartedDto>>> StartExport([FromBody] ExportRequestDto request)
    {
        if (request.Sheets.Count == 0)
        {
            request.Sheets.Add(new SheetConfigDto
            {
                SheetName = "Sheet1",
                Columns =
                [
                    new() { Name = "ID", Index = 0, DataType = "Number" },
                    new() { Name = "Name", Index = 1, DataType = "Text" },
                    new() { Name = "Date", Index = 2, DataType = "DateTime" },
                    new() { Name = "Active", Index = 3, DataType = "Boolean" },
                    new() { Name = "Amount", Index = 4, DataType = "Number" }
                ]
            });
        }

        var jobId = await _jobService.QueueExportAsync(request);
        return Ok(ApiResponse<ExportStartedDto>.Ok(new ExportStartedDto
        {
            JobId = jobId,
            Message = $"Export job {jobId} queued"
        }));
    }

    [HttpGet("download/{jobId}")]
    public IActionResult Download(string jobId)
    {
        var job = _jobService.GetJob(jobId);
        if (job is null) return NotFound();
        if (job.Status != JobStatus.Completed) return BadRequest("Job not completed");

        var path = _jobService.GetDownloadPath(jobId);
        if (!System.IO.File.Exists(path)) return NotFound("File not found");

        var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        return File(stream, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", job.FileName);
    }

    // ── Import ──────────────────────────────────────────────────

    [HttpPost("import")]
    public async Task<ActionResult<ApiResponse<FileUploadResult>>> UploadForImport(IFormFile file)
    {
        if (file.Length == 0) return BadRequest(ApiResponse<FileUploadResult>.Fail("Empty file"));
        if (file.Length > 200 * 1024 * 1024) return BadRequest(ApiResponse<FileUploadResult>.Fail("File too large (max 200MB)"));

        var ext = Path.GetExtension(file.FileName);
        if (!string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase))
            return BadRequest(ApiResponse<FileUploadResult>.Fail("Only .xlsx files are supported"));

        var uploadsDir = Path.Combine(Path.GetTempPath(), "excelcore_uploads");
        Directory.CreateDirectory(uploadsDir);
        var filePath = Path.Combine(uploadsDir, $"{Guid.NewGuid():N}{ext}");

        await using var stream = new FileStream(filePath, FileMode.Create);
        await file.CopyToAsync(stream);

        var jobId = await _jobService.QueueImportAsync(filePath, file.FileName);

        return Ok(ApiResponse<FileUploadResult>.Ok(new FileUploadResult
        {
            JobId = jobId,
            FileName = file.FileName,
            FileSize = file.Length
        }));
    }

    // ── Jobs ────────────────────────────────────────────────────

    [HttpGet("jobs")]
    public ActionResult<ApiResponse<List<JobDto>>> GetJobs()
    {
        return Ok(ApiResponse<List<JobDto>>.Ok(_jobService.GetAllJobs().ToList()));
    }

    [HttpGet("jobs/{jobId}")]
    public ActionResult<ApiResponse<JobDto>> GetJob(string jobId)
    {
        var job = _jobService.GetJob(jobId);
        if (job is null) return NotFound();
        return Ok(ApiResponse<JobDto>.Ok(job));
    }
}
