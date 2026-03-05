using System.Net.Http.Json;
using ExcelCore.Web.Shared;

namespace ExcelCore.Web.Client.Services;

public sealed class ExcelApiClient
{
    private readonly HttpClient _http;

    public ExcelApiClient(HttpClient http) => _http = http;

    // Dashboard
    public async Task<DashboardDto?> GetDashboardAsync()
    {
        var resp = await _http.GetFromJsonAsync<ApiResponse<DashboardDto>>("api/excel/dashboard");
        return resp?.Data;
    }

    // Export
    public async Task<ExportStartedDto?> StartExportAsync(ExportRequestDto request)
    {
        var resp = await _http.PostAsJsonAsync("api/excel/export", request);
        var result = await resp.Content.ReadFromJsonAsync<ApiResponse<ExportStartedDto>>();
        return result?.Data;
    }

    public string GetDownloadUrl(string jobId) => $"api/excel/download/{jobId}";

    // Import
    public async Task<FileUploadResult?> UploadFileAsync(Stream fileStream, string fileName, long fileSize)
    {
        using var content = new MultipartFormDataContent();
        using var streamContent = new StreamContent(fileStream);
        streamContent.Headers.ContentType = new System.Net.Http.Headers.MediaTypeHeaderValue(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        content.Add(streamContent, "file", fileName);

        var resp = await _http.PostAsync("api/excel/import", content);
        var result = await resp.Content.ReadFromJsonAsync<ApiResponse<FileUploadResult>>();
        return result?.Data;
    }

    // Jobs
    public async Task<List<JobDto>> GetJobsAsync()
    {
        var resp = await _http.GetFromJsonAsync<ApiResponse<List<JobDto>>>("api/excel/jobs");
        return resp?.Data ?? [];
    }

    public async Task<JobDto?> GetJobAsync(string jobId)
    {
        var resp = await _http.GetFromJsonAsync<ApiResponse<JobDto>>($"api/excel/jobs/{jobId}");
        return resp?.Data;
    }
}
