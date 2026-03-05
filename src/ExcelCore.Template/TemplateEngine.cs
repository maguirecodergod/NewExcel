using System.Collections.Concurrent;
using ExcelCore.Abstractions;

namespace ExcelCore.Template;

/// <summary>
/// Template engine that supports precompiled templates for fast generation.
/// 
/// Architecture:
///   1. RegisterTemplate: reads template file, extracts metadata, caches structure
///   2. CreateFromTemplate: clones template structure, opens for streaming writes
///   3. Templates are stored in a pluggable ITemplateStore (memory, file system, blob storage)
///
/// Template format:
///   - Standard .xlsx file with placeholder markers
///   - Named ranges or cell comments define data regions
///   - Styles are extracted and pooled for reuse
/// </summary>
public sealed class TemplateManager : ITemplateEngine
{
    private readonly ConcurrentDictionary<string, TemplateDefinition> _templates = new();
    private readonly ITemplateStore _store;
    private readonly IExcelAdapter _adapter;

    public TemplateManager(ITemplateStore store, IExcelAdapter adapter)
    {
        _store = store;
        _adapter = adapter;
    }

    public async Task<string> RegisterTemplateAsync(
        Stream templateStream,
        string templateId,
        CancellationToken ct = default)
    {
        // Store the template bytes
        await _store.SaveAsync(templateId, templateStream, ct).ConfigureAwait(false);

        // Parse template metadata
        var memStream = new MemoryStream();
        templateStream.Position = 0;
        await templateStream.CopyToAsync(memStream, ct).ConfigureAwait(false);
        memStream.Position = 0;

        await using var reader = await _adapter.OpenReadAsync(memStream, ct).ConfigureAwait(false);
        var sheets = await reader.GetSheetsAsync(ct).ConfigureAwait(false);

        var definition = new TemplateDefinition
        {
            TemplateId = templateId,
            Sheets = sheets,
            RegisteredAt = DateTimeOffset.UtcNow
        };

        _templates[templateId] = definition;
        return templateId;
    }

    public async Task<IWorkbookWriter> CreateFromTemplateAsync(
        string templateId,
        Stream outputStream,
        CancellationToken ct = default)
    {
        if (!_templates.ContainsKey(templateId))
            throw new InvalidOperationException($"Template '{templateId}' not found");

        // Copy template to output stream
        var templateStream = await _store.LoadAsync(templateId, ct).ConfigureAwait(false);
        if (templateStream is null)
            throw new InvalidOperationException($"Template data for '{templateId}' not found in store");

        await templateStream.CopyToAsync(outputStream, ct).ConfigureAwait(false);
        await templateStream.DisposeAsync().ConfigureAwait(false);

        outputStream.Position = 0;

        // Open the copy for writing
        return await _adapter.OpenWriteAsync(outputStream, ct).ConfigureAwait(false);
    }

    public Task<bool> TemplateExistsAsync(string templateId, CancellationToken ct = default)
    {
        return Task.FromResult(_templates.ContainsKey(templateId));
    }
}

/// <summary>
/// Template metadata cached after registration.
/// </summary>
public sealed class TemplateDefinition
{
    public required string TemplateId { get; init; }
    public required IReadOnlyList<SheetDescriptor> Sheets { get; init; }
    public DateTimeOffset RegisteredAt { get; init; }
}

/// <summary>
/// Pluggable template storage. Implementations: file system, blob storage, database.
/// </summary>
public interface ITemplateStore
{
    Task SaveAsync(string templateId, Stream content, CancellationToken ct = default);
    Task<Stream?> LoadAsync(string templateId, CancellationToken ct = default);
    Task<bool> ExistsAsync(string templateId, CancellationToken ct = default);
    Task DeleteAsync(string templateId, CancellationToken ct = default);
}

/// <summary>
/// In-memory template store for development and testing.
/// For production, use FileSystemTemplateStore or BlobTemplateStore.
/// </summary>
public sealed class InMemoryTemplateStore : ITemplateStore
{
    private readonly ConcurrentDictionary<string, byte[]> _store = new();

    public async Task SaveAsync(string templateId, Stream content, CancellationToken ct = default)
    {
        using var ms = new MemoryStream();
        content.Position = 0;
        await content.CopyToAsync(ms, ct).ConfigureAwait(false);
        _store[templateId] = ms.ToArray();
    }

    public Task<Stream?> LoadAsync(string templateId, CancellationToken ct = default)
    {
        if (_store.TryGetValue(templateId, out var bytes))
            return Task.FromResult<Stream?>(new MemoryStream(bytes));
        return Task.FromResult<Stream?>(null);
    }

    public Task<bool> ExistsAsync(string templateId, CancellationToken ct = default)
        => Task.FromResult(_store.ContainsKey(templateId));

    public Task DeleteAsync(string templateId, CancellationToken ct = default)
    {
        _store.TryRemove(templateId, out _);
        return Task.CompletedTask;
    }
}

/// <summary>
/// File system template store for persistent template storage.
/// </summary>
public sealed class FileSystemTemplateStore : ITemplateStore
{
    private readonly string _basePath;

    public FileSystemTemplateStore(string basePath)
    {
        _basePath = basePath;
        Directory.CreateDirectory(basePath);
    }

    public async Task SaveAsync(string templateId, Stream content, CancellationToken ct = default)
    {
        var filePath = GetFilePath(templateId);
        await using var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None,
            bufferSize: 81920, useAsync: true);
        content.Position = 0;
        await content.CopyToAsync(fs, ct).ConfigureAwait(false);
    }

    public Task<Stream?> LoadAsync(string templateId, CancellationToken ct = default)
    {
        var filePath = GetFilePath(templateId);
        if (!File.Exists(filePath))
            return Task.FromResult<Stream?>(null);

        Stream stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read,
            bufferSize: 81920, useAsync: true);
        return Task.FromResult<Stream?>(stream);
    }

    public Task<bool> ExistsAsync(string templateId, CancellationToken ct = default)
        => Task.FromResult(File.Exists(GetFilePath(templateId)));

    public Task DeleteAsync(string templateId, CancellationToken ct = default)
    {
        var filePath = GetFilePath(templateId);
        if (File.Exists(filePath)) File.Delete(filePath);
        return Task.CompletedTask;
    }

    private string GetFilePath(string templateId)
    {
        // Sanitize templateId to prevent path traversal
        var safeName = string.Concat(templateId.Split(Path.GetInvalidFileNameChars()));
        return Path.Combine(_basePath, $"{safeName}.xlsx");
    }
}
