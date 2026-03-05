using ExcelCore.Abstractions;
using ExcelCore.Adapters.OpenXml;
using ExcelCore.Engine;
using ExcelCore.Format;
using ExcelCore.Progress;
using ExcelCore.Streaming;
using ExcelCore.Resilience;
using ExcelCore.Schema;
using ExcelCore.Template;

namespace ExcelCore.Api;

/// <summary>
/// Factory methods for creating ExcelCore clients with common configurations.
/// </summary>
public static class ExcelCoreFactory
{
    /// <summary>
    /// Create a default client with OpenXML adapter and in-memory services.
    /// Suitable for library/embedded usage.
    /// </summary>
    public static ExcelCoreClient CreateDefault(StreamingOptions? streamingOptions = null)
    {
        var adapter = new OpenXmlAdapter();
        var progressTracker = new InMemoryProgressTracker();
        var stylePool = new StylePool();
        var schemaDetector = new AutoSchemaDetector();
        var resilience = new RetryPolicy();
        var checkpointStore = new InMemoryCheckpointStore();
        var templateStore = new InMemoryTemplateStore();
        var templateEngine = new TemplateManager(templateStore, adapter);

        var engine = new ExcelCoreEngineBuilder()
            .WithAdapter(adapter)
            .WithProgressTracker(progressTracker)
            .WithStylePool(stylePool)
            .WithSchemaDetector(schemaDetector)
            .WithResilience(resilience)
            .WithCheckpointStore(checkpointStore)
            .WithTemplateEngine(templateEngine)
            .WithStreamingOptions(streamingOptions ?? StreamingOptions.Default)
            .Build();

        return new ExcelCoreClient(engine, adapter);
    }

    /// <summary>
    /// Create a high-performance client optimized for large datasets.
    /// Uses larger buffers and more aggressive streaming settings.
    /// </summary>
    public static ExcelCoreClient CreateHighPerformance()
    {
        return CreateDefault(new StreamingOptions
        {
            ChannelCapacity = 4096,
            ChunkSize = 8192,
            ProgressReportInterval = 50_000,
            MaxParallelism = Environment.ProcessorCount
        });
    }

    /// <summary>
    /// Create a client builder for custom configuration.
    /// </summary>
    public static ExcelCoreClientBuilder Builder() => new();
}

/// <summary>
/// Fluent builder for ExcelCoreClient with full customization.
/// </summary>
public sealed class ExcelCoreClientBuilder
{
    private IExcelAdapter? _adapter;
    private IProgressTracker? _progressTracker;
    private IResiliencePolicy? _resilience;
    private ICheckpointStore? _checkpointStore;
    private IStylePool? _stylePool;
    private ISchemaDetector? _schemaDetector;
    private ITemplateEngine? _templateEngine;
    private StreamingOptions? _streamingOptions;

    public ExcelCoreClientBuilder UseAdapter(IExcelAdapter adapter) { _adapter = adapter; return this; }
    public ExcelCoreClientBuilder UseProgressTracker(IProgressTracker tracker) { _progressTracker = tracker; return this; }
    public ExcelCoreClientBuilder UseResilience(IResiliencePolicy policy) { _resilience = policy; return this; }
    public ExcelCoreClientBuilder UseCheckpointStore(ICheckpointStore store) { _checkpointStore = store; return this; }
    public ExcelCoreClientBuilder UseStylePool(IStylePool pool) { _stylePool = pool; return this; }
    public ExcelCoreClientBuilder UseSchemaDetector(ISchemaDetector detector) { _schemaDetector = detector; return this; }
    public ExcelCoreClientBuilder UseTemplateEngine(ITemplateEngine engine) { _templateEngine = engine; return this; }
    public ExcelCoreClientBuilder UseStreamingOptions(StreamingOptions options) { _streamingOptions = options; return this; }

    public ExcelCoreClient Build()
    {
        var adapter = _adapter ?? new OpenXmlAdapter();
        var progressTracker = _progressTracker ?? new InMemoryProgressTracker();
        var stylePool = _stylePool ?? new StylePool();
        var schemaDetector = _schemaDetector ?? new AutoSchemaDetector();
        var resilience = _resilience ?? new RetryPolicy();
        var checkpointStore = _checkpointStore ?? new InMemoryCheckpointStore();

        var engine = new ExcelCoreEngineBuilder()
            .WithAdapter(adapter)
            .WithProgressTracker(progressTracker)
            .WithStylePool(stylePool)
            .WithSchemaDetector(schemaDetector)
            .WithResilience(resilience)
            .WithCheckpointStore(checkpointStore)
            .WithTemplateEngine(_templateEngine)
            .WithStreamingOptions(_streamingOptions)
            .Build();

        return new ExcelCoreClient(engine, adapter);
    }
}
