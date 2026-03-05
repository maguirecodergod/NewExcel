# ExcelCore Architecture Documentation

> **Enterprise-grade Excel Core Module for .NET 10**
> Designed as a platform SDK / Service / Engine for the entire enterprise ecosystem.

---

## Table of Contents

1. [Architecture Overview](#1-architecture-overview)
2. [Multi-sheet Import/Export System](#2-multi-sheet-importexport-system)
3. [Streaming Engine](#3-streaming-engine)
4. [Dynamic Schema Engine](#4-dynamic-schema-engine)
5. [Complex Format & Template Engine](#5-complex-format--template-engine)
6. [Live Progress Tracking](#6-live-progress-tracking)
7. [Performance Optimization](#7-performance-optimization)
8. [API Design](#8-api-design)
9. [Failure Handling & Resilience](#9-failure-handling--resilience)
10. [Benchmarks](#10-benchmarks)

---

## 1. Architecture Overview

### High-Level Architecture (Hexagonal / Clean Architecture)

```
┌──────────────────────────────────────────────────────────────────┐
│                        API Layer                                  │
│                   ExcelCore.Api                                   │
│         ┌──────────────────────────────┐                         │
│         │  ExcelCoreClient (Facade)    │◄── Consumer entry point │
│         │  ExcelCoreFactory (Builder)  │                         │
│         └──────────┬───────────────────┘                         │
├────────────────────┼─────────────────────────────────────────────┤
│                    │                                              │
│              ┌─────▼──────────────────────┐                      │
│              │  ExcelCoreEngine            │                      │
│              │  (Central Orchestrator)     │                      │
│              └─────┬──────────────────────┘                      │
│                    │                                              │
│    ┌───────────────┼───────────────────────────────┐             │
│    │               │               │               │             │
│  ┌─▼──────┐ ┌─────▼──────┐ ┌─────▼──────┐ ┌──────▼───────┐    │
│  │Streaming│ │  Progress  │ │   Format   │ │   Schema     │    │
│  │Pipeline │ │  Tracker   │ │  StylePool │ │   Engine     │    │
│  │(Channel)│ │  (Channel) │ │  (Dedup)   │ │  (Compiled)  │    │
│  └─────────┘ └────────────┘ └────────────┘ └──────────────┘    │
│                    │                                              │
│  ┌─────────────────┼───────────────────────────────┐             │
│  │  Template Engine │  Resilience Engine            │             │
│  │  (Store-backed)  │  (Retry + Checkpoint)         │             │
│  └──────────────────┴───────────────────────────────┘             │
│                                                                   │
├───────────────────────────────────────────────────────────────────┤
│                    Adapter Boundary                                │
│  ┌────────────────────────────────────────────────────────────┐  │
│  │  IExcelAdapter (Port)                                       │  │
│  │                                                             │  │
│  │  ┌─────────────────────┐    ┌──────────────────────┐       │  │
│  │  │ OpenXmlAdapter       │    │ Future: ClosedXml   │       │  │
│  │  │ (SAX Read + Write)   │    │ Future: NPOI        │       │  │
│  │  └─────────────────────┘    └──────────────────────┘       │  │
│  └────────────────────────────────────────────────────────────┘  │
├───────────────────────────────────────────────────────────────────┤
│                    Abstractions Layer                              │
│  CellValue (struct) │ RowData (ArrayPool) │ Configuration         │
│  IProgressTracker   │ IStylePool          │ ISchemaDetector       │
│  IExcelAdapter      │ IWorkbookReader/Writer                      │
└───────────────────────────────────────────────────────────────────┘
```

### Project Dependency Graph

```
ExcelCore.Api ──────────────────────────────────┐
  │                                              │
  ├──► ExcelCore.Engine ──────────────────────┐  │
  │      │                                    │  │
  │      ├──► ExcelCore.Streaming             │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      ├──► ExcelCore.Format                │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      ├──► ExcelCore.Schema                │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      ├──► ExcelCore.Template              │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      ├──► ExcelCore.Progress              │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      ├──► ExcelCore.Resilience            │  │
  │      │      └──► ExcelCore.Abstractions   │  │
  │      │                                    │  │
  │      └──► ExcelCore.Abstractions          │  │
  │                                           │  │
  ├──► ExcelCore.Adapters.OpenXml             │  │
  │      ├──► ExcelCore.Abstractions          │  │
  │      └──► DocumentFormat.OpenXml 3.3.0    │  │
  │                                           │  │
  └──► ExcelCore.Streaming ──────────────────►│  │
         └──► ExcelCore.Abstractions          │  │
                                              │  │
ExcelCore.Abstractions ◄─────────────────────┘  │
  (Zero NuGet dependencies)                      │
                                                 │
ExcelCore.Tests ◄────────────────────────────────┘
  └──► xUnit 2.9.3 + coverlet 6.0.4

ExcelCore.Benchmarks ◄──────────────────────────
  └──► BenchmarkDotNet 0.14.0
```

### Design Principles

| Principle | Implementation |
|-----------|---------------|
| **Zero-copy where possible** | `CellValue` is a readonly struct (discriminated union, no boxing) |
| **O(1) memory streaming** | Bounded `Channel<T>` with backpressure, SAX reader/writer |
| **Pooled allocations** | `RowData.Rent()` uses `ArrayPool<CellValue>` |
| **Plugin adapter** | `IExcelAdapter` decouples core from Excel library |
| **Style deduplication** | `StylePool` content-hashes styles, writes unique set |
| **Expression-tree mapping** | `CompiledRowMapper<T>` compiles property accessors at startup |
| **Thread-safe progress** | `ConcurrentDictionary` + `Channel` fan-out for subscribers |
| **Resilience built-in** | Exponential backoff + jitter + checkpoint/resume |

---

## 2. Multi-sheet Import/Export System

### Export Data Flow

```
                    ┌──────────────────────────────┐
                    │    ExportConfiguration        │
                    │  ┌──────────────────────────┐ │
                    │  │ Sheet1Config             │ │
                    │  │ Sheet2Config             │ │
                    │  │ Sheet3Config  ...        │ │
                    │  └──────────────────────────┘ │
                    └──────────────┬───────────────┘
                                   │
                    ┌──────────────▼───────────────┐
                    │  ExcelCoreEngine.ExportAsync  │
                    │                               │
                    │  1. Open FileStream (R/W)     │
                    │  2. Create IWorkbookWriter     │
                    │  3. FOR each SheetConfig:      │
                    │     a. CreateSheetAsync()       │
                    │     b. Write header row         │
                    │     c. StreamingExportPipeline  │
                    │        .WriteAsync()            │
                    │  4. FinalizeAsync()             │
                    └──────────────┬───────────────┘
                                   │
          ┌────────────────────────┼────────────────────────┐
          │                        │                        │
    ┌─────▼──────┐          ┌─────▼──────┐          ┌─────▼──────┐
    │  Sheet1    │          │  Sheet2    │          │  Sheet3    │
    │  Writer    │          │  Writer    │          │  Writer    │
    │  (SAX)     │          │  (SAX)     │          │  (SAX)     │
    └────────────┘          └────────────┘          └────────────┘
          │                        │                        │
          ▼                        ▼                        ▼
    ┌──────────────────────────────────────────────────────────┐
    │                    .xlsx Package                          │
    │  xl/worksheets/sheet1.xml                                │
    │  xl/worksheets/sheet2.xml                                │
    │  xl/worksheets/sheet3.xml                                │
    └──────────────────────────────────────────────────────────┘
```

### Import Data Flow

```
    .xlsx File
        │
        ▼
    FileStream (Read)
        │
        ▼
    IWorkbookReader.GetSheetsAsync()
        │
        ├──► SheetDescriptor[] (name, index, hidden state)
        │
        ▼
    FOR each sheet:
        │
        ├──► ISheetReader (SAX-based OpenXmlReader)
        │       │
        │       ▼
        │    ReadRowsAsync() → IAsyncEnumerable<RowData>
        │       │
        │       ▼
        │    Consumer callback(sheetName, schema, rows)
        │       │
        │       ▼  
        │    Process row-by-row (constant memory)
        │    row.Dispose() returns array to pool
        │
        ▼
    ImportResult (totals, per-sheet results)
```

### Key Types

```
ExportConfiguration
  ├── OutputPath: string
  ├── Sheets: IReadOnlyList<SheetExportConfig>
  │     ├── SheetName
  │     ├── Columns: IReadOnlyList<ColumnDescriptor>
  │     ├── FreezeFirstRow, AutoFilter, AutoFitColumns
  │     └── StylePresetId
  ├── TemplateId?: string
  ├── ChunkSize: int (default 4096)
  ├── MaxDegreeOfParallelism: int
  └── EnableProgressTracking: bool

ImportConfiguration
  ├── InputPath: string
  ├── Sheets: IReadOnlyList<SheetImportConfig>?
  ├── AutoDetectSchema: bool
  ├── HeaderRowIndex: int (default 0)
  ├── MaxRows: long?
  └── SkipEmptyRows: bool
```

---

## 3. Streaming Engine

### Bounded Channel Pipeline (Producer-Consumer)

```
Producer (Data Source)          Channel (Backpressure)          Consumer (Writer)
─────────────────────          ────────────────────            ──────────────────
                                                              
  IAsyncEnumerable<RowData>    BoundedChannel<RowData>        ISheetWriter
         │                      capacity = ChannelCapacity          │
         │                      FullMode = Wait                     │
         ▼                            │                             │
  ┌──────────────┐              ┌─────▼──────┐              ┌──────▼──────┐
  │  Row 1       │──write──►   │  ■ ■ ■ ■   │──read──►    │ WriteRow()  │
  │  Row 2       │              │  ■ ■ □ □   │              │ WriteRow()  │
  │  Row 3       │  ◄──WAIT──  │  ■ ■ ■ ■   │  ◄──fast──  │ Flush()     │
  │  ...         │  (backpres) │  (bounded)  │              │             │
  │  Row N       │              └────────────┘              └─────────────┘
  └──────────────┘                                          
                                                             
  Producer blocks when        Fixed-size buffer prevents     Consumer writes
  channel is full.            unbounded memory growth.       at its own pace.
```

### StreamingOptions Configuration

```csharp
StreamingOptions
  ├── ChannelCapacity: int       // Default: 8192 (bounded channel size)
  ├── ChunkSize: int             // Default: 4096 (rows per chunk)
  ├── FlushIntervalRows: int     // Default: 10_000 (flush every N rows)
  ├── MaxConcurrentSheets: int   // Default: 4 (parallel sheet writes)
  └── WriteBufferSize: int       // Default: 81920 (OS write buffer)
```

### StreamingExportPipeline — Write Flow

```
WriteAsync(sheetWriter, dataSource, progress, jobId)
  │
  ├──► FOR EACH row IN dataSource:
  │      │
  │      ├── sheetWriter.WriteRowAsync(row)
  │      ├── rowCount++
  │      │
  │      ├── IF rowCount % FlushIntervalRows == 0:
  │      │     └── sheetWriter.FlushAsync()
  │      │
  │      ├── IF rowCount % 1000 == 0:
  │      │     └── progress.ReportAsync({ CurrentRecord = rowCount })
  │      │
  │      └── row.Dispose()   // Return array to pool
  │
  └──► RETURN rowCount
```

### Parallel Sheet Processing

```
ParallelSheetProcessor
  │
  ├── SemaphoreSlim (maxConcurrency)
  │
  └── FOR EACH (sheetName, dataSource):
        │
        ├── await semaphore.WaitAsync()
        ├── Task.Run:
        │     ├── CreateSheet()
        │     ├── WriteAsync() (streaming pipeline)
        │     └── semaphore.Release()
        │
        └── Task.WhenAll(allSheetTasks)
```

### Memory Model

```
Traditional (DOM-based):           Streaming (SAX-based):
─────────────────────────          ─────────────────────
                                   
  Memory ▲                         Memory ▲
         │  ╱‾‾‾‾‾‾‾╲                    │  ────────────── (flat)
         │ ╱         ╲                    │  
         │╱           ╲                   │  
         └──────────────► Rows            └──────────────► Rows
                                   
  O(N) — all rows in RAM           O(1) — bounded buffer only
  1M rows × 20 cols ≈ 2-8GB       1M rows × 20 cols ≈ 50-100MB
```

---

## 4. Dynamic Schema Engine

### Auto-Detection Pipeline

```
Input Sheet
    │
    ▼
AutoSchemaDetector.DetectAsync(sheetReader, sampleSize)
    │
    ├── 1. Read first `sampleSize` rows (default 100)
    │
    ├── 2. FOR EACH column index:
    │      │
    │      ├── Collect non-empty sample values
    │      │
    │      ├── Heuristic type detection:
    │      │   ├── All numeric?     → CellType.Number
    │      │   ├── All boolean?     → CellType.Boolean  
    │      │   ├── All date-like?   → CellType.DateTime
    │      │   ├── Mixed/string?    → CellType.Text
    │      │   └── Empty?           → CellType.Text (default)
    │      │
    │      └── Build ColumnDescriptor { Name, Index, DataType }
    │
    └── 3. Return SchemaDefinition
              ├── Columns: IReadOnlyList<SchemaColumn>
              ├── HasHeader: bool
              └── DetectedAt: DateTimeOffset
```

### Row Mapping Strategies

```
CompiledRowMapper<T> (Expression Tree Compilation)
───────────────────────────────────────────────────
  Build(SchemaDefinition) → IRowMapper<T>
    │
    ├── Scan typeof(T) properties
    ├── Match property names to schema columns
    ├── FOR EACH matching property:
    │     ├── Build Expression: row.Cells[colIndex].AsXxx()
    │     └── Compile to Func<RowData, T>
    │
    └── MapRow(RowData) calls compiled delegate (no reflection!)

Performance: ~40ns per row vs ~500ns with reflection

DictionaryRowMapper (Dynamic / Schema-less)
───────────────────────────────────────────────────
  MapRow(RowData) → IDictionary<string, object?>
    │
    ├── FOR EACH column in schema:
    │     └── dict[column.Name] = row.Cells[column.Index].ToObject()
    │
    └── Returns Dictionary<string, object?>
```

---

## 5. Complex Format & Template Engine

### Style Pooling & Deduplication

```
                     CellStyle Records
                          │
  ┌───────────────────────┼───────────────────────────┐
  │ style1: Bold+12pt     │ style2: Bold+12pt         │
  │ style3: Italic+10pt   │ style4: Bold+12pt         │
  └───────────────────────┼───────────────────────────┘
                          │
                    ┌─────▼──────────────┐
                    │     StylePool       │
                    │  (ConcurrentDict)  │
                    │                    │
                    │  Key = ContentHash │
                    │  Val = (id, style) │
                    └─────┬──────────────┘
                          │
                    Deduplicated:
                    ┌───────────┐
                    │ ID 0: Bold+12pt   │  ← style1, style2, style4 share this
                    │ ID 1: Italic+10pt │  ← style3
                    └───────────┘
                    
  Result: 4 input styles → 2 unique styles written to xlsx
```

### SharedStringTable

```
  Cell values written to sheet:
    "Hello" "World" "Hello" "World" "Hello"
         │       │       │       │       │
         ▼       ▼       ▼       ▼       ▼
  SharedStringTable.GetOrAdd()
    ┌──────────────────────┐
    │  0: "Hello"          │
    │  1: "World"          │
    └──────────────────────┘
    
  Over 100K rows with 20 string columns:
    Without SST: ~500MB string data
    With SST: ~50KB unique strings + indices
```

### NumberFormatTable

```
    BuiltIn Formats (ECMA-376):
    ┌─────────────────────────────────────┐
    │  ID 0: General                      │
    │  ID 1: 0                           │
    │  ID 2: 0.00                        │
    │  ID 9: 0%                          │
    │  ID 10: 0.00%                      │
    │  ID 14: mm-dd-yy                   │
    │  ...                               │
    │  Custom formats start at ID 164     │
    └─────────────────────────────────────┘
```

### Template Engine Architecture

```
TemplateManager
  │
  ├── ITemplateStore (pluggable storage backend)
  │     ├── InMemoryTemplateStore   → ConcurrentDictionary<id, bytes>
  │     └── FileSystemTemplateStore → Disk-based .xlsx templates
  │
  └── CreateFromTemplateAsync(templateId, outputStream, ct)
        │
        ├── Load template bytes from store
        ├── Copy to output stream
        ├── Open as SpreadsheetDocument (editable)
        └── Return IWorkbookWriter wrapping the template
```

### CellStyle Record

```
CellStyle (record)
  ├── FontName: string?
  ├── FontSize: double?
  ├── Bold, Italic, Underline, Strikethrough: bool
  ├── FontColor, BackgroundColor: string? (hex)
  ├── NumberFormat: string?
  ├── HorizontalAlignment, VerticalAlignment: enum
  ├── WrapText: bool
  ├── TextRotation: int?
  ├── Indent: int?
  ├── TopBorder, BottomBorder, LeftBorder, RightBorder: BorderStyle?
  ├── FillPattern: FillPatternType
  └── ComputePoolKey() → string (deterministic hash for dedup)
```

---

## 6. Live Progress Tracking

### Progress Architecture

```
  ExcelCoreEngine                InMemoryProgressTracker              Subscribers
  ─────────────────              ────────────────────────             ───────────
                                                                     
  Export/Import loop:            ConcurrentDictionary<jobId,report>   
       │                                │                            
       ├── ReportAsync() ──────────────►├── Store latest snapshot    
       │                                │                            
       │                                ├── Fan-out to all Channel   
       │                                │   subscribers:             
       │                                │                            
       │                          ┌─────┴──────────┐                 
       │                          │  Channel<PR>    │──►  Subscriber A
       │                          │  (per-subscriber)│                
       │                          ├─────────────────┤                
       │                          │  Channel<PR>    │──►  Subscriber B
       │                          └─────────────────┘                
       │                                                             
       └── Complete/Error ──────► State = Completed/Failed           
```

### ProgressReport Record

```
ProgressReport
  ├── JobId: string
  ├── Phase: string ("Initializing" → "Writing" → "Completed")
  ├── CurrentRecord: long
  ├── TotalRecords: long?
  ├── CurrentSheet: int
  ├── TotalSheets: int
  ├── State: ProgressState (Pending/Running/Completed/Failed/Cancelled)
  ├── StartedAt: DateTimeOffset
  ├── Timestamp: DateTimeOffset
  │
  ├── [Computed] PercentComplete → (Current / Total) × 100
  ├── [Computed] RecordsPerSecond → Current / elapsed.TotalSeconds
  └── [Computed] EstimatedTimeRemaining → elapsed × (remaining / current)
```

### CompositeProgressTracker

```
  Aggregates progress across multiple parallel operations:
  
  ┌──────────────────┐
  │ Tracker A (job1) │──┐
  └──────────────────┘  │    ┌──────────────────────────────┐
                        ├───►│ CompositeProgressTracker      │
  ┌──────────────────┐  │    │                              │
  │ Tracker B (job2) │──┘    │ ReportAsync → first tracker  │
  └──────────────────┘       │ GetProgressAsync → merge all │
                             └──────────────────────────────┘
```

---

## 7. Performance Optimization

### Memory Strategy

```
┌──────────────────────────────────────────────────────────────┐
│  Layer                    Strategy                            │
├──────────────────────────────────────────────────────────────┤
│  CellValue               readonly struct (no heap alloc)     │
│  RowData.Cells           ArrayPool<CellValue>.Shared.Rent()  │
│  RowData.Dispose()       Return array to pool                │
│  StreamingPipeline       Bounded Channel (fixed buffer)      │
│  OpenXmlSheetReader      SAX reader (no DOM)                 │
│  OpenXmlSheetWriter      SAX writer (no DOM)                 │
│  StylePool               Dedup → only unique styles in RAM   │
│  SharedStringTable       Dedup → only unique strings in RAM  │
│  CompiledRowMapper       Expression tree (no reflection)     │
│  FileStream              81920 byte buffer, async I/O        │
└──────────────────────────────────────────────────────────────┘
```

### CellValue — Zero-Allocation Discriminated Union

```
  struct CellValue (32 bytes on stack)
  ┌──────────────────────────────┐
  │  CellType _type   (1 byte)  │  ← discriminator
  │  double _number   (8 bytes) │  ← number storage
  │  string? _text    (8 bytes) │  ← string ref (shared)
  │  bool _boolean    (1 byte)  │  ← boolean storage  
  │  DateTime _date   (8 bytes) │  ← date storage
  └──────────────────────────────┘
  
  No boxing. No heap allocation for numeric/bool/date values.
  IEquatable<CellValue> for value equality.
```

### RowData — ArrayPool Lifecycle

```
  RowData.Rent(20)              RowData.Dispose()
       │                              │
       ▼                              ▼
  ArrayPool<CellValue>          ArrayPool<CellValue>
    .Shared.Rent(20)              .Shared.Return(array)
       │                              │
       ▼                              ▼
  ┌───────────────────┐         ┌───────────────────┐
  │ CellValue[32]     │         │ CellValue[32]     │
  │ (rented, ≥20)     │         │ (returned to pool)│
  └───────────────────┘         └───────────────────┘
  
  Count = 20 (logical size)     Array recycled, no GC pressure
```

### GC Tuning (Release Builds)

```xml
<!-- Directory.Build.props -->
<ServerGarbageCollection>true</ServerGarbageCollection>
<ConcurrentGarbageCollection>true</ConcurrentGarbageCollection>
<GarbageCollectionAdaptationMode>1</GarbageCollectionAdaptationMode>
```

### Estimated Performance Characteristics

| Scenario | Rows | Columns | Memory (est.) | Throughput (est.) |
|----------|------|---------|---------------|-------------------|
| Small export | 1K | 5 | ~5 MB | ~50K rows/s |
| Medium export | 10K | 20 | ~15 MB | ~40K rows/s |
| Large export | 100K | 20 | ~25 MB | ~35K rows/s |
| Massive export | 1M | 20 | ~50 MB | ~30K rows/s |

Memory remains bounded regardless of row count due to streaming architecture.

---

## 8. API Design

### Public Surface (ExcelCoreClient)

```
ExcelCoreClient : IAsyncDisposable
  │
  ├── ExportAsync(config, dataSourceFactory, ct) → ExportResult
  │     Streams data from IAsyncEnumerable to .xlsx
  │
  ├── ImportAsync(config, processorCallback, ct) → ImportResult
  │     Streams .xlsx rows to consumer callback
  │
  ├── GetProgressAsync(jobId, ct) → ProgressReport?
  │     Poll current progress snapshot
  │
  └── SubscribeProgressAsync(jobId, ct) → IAsyncEnumerable<ProgressReport>
        Real-time progress updates via Channel
```

### Factory Pattern

```csharp
// Quick start — sensible defaults
await using var client = ExcelCoreFactory.CreateDefault();

// High-performance — tuned for large datasets
await using var client = ExcelCoreFactory.CreateHighPerformance();

// Custom — full control via builder
await using var client = ExcelCoreFactory.Builder()
    .WithAdapter(new OpenXmlAdapter())
    .WithProgressTracker(tracker)
    .WithTemplateEngine(templateEngine)
    .WithResiliencePolicy(retryPolicy)
    .WithStreamingOptions(new StreamingOptions { ChannelCapacity = 16384 })
    .Build();
```

### Export Usage

```csharp
var config = new ExportConfiguration
{
    OutputPath = "report.xlsx",
    Sheets =
    [
        new SheetExportConfig
        {
            SheetName = "Sales",
            Columns =
            [
                new ColumnDescriptor { Name = "Date", Index = 0, DataType = CellType.DateTime },
                new ColumnDescriptor { Name = "Amount", Index = 1, DataType = CellType.Number },
                new ColumnDescriptor { Name = "Region", Index = 2, DataType = CellType.Text }
            ]
        }
    ]
};

var result = await client.ExportAsync(config, sheetName => GetSalesDataAsync());
// result.TotalRows, result.Duration, result.FileSizeBytes
```

### Import Usage

```csharp
var config = new ImportConfiguration
{
    InputPath = "data.xlsx",
    AutoDetectSchema = true
};

var result = await client.ImportAsync(config, async (sheetName, schema, rows) =>
{
    long count = 0;
    await foreach (var row in rows)
    {
        // Process each row — constant memory
        ProcessRow(row);
        count++;
        row.Dispose(); // Return RowData array to pool
    }
    return count;
});
```

### Result Types

```
ExportResult
  ├── JobId, OutputPath
  ├── TotalRows, TotalSheets
  ├── Duration, FileSizeBytes
  ├── Success, ErrorMessage
  └── SheetResults: IReadOnlyList<SheetExportResult>

ImportResult
  ├── JobId, InputPath
  ├── TotalRows, TotalSheets
  ├── Duration
  ├── Success, ErrorMessage
  └── SheetResults: IReadOnlyList<SheetImportResult>
```

---

## 9. Failure Handling & Resilience

### Retry Policy with Exponential Backoff + Jitter

```
RetryPolicy
  ├── MaxRetries: int (default 3)
  ├── BaseDelay: TimeSpan (default 500ms)
  ├── MaxDelay: TimeSpan (default 30s)
  └── Execute flow:

  Attempt 1 ─── Execute ───► Success ──► Return result
       │                         
       ├── Exception (transient?) 
       │      │
       │      ├── YES → delay = min(BaseDelay × 2^attempt + jitter, MaxDelay)
       │      │           Wait... → Attempt 2
       │      │
       │      └── NO  → Throw immediately
       │
  Attempt 2 ─── Execute ───► Success ──► Return result
       │
       ├── Exception (transient?)
       │      ├── YES → longer delay → Attempt 3
       │      └── NO  → Throw
       │
  Attempt 3 ─── Execute ───► Success / Throw (max retries exceeded)

  Transient detection:
    IOException, TimeoutException, OperationCanceledException → YES
    Others → NO
```

### Checkpoint/Resume Strategy

```
Export (100K rows, chunked at 10K)
  │
  ├── Chunk 0 (rows 0–9999)    ✓ written → checkpoint { LastRow: 9999 }
  ├── Chunk 1 (rows 10K–19999) ✓ written → checkpoint { LastRow: 19999 }
  ├── Chunk 2 (rows 20K–29999) ✗ FAILURE
  │     │
  │     └── Retry with RetryPolicy
  │           └── Resume from checkpoint.LastRow + 1 = 20000
  │
  ├── Chunk 2 (retry) ✓ written → checkpoint { LastRow: 29999 }
  ├── ...
  └── Chunk 9 ✓ → checkpoint { Completed: true }
```

### ICheckpointStore Implementations

```
InMemoryCheckpointStore
  └── ConcurrentDictionary<jobId, ProcessingCheckpoint>
       ├── SaveAsync(checkpoint)
       ├── GetAsync(jobId)
       └── DeleteAsync(jobId)

ProcessingCheckpoint
  ├── JobId: string
  ├── LastProcessedRow: long
  ├── SheetIndex: int
  ├── State: ProgressState
  └── CreatedAt: DateTimeOffset

(Future: FileSystemCheckpointStore, DatabaseCheckpointStore)
```

### Error Propagation

```
  ExcelCoreEngine.ExportAsync
    │
    ├── Per-sheet error isolation:
    │     try { write sheet } 
    │     catch (non-cancellation) { record SheetExportResult.Error }
    │
    ├── Aggregate: if ANY sheet failed → ExportResult.Success = false
    │
    └── Cancellation: OperationCanceledException propagates immediately
```

---

## 10. Benchmarks

### Benchmark Suite Configuration

```
ExportBenchmark
  ├── Parameters:
  │     ├── RowCount: [1_000, 10_000, 100_000]
  │     └── ColumnCount: [5, 20]
  │
  ├── Benchmark: StreamingExport
  │     Creates ExcelCoreFactory.CreateHighPerformance()
  │     Exports RowCount × ColumnCount to .xlsx
  │     Measures: Duration, Allocated Memory, GC Collections
  │
  └── Diagnostics: [MemoryDiagnoser], [MarkdownExporter.GitHub]

StylePoolBenchmark
  ├── RegisterStyles_100Unique  → 100 distinct styles
  └── RegisterStyles_Deduplicated → 10K identical styles (dedup perf)

CellValueBenchmark
  ├── CreateNumber        → CellValue.FromNumber(42.5)
  ├── CreateString        → CellValue.FromString("Hello")  
  ├── ReadNumber          → .FromNumber() → .AsNumber()
  └── RowDataLifecycle    → Rent(20) → SetValue × 20 → Dispose()
```

### Running Benchmarks

```powershell
cd tests/ExcelCore.Benchmarks
dotnet run -c Release -- --filter "*Export*"
dotnet run -c Release -- --filter "*StylePool*"
dotnet run -c Release -- --filter "*CellValue*"
```

### Expected Output Columns

| Method | RowCount | ColumnCount | Mean | Error | StdDev | Gen0 | Gen1 | Allocated |
|--------|----------|-------------|------|-------|--------|------|------|-----------|
| StreamingExport | 1000 | 5 | ~Xms | - | - | - | - | ~Y KB |
| StreamingExport | 100000 | 20 | ~Xms | - | - | - | - | ~Y KB |

Memory allocation should remain relatively flat as RowCount scales,
confirming O(1) memory streaming behavior.

---

## Appendix A: Solution File Layout

```
ExcelCore/
├── ExcelCore.slnx
├── Directory.Build.props
├── docs/
│   └── ARCHITECTURE.md
├── src/
│   ├── ExcelCore.Abstractions/     ← Core types, interfaces (zero deps)
│   │   ├── CellValue.cs
│   │   ├── RowData.cs
│   │   ├── Configuration.cs
│   │   ├── IExcelAdapter.cs
│   │   ├── IProgressTracker.cs
│   │   ├── Styling.cs
│   │   ├── SchemaAndServices.cs
│   │   └── Results.cs
│   ├── ExcelCore.Streaming/        ← Bounded channel pipelines
│   │   ├── StreamingPipeline.cs
│   │   └── StreamingExportPipeline.cs
│   ├── ExcelCore.Progress/         ← In-memory progress tracker + fan-out
│   │   └── InMemoryProgressTracker.cs
│   ├── ExcelCore.Format/           ← Style pool, SST, number formats
│   │   └── StylePool.cs
│   ├── ExcelCore.Schema/           ← Auto-detect + compiled mappers
│   │   └── SchemaEngine.cs
│   ├── ExcelCore.Template/         ← Template store + manager
│   │   └── TemplateEngine.cs
│   ├── ExcelCore.Resilience/       ← Retry policy + checkpoints
│   │   └── ResilienceEngine.cs
│   ├── ExcelCore.Adapters.OpenXml/ ← OpenXML SDK adapter (SAX R/W)
│   │   └── OpenXmlAdapter.cs
│   ├── ExcelCore.Engine/           ← Central orchestrator
│   │   └── ExcelCoreEngine.cs
│   └── ExcelCore.Api/              ← Public facade + factory
│       ├── ExcelCoreClient.cs
│       └── ExcelCoreFactory.cs
└── tests/
    ├── ExcelCore.Tests/            ← Unit + integration tests (xUnit)
    │   ├── CoreTests.cs
    │   ├── EngineTests.cs
    │   └── IntegrationTests.cs
    └── ExcelCore.Benchmarks/       ← BenchmarkDotNet suite
        └── Program.cs
```

## Appendix B: Scaling Strategy

### Horizontal Scaling (Multi-machine)

```
  Request Queue (RabbitMQ / Azure Service Bus)
       │
       ├──► Worker A: ExcelCoreEngine + CheckpointStore (DB-backed)
       ├──► Worker B: ExcelCoreEngine + CheckpointStore (DB-backed)
       └──► Worker C: ExcelCoreEngine + CheckpointStore (DB-backed)
       
  Each worker:
    1. Dequeue export/import job
    2. Check checkpoint → resume if partial
    3. Stream process with bounded memory
    4. Upload result to blob storage
    5. Update checkpoint → completed
```

### Vertical Scaling (Single machine)

```
  Tuning knobs:
  ├── StreamingOptions.ChannelCapacity   → larger buffer for fast producers
  ├── StreamingOptions.MaxConcurrentSheets → more parallel sheet writes
  ├── ExportConfiguration.ChunkSize      → larger chunks for fewer flushes
  ├── FileStream bufferSize              → larger OS buffer
  └── Server GC + Concurrent GC          → better throughput under load
```
