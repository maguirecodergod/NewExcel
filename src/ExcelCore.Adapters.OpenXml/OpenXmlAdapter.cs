using System.Globalization;
using System.Runtime.CompilerServices;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OxmlCellValue = DocumentFormat.OpenXml.Spreadsheet.CellValue;
using OxmlSharedStringTable = DocumentFormat.OpenXml.Spreadsheet.SharedStringTable;
using ExcelCore.Abstractions;
using CoreCellType = ExcelCore.Abstractions.CellType;

namespace ExcelCore.Adapters.OpenXml;

/// <summary>
/// OpenXML SDK adapter for ExcelCore.
/// Uses SAX-style reading (OpenXmlReader) for O(1) memory streaming.
/// Uses streaming writer (OpenXmlWriter) for constant-memory export.
/// </summary>
public sealed class OpenXmlAdapter : IExcelAdapter
{
    public string AdapterName => "OpenXML SDK";

    public Task<IWorkbookReader> OpenReadAsync(Stream stream, CancellationToken ct = default)
    {
        var doc = SpreadsheetDocument.Open(stream, isEditable: false);
        IWorkbookReader reader = new OpenXmlWorkbookReader(doc);
        return Task.FromResult(reader);
    }

    public Task<IWorkbookWriter> OpenWriteAsync(Stream stream, CancellationToken ct = default)
    {
        var doc = SpreadsheetDocument.Create(stream, SpreadsheetDocumentType.Workbook);
        IWorkbookWriter writer = new OpenXmlWorkbookWriter(doc);
        return Task.FromResult(writer);
    }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;
}

/// <summary>
/// Streaming workbook reader using OpenXML SAX reader.
/// </summary>
internal sealed class OpenXmlWorkbookReader : IWorkbookReader
{
    private readonly SpreadsheetDocument _document;
    private OxmlSharedStringTable? _sharedStrings;

    public OpenXmlWorkbookReader(SpreadsheetDocument document)
    {
        _document = document;
        LoadSharedStrings();
    }

    private void LoadSharedStrings()
    {
        var sst = _document.WorkbookPart?.SharedStringTablePart?.SharedStringTable;
        _sharedStrings = sst;
    }

    public Task<IReadOnlyList<SheetDescriptor>> GetSheetsAsync(CancellationToken ct = default)
    {
        var sheets = _document.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>() ?? [];
        var descriptors = new List<SheetDescriptor>();
        int index = 0;

        foreach (var sheet in sheets)
        {
            descriptors.Add(new SheetDescriptor
            {
                Name = sheet.Name?.Value ?? $"Sheet{index + 1}",
                Index = index,
                IsHidden = sheet.State?.Value == SheetStateValues.Hidden,
                State = MapSheetState(sheet.State?.Value)
            });
            index++;
        }

        return Task.FromResult<IReadOnlyList<SheetDescriptor>>(descriptors);
    }

    private static Abstractions.SheetState MapSheetState(SheetStateValues? state)
    {
        if (state == SheetStateValues.Hidden) return Abstractions.SheetState.Hidden;
        if (state == SheetStateValues.VeryHidden) return Abstractions.SheetState.VeryHidden;
        return Abstractions.SheetState.Visible;
    }

    public Task<ISheetReader> OpenSheetAsync(int sheetIndex, CancellationToken ct = default)
    {
        var sheets = _document.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList()
            ?? throw new InvalidOperationException("No sheets found");

        if (sheetIndex < 0 || sheetIndex >= sheets.Count)
            throw new ArgumentOutOfRangeException(nameof(sheetIndex));

        return OpenSheetInternalAsync(sheets[sheetIndex], sheetIndex);
    }

    public Task<ISheetReader> OpenSheetAsync(string sheetName, CancellationToken ct = default)
    {
        var sheets = _document.WorkbookPart?.Workbook.Sheets?.Elements<Sheet>().ToList()
            ?? throw new InvalidOperationException("No sheets found");

        var index = sheets.FindIndex(s =>
            string.Equals(s.Name?.Value, sheetName, StringComparison.OrdinalIgnoreCase));

        if (index < 0)
            throw new ArgumentException($"Sheet '{sheetName}' not found", nameof(sheetName));

        return OpenSheetInternalAsync(sheets[index], index);
    }

    private Task<ISheetReader> OpenSheetInternalAsync(Sheet sheet, int index)
    {
        var relationshipId = sheet.Id?.Value
            ?? throw new InvalidOperationException("Sheet has no relationship ID");

        var worksheetPart = (WorksheetPart)_document.WorkbookPart!.GetPartById(relationshipId);

        var descriptor = new SheetDescriptor
        {
            Name = sheet.Name?.Value ?? $"Sheet{index + 1}",
            Index = index
        };

        ISheetReader reader = new OpenXmlSheetReader(worksheetPart, descriptor, _sharedStrings);
        return Task.FromResult(reader);
    }

    public ValueTask DisposeAsync()
    {
        _document.Dispose();
        return ValueTask.CompletedTask;
    }
}

/// <summary>
/// SAX-style streaming sheet reader. Uses OpenXmlReader for O(1) memory.
/// Never materializes the entire sheet DOM.
/// </summary>
internal sealed class OpenXmlSheetReader : ISheetReader
{
    private readonly WorksheetPart _worksheetPart;
    private readonly OxmlSharedStringTable? _sharedStrings;

    public SheetDescriptor Descriptor { get; }

    public OpenXmlSheetReader(WorksheetPart worksheetPart, SheetDescriptor descriptor, OxmlSharedStringTable? sharedStrings)
    {
        _worksheetPart = worksheetPart;
        Descriptor = descriptor;
        _sharedStrings = sharedStrings;
    }

    public async IAsyncEnumerable<RowData> ReadRowsAsync([EnumeratorCancellation] CancellationToken ct = default)
    {
        using var reader = OpenXmlReader.Create(_worksheetPart);

        while (reader.Read())
        {
            ct.ThrowIfCancellationRequested();

            if (reader.ElementType == typeof(Row))
            {
                if (reader.IsStartElement)
                {
                    var row = ParseRow(reader);
                    if (row is not null)
                        yield return row;
                }
            }
        }

        await Task.CompletedTask; // Make it truly async-capable
    }

    public async IAsyncEnumerable<RowChunk> ReadChunksAsync(
        int chunkSize = 4096,
        [EnumeratorCancellation] CancellationToken ct = default)
    {
        int chunkIndex = 0;
        int startRow = 0;
        var chunk = new RowChunk(chunkIndex, startRow, chunkSize);

        await foreach (var row in ReadRowsAsync(ct).ConfigureAwait(false))
        {
            chunk.Add(row);

            if (chunk.Count >= chunkSize)
            {
                yield return chunk;
                chunkIndex++;
                startRow += chunkSize;
                chunk = new RowChunk(chunkIndex, startRow, chunkSize);
            }
        }

        if (chunk.Count > 0)
        {
            yield return chunk;
        }
    }

    private RowData? ParseRow(OpenXmlReader reader)
    {
        var cells = new List<Abstractions.CellValue>();

        // Read through the row's child elements
        while (reader.Read())
        {
            if (reader.ElementType == typeof(Row) && reader.IsEndElement)
                break;

            if (reader.ElementType == typeof(Cell) && reader.IsStartElement)
            {
                var cell = reader.LoadCurrentElement() as Cell;
                if (cell is not null)
                    cells.Add(ParseCellValue(cell));
            }
        }

        if (cells.Count == 0) return null;

        var row = RowData.Create(cells.Count);
        for (int i = 0; i < cells.Count; i++)
        {
            row.SetValue(i, cells[i]);
        }
        return row;
    }

    private Abstractions.CellValue ParseCellValue(Cell cell)
    {
        var value = cell.CellValue?.Text;
        if (string.IsNullOrEmpty(value)) return Abstractions.CellValue.Empty;

        var dataType = cell.DataType?.Value;

        if (dataType == CellValues.SharedString)
        {
            if (int.TryParse(value, out var index) && _sharedStrings is not null)
            {
                var ssItem = _sharedStrings.ElementAt(index);
                return Abstractions.CellValue.FromString(ssItem.InnerText);
            }
            return Abstractions.CellValue.FromString(value);
        }

        if (dataType == CellValues.Boolean)
        {
            return Abstractions.CellValue.FromBoolean(value == "1" || value.Equals("true", StringComparison.OrdinalIgnoreCase));
        }

        if (dataType == CellValues.String || dataType == CellValues.InlineString)
        {
            return Abstractions.CellValue.FromString(value);
        }

        // Numeric - could be number or date (dates are stored as numbers in Excel)
        if (double.TryParse(value, CultureInfo.InvariantCulture, out var numericValue))
        {
            // Check if this is a date-formatted number
            var numFmtId = GetNumberFormatId(cell);
            if (IsDateFormat(numFmtId))
            {
                try
                {
                    return Abstractions.CellValue.FromDateTime(DateTime.FromOADate(numericValue));
                }
                catch
                {
                    return Abstractions.CellValue.FromNumber(numericValue);
                }
            }
            return Abstractions.CellValue.FromNumber(numericValue);
        }

        return Abstractions.CellValue.FromString(value);
    }

    private static int GetNumberFormatId(Cell cell)
    {
        // In a full implementation, this would look up the style index → format ID
        // For now, return 0 (General)
        return cell.StyleIndex?.HasValue == true ? (int)cell.StyleIndex.Value : 0;
    }

    private static bool IsDateFormat(int numFmtId)
    {
        // Standard date format IDs per ECMA-376
        return numFmtId is >= 14 and <= 22 or >= 45 and <= 47;
    }

    public ValueTask DisposeAsync() => ValueTask.CompletedTask;
}

/// <summary>
/// Streaming workbook writer using OpenXmlWriter for constant memory.
/// </summary>
internal sealed class OpenXmlWorkbookWriter : IWorkbookWriter
{
    private readonly SpreadsheetDocument _document;
    private WorkbookPart? _workbookPart;
    private readonly List<OpenXmlSheetWriter> _sheetWriters = [];
    private Sheets? _sheets;

    public OpenXmlWorkbookWriter(SpreadsheetDocument document)
    {
        _document = document;
        Initialize();
    }

    private void Initialize()
    {
        _workbookPart = _document.AddWorkbookPart();
        _workbookPart.Workbook = new Workbook();
        _sheets = new Sheets();
        _workbookPart.Workbook.AppendChild(_sheets);
    }

    public Task<ISheetWriter> CreateSheetAsync(SheetDescriptor descriptor, CancellationToken ct = default)
    {
        var worksheetPart = _workbookPart!.AddNewPart<WorksheetPart>();
        var sheetId = (uint)(_sheetWriters.Count + 1);
        var relationshipId = _workbookPart.GetIdOfPart(worksheetPart);

        _sheets!.AppendChild(new Sheet
        {
            Id = relationshipId,
            SheetId = sheetId,
            Name = descriptor.Name
        });

        var writer = new OpenXmlSheetWriter(worksheetPart, descriptor);
        _sheetWriters.Add(writer);
        return Task.FromResult<ISheetWriter>(writer);
    }

    public async Task FinalizeAsync(CancellationToken ct = default)
    {
        foreach (var writer in _sheetWriters)
        {
            await writer.DisposeAsync().ConfigureAwait(false);
        }

        _workbookPart!.Workbook.Save();
        _document.Dispose();
    }

    public async ValueTask DisposeAsync()
    {
        foreach (var writer in _sheetWriters)
        {
            await writer.DisposeAsync().ConfigureAwait(false);
        }
        _document.Dispose();
    }
}

/// <summary>
/// Streaming sheet writer. Uses OpenXmlWriter for constant-memory row writes.
/// Rows are written directly to the output stream without DOM materialization.
/// </summary>
internal sealed class OpenXmlSheetWriter : ISheetWriter
{
    private readonly OpenXmlWriter _writer;
    private bool _started;
    private bool _disposed;

    public SheetDescriptor Descriptor { get; }

    public OpenXmlSheetWriter(WorksheetPart worksheetPart, SheetDescriptor descriptor)
    {
        _writer = OpenXmlWriter.Create(worksheetPart);
        Descriptor = descriptor;
    }

    private void EnsureStarted()
    {
        if (_started) return;
        _started = true;
        _writer.WriteStartElement(new Worksheet());
        _writer.WriteStartElement(new SheetData());
    }

    public ValueTask WriteRowAsync(RowData row, CancellationToken ct = default)
    {
        EnsureStarted();
        ct.ThrowIfCancellationRequested();

        _writer.WriteStartElement(new Row { RowIndex = (uint)(row.RowIndex + 1) });

        for (int i = 0; i < row.Count; i++)
        {
            WriteCellValue(row.Cells[i], row.RowIndex, i);
        }

        _writer.WriteEndElement(); // Row
        return ValueTask.CompletedTask;
    }

    public ValueTask WriteChunkAsync(RowChunk chunk, CancellationToken ct = default)
    {
        EnsureStarted();
        ct.ThrowIfCancellationRequested();

        foreach (var row in chunk.Rows)
        {
            _writer.WriteStartElement(new Row { RowIndex = (uint)(row.RowIndex + 1) });

            for (int i = 0; i < row.Count; i++)
            {
                WriteCellValue(row.Cells[i], row.RowIndex, i);
            }

            _writer.WriteEndElement(); // Row
        }

        return ValueTask.CompletedTask;
    }

    public ValueTask FlushAsync(CancellationToken ct = default)
    {
        // OpenXmlWriter auto-flushes to underlying stream
        return ValueTask.CompletedTask;
    }

    public ValueTask ApplyStyleAsync(string styleId, CellRange range, CancellationToken ct = default)
    {
        // Style application in streaming mode is limited.
        // For complex styling, use template-based approach.
        return ValueTask.CompletedTask;
    }

    private void WriteCellValue(Abstractions.CellValue value, int rowIndex, int colIndex)
    {
        var cellRef = GetCellReference(rowIndex, colIndex);

        switch (value.Type)
        {
            case CoreCellType.Number:
                _writer.WriteStartElement(new Cell { CellReference = cellRef, DataType = CellValues.Number });
                _writer.WriteElement(new OxmlCellValue(value.AsNumber().ToString(CultureInfo.InvariantCulture)));
                _writer.WriteEndElement();
                break;

            case CoreCellType.Text:
                _writer.WriteStartElement(new Cell { CellReference = cellRef, DataType = CellValues.InlineString });
                _writer.WriteElement(new InlineString(new Text(value.AsString())));
                _writer.WriteEndElement();
                break;

            case CoreCellType.Boolean:
                _writer.WriteStartElement(new Cell { CellReference = cellRef, DataType = CellValues.Boolean });
                _writer.WriteElement(new OxmlCellValue(value.AsBoolean() ? "1" : "0"));
                _writer.WriteEndElement();
                break;

            case CoreCellType.DateTime:
                _writer.WriteStartElement(new Cell { CellReference = cellRef, DataType = CellValues.Number });
                _writer.WriteElement(new OxmlCellValue(value.AsDateTime().ToOADate().ToString(CultureInfo.InvariantCulture)));
                _writer.WriteEndElement();
                break;

            case CoreCellType.Formula:
                _writer.WriteStartElement(new Cell { CellReference = cellRef });
                _writer.WriteElement(new CellFormula(value.AsFormula()));
                _writer.WriteEndElement();
                break;

            default:
                // Empty cell - skip writing
                break;
        }
    }

    private static string GetCellReference(int rowIndex, int colIndex)
    {
        var col = "";
        var c = colIndex;
        while (c >= 0)
        {
            col = (char)('A' + c % 26) + col;
            c = c / 26 - 1;
        }
        return $"{col}{rowIndex + 1}";
    }

    public ValueTask DisposeAsync()
    {
        if (_disposed) return ValueTask.CompletedTask;
        _disposed = true;

        if (_started)
        {
            _writer.WriteEndElement(); // SheetData
            _writer.WriteEndElement(); // Worksheet
        }
        _writer.Close();
        _writer.Dispose();
        return ValueTask.CompletedTask;
    }
}
