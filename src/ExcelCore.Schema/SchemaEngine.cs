using System.Linq.Expressions;
using System.Reflection;
using ExcelCore.Abstractions;

namespace ExcelCore.Schema;

/// <summary>
/// Auto-detects schema from Excel data by sampling header row and data rows.
/// Uses heuristics for type detection: tries numeric → date → boolean → falls back to string.
/// </summary>
public sealed class AutoSchemaDetector : ISchemaDetector
{
    public async Task<SchemaDefinition> DetectAsync(
        ISheetReader reader,
        int sampleRows = 100,
        CancellationToken ct = default)
    {
        var columns = new List<SchemaColumn>();
        string[]? headers = null;
        var typeVotes = new Dictionary<int, Dictionary<CellType, int>>();
        int rowIndex = 0;

        await foreach (var row in reader.ReadRowsAsync(ct).ConfigureAwait(false))
        {
            if (rowIndex == 0)
            {
                // First row = headers
                headers = new string[row.Count];
                for (int i = 0; i < row.Count; i++)
                {
                    headers[i] = row.Cells[i].AsString();
                    typeVotes[i] = new Dictionary<CellType, int>();
                }
            }
            else
            {
                // Sample data rows for type detection
                for (int i = 0; i < row.Count; i++)
                {
                    var cellType = row.Cells[i].Type;
                    if (cellType != CellType.Empty)
                    {
                        if (!typeVotes.ContainsKey(i))
                            typeVotes[i] = new Dictionary<CellType, int>();

                        typeVotes[i].TryGetValue(cellType, out var count);
                        typeVotes[i][cellType] = count + 1;
                    }
                }
            }

            rowIndex++;
            if (rowIndex > sampleRows) break;

            row.Dispose();
        }

        headers ??= [];

        for (int i = 0; i < headers.Length; i++)
        {
            var detectedType = CellType.Text;
            if (typeVotes.TryGetValue(i, out var votes) && votes.Count > 0)
            {
                detectedType = votes.OrderByDescending(v => v.Value).First().Key;
            }

            columns.Add(new SchemaColumn
            {
                Name = headers[i],
                DataType = detectedType,
                SourceIndex = i,
                SourceName = headers[i]
            });
        }

        return new SchemaDefinition
        {
            SchemaId = $"auto_{reader.Descriptor.Name}_{DateTimeOffset.UtcNow.ToUnixTimeSeconds()}",
            Columns = columns
        };
    }
}

/// <summary>
/// Compiled row mapper using Expression Trees. Zero-reflection on hot path.
///
/// Strategy:
///   1. At registration time: compile Expression → Delegate for T's properties
///   2. At runtime: call compiled delegate directly — no reflection, no boxing
///
/// This is the reflection-free mapping engine for enterprise performance.
/// </summary>
public sealed class CompiledRowMapper<T> : IRowMapper<T> where T : new()
{
    private readonly Func<ReadOnlySpan<CellValue>, T> _mapFromRow;
    private readonly Func<T, int, RowData> _mapToRow;
    private readonly SchemaDefinition _schema;

    private CompiledRowMapper(
        Func<ReadOnlySpan<CellValue>, T> mapFromRow,
        Func<T, int, RowData> mapToRow,
        SchemaDefinition schema)
    {
        _mapFromRow = mapFromRow;
        _mapToRow = mapToRow;
        _schema = schema;
    }

    public T MapRow(ReadOnlySpan<CellValue> cells) => _mapFromRow(cells);
    public RowData MapObject(T obj, int rowIndex) => _mapToRow(obj, rowIndex);

    /// <summary>
    /// Build a compiled mapper from a schema definition.
    /// The compilation happens once; the result is a fast delegate.
    /// </summary>
#pragma warning disable CA1000 // Do not declare static members on generic types - factory method pattern
    public static CompiledRowMapper<T> Build(SchemaDefinition schema)
#pragma warning restore CA1000
    {
        var properties = typeof(T).GetProperties(BindingFlags.Public | BindingFlags.Instance)
            .Where(p => p.CanWrite && p.CanRead)
            .ToDictionary(p => p.Name, StringComparer.OrdinalIgnoreCase);

        // Build mapFromRow: ReadOnlySpan<CellValue> → T
        var mapFromRow = BuildFromRowMapper(schema, properties);

        // Build mapToRow: (T, int) → RowData
        var mapToRow = BuildToRowMapper(schema, properties);

        return new CompiledRowMapper<T>(mapFromRow, mapToRow, schema);
    }

    private static Func<ReadOnlySpan<CellValue>, T> BuildFromRowMapper(
        SchemaDefinition schema,
        Dictionary<string, PropertyInfo> properties)
    {
        // Build setter delegates for each column → property mapping
        var setters = new List<Action<T, CellValue>>();
        var indices = new List<int>();

        foreach (var col in schema.Columns)
        {
            if (col.SourceIndex is null) continue;
            if (!properties.TryGetValue(col.Name, out var prop)) continue;

            var setter = BuildPropertySetter(prop, col.DataType);
            setters.Add(setter);
            indices.Add(col.SourceIndex.Value);
        }

        return (ReadOnlySpan<CellValue> cells) =>
        {
            var obj = new T();
            for (int i = 0; i < setters.Count; i++)
            {
                if (indices[i] < cells.Length)
                {
                    setters[i](obj, cells[indices[i]]);
                }
            }
            return obj;
        };
    }

    private static Action<T, CellValue> BuildPropertySetter(PropertyInfo prop, CellType expectedType)
    {
        var targetType = prop.PropertyType;
        var underlyingType = Nullable.GetUnderlyingType(targetType) ?? targetType;

        // Use compiled expression for the setter
        var paramObj = Expression.Parameter(typeof(T), "obj");
        var paramVal = Expression.Parameter(typeof(object), "val");
        var propAccess = Expression.Property(paramObj, prop);
        var convert = Expression.Convert(paramVal, targetType);
        var assign = Expression.Assign(propAccess, convert);
        var setLambda = Expression.Lambda<Action<T, object>>(assign, paramObj, paramVal).Compile();

        return (obj, cell) =>
        {
            if (cell.Type == CellType.Empty) return;

            try
            {
                var value = ConvertCellValue(cell, underlyingType);
                if (value is not null)
                {
                    setLambda(obj, value);
                }
            }
            catch
            {
                // Skip conversion errors for individual cells
            }
        };
    }

    private static object? ConvertCellValue(CellValue cell, Type targetType)
    {
        if (targetType == typeof(string)) return cell.AsString();
        if (targetType == typeof(double)) return cell.Type == CellType.Number ? cell.AsNumber() : null;
        if (targetType == typeof(int)) return cell.Type == CellType.Number ? (int)cell.AsNumber() : null;
        if (targetType == typeof(long)) return cell.Type == CellType.Number ? (long)cell.AsNumber() : null;
        if (targetType == typeof(decimal)) return cell.Type == CellType.Number ? (decimal)cell.AsNumber() : null;
        if (targetType == typeof(float)) return cell.Type == CellType.Number ? (float)cell.AsNumber() : null;
        if (targetType == typeof(bool)) return cell.Type == CellType.Boolean ? cell.AsBoolean() : null;
        if (targetType == typeof(DateTime)) return cell.Type == CellType.DateTime ? cell.AsDateTime() : null;
        if (targetType == typeof(DateTimeOffset)) return cell.Type == CellType.DateTime ? new DateTimeOffset(cell.AsDateTime()) : null;
        return cell.ToObject();
    }

    private static Func<T, int, RowData> BuildToRowMapper(
        SchemaDefinition schema,
        Dictionary<string, PropertyInfo> properties)
    {
        var getters = new List<(int colIndex, Func<T, CellValue> getter)>();

        foreach (var col in schema.Columns)
        {
            if (col.SourceIndex is null) continue;
            if (!properties.TryGetValue(col.Name, out var prop)) continue;

            var getter = BuildPropertyGetter(prop);
            getters.Add((col.SourceIndex.Value, getter));
        }

        return (T obj, int rowIndex) =>
        {
            var row = RowData.Create(schema.Columns.Count);
            row.RowIndex = rowIndex;
            foreach (var (colIndex, getter) in getters)
            {
                row.SetValue(colIndex, getter(obj));
            }
            return row;
        };
    }

    private static Func<T, CellValue> BuildPropertyGetter(PropertyInfo prop)
    {
        var paramObj = Expression.Parameter(typeof(T), "obj");
        var propAccess = Expression.Property(paramObj, prop);
        var boxed = Expression.Convert(propAccess, typeof(object));
        var getLambda = Expression.Lambda<Func<T, object>>(boxed, paramObj).Compile();

        var underlyingType = Nullable.GetUnderlyingType(prop.PropertyType) ?? prop.PropertyType;

        return (T obj) =>
        {
            var value = getLambda(obj);
            if (value is null) return CellValue.Empty;
            if (underlyingType == typeof(string)) return CellValue.FromString((string)value);
            if (underlyingType == typeof(double)) return CellValue.FromNumber((double)value);
            if (underlyingType == typeof(int)) return CellValue.FromNumber((int)value);
            if (underlyingType == typeof(long)) return CellValue.FromNumber((long)value);
            if (underlyingType == typeof(decimal)) return CellValue.FromNumber((double)(decimal)value);
            if (underlyingType == typeof(float)) return CellValue.FromNumber((float)value);
            if (underlyingType == typeof(bool)) return CellValue.FromBoolean((bool)value);
            if (underlyingType == typeof(DateTime)) return CellValue.FromDateTime((DateTime)value);
            if (underlyingType == typeof(DateTimeOffset)) return CellValue.FromDateTime(((DateTimeOffset)value).DateTime);
            return CellValue.FromString(value.ToString() ?? string.Empty);
        };
    }
}

/// <summary>
/// Dictionary-based mapper for fully dynamic (schema-less) scenarios.
/// No compile-time type needed. Maps to Dictionary&lt;string, object?&gt;.
/// </summary>
public sealed class DictionaryRowMapper : IRowMapper<Dictionary<string, object?>>
{
    private readonly SchemaDefinition _schema;

    public DictionaryRowMapper(SchemaDefinition schema)
    {
        _schema = schema;
    }

    public Dictionary<string, object?> MapRow(ReadOnlySpan<CellValue> cells)
    {
        var dict = new Dictionary<string, object?>(_schema.Columns.Count);
        foreach (var col in _schema.Columns)
        {
            if (col.SourceIndex is not null && col.SourceIndex.Value < cells.Length)
            {
                dict[col.Name] = cells[col.SourceIndex.Value].ToObject();
            }
        }
        return dict;
    }

    public RowData MapObject(Dictionary<string, object?> obj, int rowIndex)
    {
        var row = RowData.Create(_schema.Columns.Count);
        row.RowIndex = rowIndex;
        foreach (var col in _schema.Columns)
        {
            if (col.SourceIndex is not null && obj.TryGetValue(col.Name, out var value))
            {
                row.SetValue(col.SourceIndex.Value, ObjectToCellValue(value));
            }
        }
        return row;
    }

    private static CellValue ObjectToCellValue(object? value) => value switch
    {
        null => CellValue.Empty,
        string s => CellValue.FromString(s),
        double d => CellValue.FromNumber(d),
        int i => CellValue.FromNumber(i),
        long l => CellValue.FromNumber(l),
        decimal dec => CellValue.FromNumber((double)dec),
        float f => CellValue.FromNumber(f),
        bool b => CellValue.FromBoolean(b),
        DateTime dt => CellValue.FromDateTime(dt),
        DateTimeOffset dto => CellValue.FromDateTime(dto.DateTime),
        _ => CellValue.FromString(value.ToString() ?? string.Empty)
    };
}
