namespace ExcelCore.Abstractions;

/// <summary>
/// Represents a single cell value with type-safe access and zero-allocation paths.
/// Uses a discriminated union pattern to avoid boxing for common types.
/// </summary>
public readonly struct CellValue : IEquatable<CellValue>
{
    private readonly CellType _type;
    private readonly double _numericValue;
    private readonly string? _stringValue;
    private readonly bool _boolValue;
    private readonly DateTime _dateValue;

    public CellType Type => _type;

    public static CellValue Empty => default;

    private CellValue(CellType type, double numericValue = 0, string? stringValue = null,
        bool boolValue = false, DateTime dateValue = default)
    {
        _type = type;
        _numericValue = numericValue;
        _stringValue = stringValue;
        _boolValue = boolValue;
        _dateValue = dateValue;
    }

    public static CellValue FromNumber(double value) => new(CellType.Number, numericValue: value);
    public static CellValue FromString(string value) => new(CellType.Text, stringValue: value);
    public static CellValue FromBoolean(bool value) => new(CellType.Boolean, boolValue: value);
    public static CellValue FromDateTime(DateTime value) => new(CellType.DateTime, dateValue: value);
    public static CellValue FromFormula(string formula) => new(CellType.Formula, stringValue: formula);
    public static CellValue FromError(string error) => new(CellType.Error, stringValue: error);

    public double AsNumber() => _type == CellType.Number ? _numericValue : throw new InvalidCastException($"Cannot cast {_type} to Number");
    public string AsString() => _stringValue ?? string.Empty;
    public bool AsBoolean() => _type == CellType.Boolean ? _boolValue : throw new InvalidCastException($"Cannot cast {_type} to Boolean");
    public DateTime AsDateTime() => _type == CellType.DateTime ? _dateValue : throw new InvalidCastException($"Cannot cast {_type} to DateTime");
    public string AsFormula() => _type == CellType.Formula ? _stringValue ?? string.Empty : throw new InvalidCastException($"Cannot cast {_type} to Formula");

    public object? ToObject() => _type switch
    {
        CellType.Empty => null,
        CellType.Number => _numericValue,
        CellType.Text => _stringValue,
        CellType.Boolean => _boolValue,
        CellType.DateTime => _dateValue,
        CellType.Formula => _stringValue,
        CellType.Error => _stringValue,
        _ => null
    };

    public bool Equals(CellValue other) =>
        _type == other._type &&
        _numericValue.Equals(other._numericValue) &&
        _stringValue == other._stringValue &&
        _boolValue == other._boolValue &&
        _dateValue == other._dateValue;

    public override bool Equals(object? obj) => obj is CellValue other && Equals(other);
    public override int GetHashCode() => HashCode.Combine(_type, _numericValue, _stringValue, _boolValue, _dateValue);
    public static bool operator ==(CellValue left, CellValue right) => left.Equals(right);
    public static bool operator !=(CellValue left, CellValue right) => !left.Equals(right);

    public override string ToString() => _type switch
    {
        CellType.Empty => string.Empty,
        CellType.Number => _numericValue.ToString("G", System.Globalization.CultureInfo.InvariantCulture),
        CellType.Text => _stringValue ?? string.Empty,
        CellType.Boolean => _boolValue.ToString(),
        CellType.DateTime => _dateValue.ToString("O"),
        CellType.Formula => $"={_stringValue}",
        CellType.Error => $"#ERR:{_stringValue}",
        _ => string.Empty
    };
}

public enum CellType : byte
{
    Empty = 0,
    Number = 1,
    Text = 2,
    Boolean = 3,
    DateTime = 4,
    Formula = 5,
    Error = 6
}
