namespace ExcelCore.Abstractions;

/// <summary>
/// Style definition for cells. Immutable, poolable, reusable across multiple cells.
/// </summary>
public sealed record CellStyle
{
    public string? FontName { get; init; }
    public double? FontSize { get; init; }
    public bool Bold { get; init; }
    public bool Italic { get; init; }
    public bool Underline { get; init; }
    public string? FontColor { get; init; }
    public string? BackgroundColor { get; init; }
    public FillPattern FillPattern { get; init; } = FillPattern.Solid;
    public string? NumberFormat { get; init; }
    public HorizontalAlignment HorizontalAlignment { get; init; }
    public VerticalAlignment VerticalAlignment { get; init; }
    public bool WrapText { get; init; }
    public BorderStyle? BorderTop { get; init; }
    public BorderStyle? BorderBottom { get; init; }
    public BorderStyle? BorderLeft { get; init; }
    public BorderStyle? BorderRight { get; init; }
    public int? IndentLevel { get; init; }
    public int? TextRotation { get; init; }

    /// <summary>
    /// Compute a stable hash for style deduplication / pooling.
    /// Two identical style definitions will share the same pool entry.
    /// </summary>
    public string ComputePoolKey()
    {
        return $"{FontName}|{FontSize}|{Bold}|{Italic}|{Underline}|{FontColor}|{BackgroundColor}|{FillPattern}|{NumberFormat}|{HorizontalAlignment}|{VerticalAlignment}|{WrapText}|{BorderTop}|{BorderBottom}|{BorderLeft}|{BorderRight}|{IndentLevel}|{TextRotation}";
    }
}

public sealed record BorderStyle
{
    public BorderLineStyle LineStyle { get; init; } = BorderLineStyle.Thin;
    public string? Color { get; init; }
}

public enum FillPattern : byte { None, Solid, DarkGray, MediumGray, LightGray }
public enum HorizontalAlignment : byte { General, Left, Center, Right, Fill, Justify }
public enum VerticalAlignment : byte { Top, Center, Bottom, Justify }
public enum BorderLineStyle : byte { None, Thin, Medium, Thick, Dashed, Dotted, DoubleLine }

/// <summary>
/// Conditional formatting rule.
/// </summary>
public sealed record ConditionalFormatRule
{
    public required CellRange Range { get; init; }
    public required ConditionalFormatType Type { get; init; }
    public required string Formula { get; init; }
    public required CellStyle Style { get; init; }
    public int Priority { get; init; }
}

public enum ConditionalFormatType : byte
{
    CellValue,
    Expression,
    ColorScale,
    DataBar,
    IconSet,
    Top10,
    AboveAverage,
    DuplicateValues,
    UniqueValues
}
