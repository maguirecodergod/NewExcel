using ExcelCore.Abstractions;

namespace ExcelCore.Tests;

public class CellValueTests
{
    [Fact]
    public void FromNumber_ReturnsCorrectValue()
    {
        var cell = CellValue.FromNumber(42.5);
        Assert.Equal(CellType.Number, cell.Type);
        Assert.Equal(42.5, cell.AsNumber());
    }

    [Fact]
    public void FromString_ReturnsCorrectValue()
    {
        var cell = CellValue.FromString("Hello");
        Assert.Equal(CellType.Text, cell.Type);
        Assert.Equal("Hello", cell.AsString());
    }

    [Fact]
    public void FromBoolean_ReturnsCorrectValue()
    {
        var cell = CellValue.FromBoolean(true);
        Assert.Equal(CellType.Boolean, cell.Type);
        Assert.True(cell.AsBoolean());
    }

    [Fact]
    public void FromDateTime_ReturnsCorrectValue()
    {
        var dt = new DateTime(2026, 3, 5);
        var cell = CellValue.FromDateTime(dt);
        Assert.Equal(CellType.DateTime, cell.Type);
        Assert.Equal(dt, cell.AsDateTime());
    }

    [Fact]
    public void Empty_HasEmptyType()
    {
        Assert.Equal(CellType.Empty, CellValue.Empty.Type);
    }

    [Fact]
    public void Equality_SameValues_AreEqual()
    {
        var a = CellValue.FromNumber(100);
        var b = CellValue.FromNumber(100);
        Assert.Equal(a, b);
        Assert.True(a == b);
    }

    [Fact]
    public void Equality_DifferentValues_AreNotEqual()
    {
        var a = CellValue.FromNumber(100);
        var b = CellValue.FromNumber(200);
        Assert.NotEqual(a, b);
        Assert.True(a != b);
    }

    [Fact]
    public void AsNumber_OnString_ThrowsInvalidCast()
    {
        var cell = CellValue.FromString("text");
        Assert.Throws<InvalidCastException>(() => cell.AsNumber());
    }

    [Fact]
    public void ToObject_ReturnsCorrectTypes()
    {
        Assert.Null(CellValue.Empty.ToObject());
        Assert.Equal(42.0, CellValue.FromNumber(42).ToObject());
        Assert.Equal("test", CellValue.FromString("test").ToObject());
        Assert.Equal(true, CellValue.FromBoolean(true).ToObject());
    }
}

public class RowDataTests
{
    [Fact]
    public void Create_WithCount_HasCorrectSize()
    {
        var row = RowData.Create(5);
        Assert.Equal(5, row.Count);
    }

    [Fact]
    public void SetValue_CanBeRetrieved()
    {
        var row = RowData.Create(3);
        row.SetValue(0, CellValue.FromString("A"));
        row.SetValue(1, CellValue.FromNumber(42));
        row.SetValue(2, CellValue.FromBoolean(true));

        Assert.Equal("A", row[0].AsString());
        Assert.Equal(42.0, row[1].AsNumber());
        Assert.True(row[2].AsBoolean());
    }

    [Fact]
    public void Rent_ReturnsPooledRow()
    {
        var row = RowData.Rent(10);
        Assert.Equal(10, row.Count);
        row.Dispose(); // Returns to pool
    }

    [Fact]
    public void SetValue_OutOfRange_Throws()
    {
        var row = RowData.Create(3);
        Assert.Throws<ArgumentOutOfRangeException>(() => row.SetValue(5, CellValue.Empty));
    }
}

public class RowChunkTests
{
    [Fact]
    public void Add_IncreasesCount()
    {
        var chunk = new RowChunk(0, 0);
        var row = RowData.Create(3);
        chunk.Add(row);
        Assert.Equal(1, chunk.Count);
    }

    [Fact]
    public void Dispose_CleansUpRows()
    {
        var chunk = new RowChunk(0, 0);
        chunk.Add(RowData.Create(3));
        chunk.Add(RowData.Create(3));
        chunk.Dispose();
        Assert.Equal(0, chunk.Count);
    }
}
