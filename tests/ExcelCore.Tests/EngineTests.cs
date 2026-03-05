using ExcelCore.Abstractions;
using ExcelCore.Format;
using ExcelCore.Progress;

namespace ExcelCore.Tests;

public class StylePoolTests
{
    [Fact]
    public void Register_SameStyle_ReturnsSameId()
    {
        var pool = new StylePool();
        var style = new CellStyle { Bold = true, FontSize = 12 };

        var id1 = pool.Register(style);
        var id2 = pool.Register(style);

        Assert.Equal(id1, id2);
        Assert.Equal(1, pool.Count);
    }

    [Fact]
    public void Register_DifferentStyles_ReturnsDifferentIds()
    {
        var pool = new StylePool();
        var style1 = new CellStyle { Bold = true };
        var style2 = new CellStyle { Bold = false, Italic = true };

        var id1 = pool.Register(style1);
        var id2 = pool.Register(style2);

        Assert.NotEqual(id1, id2);
        Assert.Equal(2, pool.Count);
    }

    [Fact]
    public void Get_ExistingStyle_ReturnsStyle()
    {
        var pool = new StylePool();
        var style = new CellStyle { FontName = "Arial", FontSize = 11 };
        var id = pool.Register(style);

        var retrieved = pool.GetStyle(id);

        Assert.NotNull(retrieved);
        Assert.Equal("Arial", retrieved.FontName);
    }

    [Fact]
    public void Clear_RemovesAllStyles()
    {
        var pool = new StylePool();
        pool.Register(new CellStyle { Bold = true });
        pool.Register(new CellStyle { Italic = true });

        pool.Clear();

        Assert.Equal(0, pool.Count);
    }
}

public class SharedStringTableTests
{
    [Fact]
    public void GetOrAdd_Same_ReturnsSameIndex()
    {
        var sst = new SharedStringTable();
        var idx1 = sst.GetOrAdd("Hello");
        var idx2 = sst.GetOrAdd("Hello");

        Assert.Equal(idx1, idx2);
        Assert.Equal(1, sst.Count);
    }

    [Fact]
    public void GetOrAdd_Different_ReturnsDifferentIndices()
    {
        var sst = new SharedStringTable();
        var idx1 = sst.GetOrAdd("A");
        var idx2 = sst.GetOrAdd("B");

        Assert.NotEqual(idx1, idx2);
        Assert.Equal(2, sst.Count);
    }

    [Fact]
    public void GetAllOrdered_ReturnsInOrder()
    {
        var sst = new SharedStringTable();
        sst.GetOrAdd("First");
        sst.GetOrAdd("Second");
        sst.GetOrAdd("Third");

        var all = sst.GetAllOrdered();

        Assert.Equal("First", all[0]);
        Assert.Equal("Second", all[1]);
        Assert.Equal("Third", all[2]);
    }
}

public class ProgressTrackerTests
{
    [Fact]
    public async Task Report_CanBeRetrieved()
    {
        using var tracker = new InMemoryProgressTracker();
        var report = new ProgressReport
        {
            JobId = "job1",
            Phase = "Writing",
            CurrentRecord = 100,
            TotalRecords = 1000,
            StartedAt = DateTimeOffset.UtcNow
        };

        await tracker.ReportAsync(report);
        var retrieved = await tracker.GetProgressAsync("job1");

        Assert.NotNull(retrieved);
        Assert.Equal(100, retrieved.CurrentRecord);
        Assert.Equal(1000, retrieved.TotalRecords);
    }

    [Fact]
    public void PercentComplete_CalculatesCorrectly()
    {
        var report = new ProgressReport
        {
            JobId = "job1",
            Phase = "Writing",
            CurrentRecord = 250,
            TotalRecords = 1000,
            StartedAt = DateTimeOffset.UtcNow
        };

        Assert.Equal(25.0, report.PercentComplete);
    }

    [Fact]
    public void ETA_CalculatesForRunningJob()
    {
        var startedAt = DateTimeOffset.UtcNow.AddSeconds(-10);
        var report = new ProgressReport
        {
            JobId = "job1",
            Phase = "Writing",
            CurrentRecord = 500,
            TotalRecords = 1000,
            StartedAt = startedAt,
            Timestamp = DateTimeOffset.UtcNow
        };

        var eta = report.EstimatedTimeRemaining;
        Assert.NotNull(eta);
        Assert.True(eta.Value.TotalSeconds > 0);
    }
}
