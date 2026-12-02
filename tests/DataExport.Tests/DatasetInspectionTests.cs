using System.Data;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class DatasetInspectionTests
{
    private static List<Dictionary<string, object>> Rows() => [
        new() { ["Id"] = 1, ["Name"] = "Alice", ["Score"] = double.NaN },
        new() { ["Id"] = 2L, ["Name"] = DBNull.Value },
        new() { ["Id"] = "three", ["Name"] = " ", ["Late"] = true }
    ];

    [Fact]
    public void CountsMissingNullBlankAndMixedTypesSeparately()
    {
        var report = new DataExporter(Rows()).Inspect();
        Assert.Equal(3, report.RowsInspected);
        Assert.False(report.RowLimitReached);
        var id = report.Columns.Single(c => c.Name == "Id");
        Assert.Equal(new[] { InspectedValueKind.Integer, InspectedValueKind.Text }, id.ObservedKinds);
        Assert.Null(id.InferredKind);
        var name = report.Columns.Single(c => c.Name == "Name");
        Assert.Equal(1, name.NullCount);
        Assert.Equal(1, name.BlankTextCount);
        Assert.Equal(5, name.MaxTextLength);
        Assert.Equal(0, name.MissingCount);
        Assert.Equal(InspectedValueKind.Text, name.InferredKind);
        Assert.Equal(2, report.Columns.Single(c => c.Name == "Late").MissingCount);
        Assert.Equal(1, report.Columns.Single(c => c.Name == "Score").NonFiniteCount);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(2)]
    public async Task AsyncLimitDoesNotConsumeAnExtraRow(int limit)
    {
        int consumed = 0;
        async IAsyncEnumerable<Dictionary<string, object>> Source()
        {
            foreach (var row in Rows()) { consumed++; await Task.Yield(); yield return row; }
        }
        var report = await DataExporter.InspectAsync(Source(), new() { MaxRows = limit });
        Assert.Equal(limit, consumed);
        Assert.Equal(limit, report.RowsInspected);
        Assert.True(report.RowLimitReached);
    }

    [Fact]
    public async Task ReaderMetadataAndPositionPreserved()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int)); table.Columns.Add("Name");
        table.Rows.Add(1, DBNull.Value); table.Rows.Add(2, "B");
        using var reader = table.CreateDataReader();
        var report = await DataExporter.InspectAsync(reader, new() { MaxRows = 1 });
        Assert.Equal(1, report.RowsInspected);
        Assert.Equal(1, report.Columns[1].NullCount);
        Assert.False(reader.IsClosed);
        Assert.True(await reader.ReadAsync());
        Assert.Equal(2, reader.GetInt32(0));
    }

    [Fact]
    public async Task EmptyDatabaseHasDeclaredColumnsButNoInferredKinds()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        using var reader = table.CreateDataReader();
        var report = await DataExporter.InspectAsync(reader);
        Assert.Equal(0, report.RowsInspected);
        Assert.Null(Assert.Single(report.Columns).InferredKind);
    }

    [Fact]
    public void LimitsRejectRatherThanSilentlyDroppingStatistics()
    {
        var exporter = new DataExporter(Rows());
        Assert.Throws<InvalidDataException>(() => exporter.Inspect(new() { MaxColumns = 2 }));
        Assert.Throws<InvalidDataException>(() => exporter.Inspect(new() { MaxObservedCells = 2 }));
    }

    [Fact]
    public async Task CancellationIsHonored()
    {
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => DataExporter.InspectAsync(Source(), cancellationToken: cts.Token));
        static async IAsyncEnumerable<object> Source() { await Task.Yield(); yield return new { Id = 1 }; }
    }
}
