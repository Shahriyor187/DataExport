using DataExportPackage;
using System.Text.Json;
using Xunit;

namespace DataExport.Tests;

public sealed class ExplicitMappingTests
{
    private sealed class Record(int id, string? name)
    {
        public int Id => id;
        public string? Name => name;
        public string MustNeverRead => throw new InvalidOperationException("Reflection must not access this property.");
    }
    private static ExportRowMap<Record> Plan() => new(new ExportField<Record>[]
    {
        new("Id", x => x.Id), new("Customer.Name", x => x.Name)
    });

    [Fact]
    public async Task BufferedExplicitMappingPreservesOrderAndNulls()
    {
        var map = Plan();
        var exporter = DataExporter.FromMapped(new[] { new Record(7, null) }, map);
        using var output = new MemoryStream();
        await exporter.ExportAsync(output, ExportFormat.Json, new DataExportOptions { JsonNestDottedNames = true });
        using var doc = JsonDocument.Parse(output.ToArray());
        var row = doc.RootElement[0];
        Assert.Equal(new[] { "Id", "Customer" }, row.EnumerateObject().Select(p => p.Name));
        Assert.Equal(7, row.GetProperty("Id").GetInt32());
        Assert.Equal(JsonValueKind.Null, row.GetProperty("Customer").GetProperty("Name").ValueKind);
    }

    [Fact]
    public async Task StreamingAdapterComposesWithExistingProjectionAndSchema()
    {
        var map = Plan();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        await DataExporter.WriteJsonAsync(map.ProjectAsync(Source()), output,
            new DataExportOptions { ColumnMappings = [new("Id") { Schema = new() { Minimum = 2 } },
                new("Customer.Name", "Name")], ValidationReport = report });
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal(2, doc.RootElement.GetArrayLength());
        Assert.Equal(2, doc.RootElement[0].GetProperty("Id").GetInt32());
        Assert.Equal(1, report.SkippedRows);
    }

    [Fact]
    public void PlanSnapshotsDefinitionsAndRejectsDuplicates()
    {
        var fields = new List<ExportField<Record>> { new("Id", x => x.Id) };
        var map = new ExportRowMap<Record>(fields);
        fields.Clear();
        Assert.Equal(4, map.Map(new Record(4, null))["Id"]);
        Assert.Throws<ArgumentException>(() => new ExportRowMap<Record>(new ExportField<Record>[] { new("Id", x => x.Id), new("id", x => x.Id) }));
        Assert.Throws<ArgumentException>(() => new ExportRowMap<Record>(Array.Empty<ExportField<Record>>()));
    }

    [Fact]
    public async Task EarlyExitDisposesSourceAndDoesNotMapExtraRows()
    {
        int calls = 0; bool disposed = false;
        var map = new ExportRowMap<Record>(new ExportField<Record>[] { new("Id", x => { calls++; return x.Id; }) });
        async IAsyncEnumerable<Record> Rows()
        {
            try { await Task.Yield(); yield return new(1, "A"); yield return new(2, "B"); }
            finally { disposed = true; }
        }
        await foreach (var row in map.ProjectAsync(Rows())) break;
        Assert.Equal(1, calls);
        Assert.True(disposed);
    }

    [Fact]
    public async Task CancelledAdapterDoesNotCallSelector()
    {
        using var cts = new CancellationTokenSource(); cts.Cancel();
        int calls = 0;
        var map = new ExportRowMap<Record>(new ExportField<Record>[] { new("Id", x => ++calls) });
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
        { await foreach (var row in map.ProjectAsync(Source(), cts.Token)) { } });
        Assert.Equal(0, calls);
    }

    private static async IAsyncEnumerable<Record> Source()
    {
        for (int i = 1; i <= 3; i++) { await Task.Yield(); yield return new(i, "Name"); }
    }
}
