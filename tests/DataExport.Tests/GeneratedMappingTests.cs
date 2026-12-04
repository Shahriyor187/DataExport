using DataExportPackage;
using Xunit;
using System.Text.Json;

namespace DataExport.Tests;

[GenerateExportMap]
internal partial record GeneratedCustomer(
    [property: ExportMapField("Customer.Name", Order = 1)] string? Name,
    [property: ExportMapField("Id", Order = 0)] int Key)
{
    public string Secret => throw new InvalidOperationException("Must not access unmarked property.");
}

[GenerateExportMap]
internal readonly partial record struct GeneratedAmount([property: ExportMapField] decimal Amount);

public sealed class GeneratedMappingTests
{
    [Fact]
    public async Task GeneratedMapIncludesOnlyMarkedFieldsAndPreservesNulls()
    {
        var map = GeneratedCustomer.GeneratedExportMap;
        Assert.Same(map, GeneratedCustomer.GeneratedExportMap);
        Assert.Equal(new[] { "Id", "Customer.Name" }, map.Columns);
        var exporter = DataExporter.FromMapped(new[] { new GeneratedCustomer(null, 42) }, map);
        using var output = new MemoryStream();
        await exporter.ExportAsync(output, ExportFormat.Json, new DataExportOptions { JsonNestDottedNames = true });
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal(42, doc.RootElement[0].GetProperty("Id").GetInt32());
        Assert.Equal(JsonValueKind.Null, doc.RootElement[0].GetProperty("Customer").GetProperty("Name").ValueKind);
    }

    [Fact]
    public void ReadonlyRecordStructRetainsNativeValue()
    {
        var row = GeneratedAmount.GeneratedExportMap.Map(new GeneratedAmount(12.34m));
        Assert.Equal(12.34m, Assert.IsType<decimal>(row["Amount"]));
    }
}
