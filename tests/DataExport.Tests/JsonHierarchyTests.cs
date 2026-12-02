using System.Data;
using System.Text.Json;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class JsonHierarchyTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private static Dictionary<string, object> Row() => new()
    {
        ["Id"] = 7, ["Address.City"] = "Tashkent", ["Address.PostalCode"] = 100000,
        ["Address.Extra.Note"] = null!, ["Active"] = true
    };
    private static async IAsyncEnumerable<Dictionary<string, object>> Rows()
    {
        yield return Row();
        await Task.CompletedTask;
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    public async Task HierarchyAcrossJsonPaths(int mode)
    {
        var options = new DataExportOptions { JsonNestDottedNames = true };
        var path = Path.Combine(dir, "data");
        if (mode == 0) DataExporter.FromObjects(new[] { Row() }).ToJson(path, options);
        if (mode == 1) await DataExporter.FromObjects(new[] { Row() }).ExportFileAsync(path, ExportFormat.Json, options);
        if (mode == 2) await DataExporter.WriteJsonFileAsync(Rows(), path, options: options);
        if (mode == 3) await DataExporter.WriteJsonFileAsync(Rows(), path, ExportFormat.Ndjson, options);
        if (mode == 4)
        {
            var batch = await DataExporter.WriteRolloverAsync(Rows(), path, ExportFormat.Json, options: options);
            path = Assert.Single(batch.Parts).OutputPath;
        }
        if (mode == 5) DataExporter.FromObjects(new[] { Row() }).ToNdjson(path, options);
        using var doc = JsonDocument.Parse(File.ReadAllText(path));
        var row = mode is 3 or 5 ? doc.RootElement : doc.RootElement[0];
        Assert.Equal(7, row.GetProperty("Id").GetInt32());
        Assert.True(row.GetProperty("Active").GetBoolean());
        var address = row.GetProperty("Address");
        Assert.Equal("Tashkent", address.GetProperty("City").GetString());
        Assert.Equal(100000, address.GetProperty("PostalCode").GetInt32());
        Assert.Equal(JsonValueKind.Null, address.GetProperty("Extra").GetProperty("Note").ValueKind);
    }

    [Fact]
    public async Task DefaultKeepsLiteralDottedKeys()
    {
        using var output = new MemoryStream();
        await DataExporter.WriteJsonAsync(Rows(), output);
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal("Tashkent", doc.RootElement[0].GetProperty("Address.City").GetString());
    }

    [Fact]
    public async Task DatabaseAliasesAndNativeValues()
    {
        using var table = new DataTable();
        table.Columns.Add("city");
        table.Columns.Add("zip", typeof(int));
        table.Rows.Add("Tashkent", 100000);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await DataExporter.WriteJsonAsync(reader, output, new DataExportOptions
        { JsonNestDottedNames = true, ColumnMappings = [new("city", "Address.City"), new("zip", "Address.Zip")] });
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal(100000, doc.RootElement[0].GetProperty("Address").GetProperty("Zip").GetInt32());
        Assert.False(reader.IsClosed);
    }

    [Theory]
    [InlineData("Address", "Address.City")]
    [InlineData("Address.City", "Address")]
    [InlineData("A..B", "C")]
    [InlineData("A.B.C.D.E.F.G.H.I.J.K.L.M.N.O.P.Q", "C")]
    public async Task InvalidAliasesRejectedEvenWithZeroRows(string first, string second)
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteJsonAsync(Rows(), output,
            new DataExportOptions { JsonNestDottedNames = true, MaxRows = 0,
                ColumnMappings = [new("Id", first), new("Active", second)] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task DictionaryLeafCollisionPreservesDestination()
    {
        var path = Path.Combine(dir, "output.json");
        File.WriteAllText(path, "original");
        async IAsyncEnumerable<Dictionary<string, object>> Bad()
        {
            yield return Row();
            await Task.Yield();
            yield return new() { ["Address"] = new Dictionary<string, object>(), ["Address.City"] = "conflict" };
        }
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteJsonFileAsync(Bad(), path,
            options: new DataExportOptions { JsonNestDottedNames = true }));
        Assert.Equal("original", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task MalformedUnicodeAliasFailsBeforeWriting()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteJsonAsync(Rows(), output,
            new DataExportOptions { JsonNestDottedNames = true,
                ColumnMappings = [new("Id", "Group.\uD800")] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task ValidSupplementaryUnicodeKeyRoundTrips()
    {
        using var output = new MemoryStream();
        await DataExporter.WriteJsonAsync(Rows(), output, new DataExportOptions
        { JsonNestDottedNames = true, ColumnMappings = [new("Id", "Group.\U0001F600")] });
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal(7, doc.RootElement[0].GetProperty("Group").GetProperty("\U0001F600").GetInt32());
    }

    [Fact]
    public async Task NestedPathValidationMaskingAndRolloverCompose()
    {
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Contact = new { Name = "private" }, Id = 1 };
            await Task.Yield();
            yield return new { Contact = (object?)null, Id = 2 };
        }
        var result = await DataExporter.WriteRolloverAsync(Source(), Path.Combine(dir, "batch"),
            ExportFormat.Ndjson, new RolloverOptions { MaxRowsPerFile = 1 }, new DataExportOptions
            {
                JsonNestDottedNames = true, ValidationReport = new(SchemaValidationMode.SkipInvalidRow),
                ColumnMappings = [new("Contact.Name", "Customer.Name") { UseNestedPath = true,
                    Schema = new() { Required = true, AllowNull = false }, ValueConverter = _ => "[redacted]" }]
            });
        Assert.Equal(2, result.Summary.RowsSelected);
        Assert.Equal(1, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
        using var doc = JsonDocument.Parse(File.ReadAllText(Assert.Single(result.Parts).OutputPath));
        Assert.Equal("[redacted]", doc.RootElement.GetProperty("Customer").GetProperty("Name").GetString());
    }

    public void Dispose() => Directory.Delete(dir, true);
}
