using System.Data;
using System.Text.Json;
using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class NestedMappingTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private static ExportColumnMapping[] Maps => [
        new("Address.City", "City") { UseNestedPath = true, Schema = new() { Required = true } },
        new("Id")
    ];
    private static async IAsyncEnumerable<object> Rows()
    {
        yield return new { Address = new { City = "Tashkent" }, Id = 1 };
        await Task.Yield();
        yield return new { Address = new { City = "Samarkand" }, Id = 2 };
    }

    [Theory]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Ndjson)]
    [InlineData(ExportFormat.Xml)]
    [InlineData(ExportFormat.Excel)]
    public async Task BufferedFormatsFlattenExplicitPaths(ExportFormat format)
    {
        var file = Path.Combine(dir, "data");
        var result = await DataExporter.FromObjects(new[] { new { Address = new { City = "Tashkent" }, Id = 1 } })
            .ExportFileAsync(file, format, new DataExportOptions { ColumnMappings = Maps, ExcelIncludeHeaders = true });
        Assert.Equal(1, result.Summary!.RowsWritten);
        if (format == ExportFormat.Excel)
        {
            using var stream = File.OpenRead(file);
            using var workbook = new XLWorkbook(stream);
            Assert.Equal("City", workbook.Worksheet(1).Cell(1, 1).GetString());
            Assert.Equal("Tashkent", workbook.Worksheet(1).Cell(2, 1).GetString());
        }
        else Assert.Contains("Tashkent", File.ReadAllText(file));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    public async Task StreamingFormatsAndRolloverUseSameMapping(int mode)
    {
        var file = Path.Combine(dir, "data");
        var options = new DataExportOptions { ColumnMappings = Maps };
        if (mode == 0) await DataExporter.WriteJsonFileAsync(Rows(), file, options: options);
        if (mode == 1) await DataExporter.WriteXmlFileAsync(Rows(), file, options: options);
        if (mode == 2) await DataExporter.WriteDelimitedFileAsync(Rows(), file, options: options);
        if (mode == 3)
        {
            var batch = await DataExporter.WriteRolloverAsync(Rows(), file, ExportFormat.Json, options: options);
            file = Assert.Single(batch.Parts).OutputPath;
        }
        Assert.Contains("Samarkand", File.ReadAllText(file));
    }

    [Fact]
    public async Task StreamingExcelFlattens()
    {
        var file = Path.Combine(dir, "data.xlsx");
        await DataExporter.WriteExcelFileAsync(Rows(), file, new StreamingExcelOptions { ColumnMappings = Maps });
        using var book = new XLWorkbook(file);
        Assert.Equal("Tashkent", book.Worksheet(1).Cell(2, 1).GetString());
    }

    [Fact]
    public async Task LiteralDottedKeyAndNestedDictionaryAreDistinct()
    {
        var row = new Dictionary<string, object> {
            ["Address.City"] = "literal",
            ["Address"] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { ["City"] = "nested" }
        };
        var exporter = DataExporter.FromObjects(new[] { row });
        using var literal = new MemoryStream();
        await exporter.ExportAsync(literal, ExportFormat.Json, new DataExportOptions { ColumnMappings = [new("Address.City")] });
        using var flat = JsonDocument.Parse(literal.ToArray());
        Assert.Equal("literal", flat.RootElement[0].GetProperty("Address.City").GetString());
        using var nested = new MemoryStream();
        await exporter.ExportAsync(nested, ExportFormat.Json, new DataExportOptions { ColumnMappings = [new("Address.City") { UseNestedPath = true }] });
        using var hierarchy = JsonDocument.Parse(nested.ToArray());
        Assert.Equal("nested", hierarchy.RootElement[0].GetProperty("Address.City").GetString());
    }

    [Fact]
    public async Task MissingParentAndPresentNullLeafHaveDifferentSchemaSemantics()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var data = new[] { new { Address = (object?)null }, new { Address = (object?)new { City = (string?)null } } };
        using var output = new MemoryStream();
        await DataExporter.FromObjects(data).ExportAsync(output, ExportFormat.Json, new DataExportOptions
        { ValidationReport = report, ColumnMappings = [new("Address.City") { UseNestedPath = true, Schema = new() { Required = true } }] });
        Assert.Equal(1, report.SkippedRows);
        Assert.Equal(SchemaErrorCode.MissingField, Assert.Single(report.Warnings).Code);
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal(JsonValueKind.Null, doc.RootElement[0].GetProperty("Address.City").ValueKind);
    }

    [Theory]
    [InlineData("A..B")]
    [InlineData(".A")]
    [InlineData("A.")]
    [InlineData("A.B.C.D.E.F.G.H.I.J.K.L.M.N.O.P.Q")]
    public async Task InvalidPathsRejectEvenEmptySource(string path)
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteJsonAsync(Rows(), output,
            new DataExportOptions { MaxRows = 0, ColumnMappings = [new(path) { UseNestedPath = true }] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task DatabaseRejectsPathButAllowsLiteralDottedName()
    {
        using var table = new DataTable();
        table.Columns.Add("Address.City");
        table.Rows.Add("literal");
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteJsonAsync(reader, output,
            new DataExportOptions { ColumnMappings = [new("Address.City") { UseNestedPath = true }] }));
        Assert.Equal(0, output.Length);
        await DataExporter.WriteJsonAsync(reader, output, new DataExportOptions { ColumnMappings = [new("Address.City")] });
        using var doc = JsonDocument.Parse(output.ToArray());
        Assert.Equal("literal", doc.RootElement[0].GetProperty("Address.City").GetString());
    }
    public void Dispose() => Directory.Delete(dir, true);
}
