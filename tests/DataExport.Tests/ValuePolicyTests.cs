using System.Data;
using System.Globalization;
using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class ValuePolicyTests
{
    private static ExportColumnMapping[] Maps() =>
    [
        new("Amount") { Format = "F2", Culture = CultureInfo.GetCultureInfo("de-DE") },
        new("Email") { ValueConverter = _ => "[redacted]" },
        new("Missing") { NullText = "N/A" },
        new("Count") { ValueConverter = v => (int)v! + 1 }
    ];
    private static readonly object Row = new { Amount = 12.5m, Email = "private@example.test", Count = 2 };
    private static async IAsyncEnumerable<object> Rows()
    {
        await Task.Yield();
        yield return Row;
    }

    [Fact]
    public async Task JsonFormatsTextAndRetainsNativeTypes()
    {
        using var output = new MemoryStream();
        await DataExporter.FromObjects(new[] { Row }).ExportAsync(output, ExportFormat.Json, new DataExportOptions { ColumnMappings = Maps() });
        using var json = JsonDocument.Parse(output.ToArray());
        var row = json.RootElement[0];
        Assert.Equal("12,50", row.GetProperty("Amount").GetString());
        Assert.Equal("[redacted]", row.GetProperty("Email").GetString());
        Assert.Equal("N/A", row.GetProperty("Missing").GetString());
        Assert.Equal(3, row.GetProperty("Count").GetInt32());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelPreservesUnformattedNumericType(bool streaming)
    {
        using var output = new MemoryStream();
        if (streaming) await DataExporter.WriteExcelStreamingAsync(Rows(), output, new StreamingExcelOptions { ColumnMappings = Maps() });
        else await DataExporter.FromObjects(new[] { Row }).ExportAsync(output, ExportFormat.Excel,
            new DataExportOptions { ColumnMappings = Maps(), ExcelIncludeHeaders = true });
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("12,50", sheet.Cell(2, 1).GetString());
        Assert.Equal("[redacted]", sheet.Cell(2, 2).GetString());
        Assert.Equal("N/A", sheet.Cell(2, 3).GetString());
        Assert.Equal(XLDataType.Number, sheet.Cell(2, 4).DataType);
        Assert.Equal(3d, sheet.Cell(2, 4).GetDouble());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CsvProtectsTransformedFormulaText(bool streaming)
    {
        using var output = new MemoryStream();
        var options = new DataExportOptions { ColumnMappings = [new("Email") { ValueConverter = _ => "=unsafe" }, Maps()[0]] };
        if (streaming) await DataExporter.WriteCsvAsync(Rows(), output, options);
        else await DataExporter.FromObjects(new[] { Row }).ToCsvAsync(output, options);
        var text = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains("'=unsafe,\"12,50\"", text);
        Assert.DoesNotContain("private@example.test", text);
    }

    [Fact]
    public async Task DatabaseTsvTransformsNull()
    {
        using var table = new DataTable();
        table.Columns.Add("Amount", typeof(decimal));
        table.Columns.Add("Missing", typeof(string));
        table.Rows.Add(12.5m, DBNull.Value);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await DataExporter.WriteTsvAsync(reader, output, new DataExportOptions { ColumnMappings = [Maps()[0], Maps()[2]] });
        Assert.Contains("12,50\tN/A", Encoding.UTF8.GetString(output.ToArray()));
        Assert.False(reader.IsClosed);
    }

    [Fact]
    public async Task ExplicitZoneAndDateFormat()
    {
        var zone = TimeZoneInfo.CreateCustomTimeZone("Test+05", TimeSpan.FromHours(5), "Test+05", "Test+05");
        using var output = new MemoryStream();
        await DataExporter.FromObjects(new[] { new { At = new DateTime(2026, 1, 1, 0, 0, 0, DateTimeKind.Utc) } })
            .ExportAsync(output, ExportFormat.Json, new DataExportOptions { ColumnMappings = [new("At") { TimeZone = zone, Format = "HH:mm zzz" }] });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal("05:00 +05:00", json.RootElement[0].GetProperty("At").GetString());
    }

    [Fact]
    public async Task AmbiguousDateKindRejected()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.FromObjects(new[] { new { At = new DateTime(2026, 1, 1) } })
            .ExportAsync(output, ExportFormat.Json, new DataExportOptions { ColumnMappings = [new("At") { TimeZone = TimeZoneInfo.Utc }] }));
    }

    [Fact]
    public async Task SkippedRowsDoNotInvokeConverter()
    {
        using var output = new MemoryStream();
        int calls = 0;
        await DataExporter.WriteExcelStreamingAsync(Rows(), output, new StreamingExcelOptions
        { RowOffset = 1, ColumnMappings = [new("Email") { ValueConverter = _ => { calls++; return "masked"; } }] });
        Assert.Equal(0, calls);
    }
}
