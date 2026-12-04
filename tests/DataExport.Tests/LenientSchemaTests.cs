using System.Data;
using System.Text;
using System.Text.Json;
using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class LenientSchemaTests
{
    private static readonly ExportColumnMapping[] Maps = [new("Score") { Schema = new() { Minimum = 0 } }, new("Name")];
    private static readonly object[] Records = [new { Score = -1, Name = "Bad" }, new { Score = 2, Name = "Good" }, new { Score = -3, Name = "Bad2" }];
    private static async IAsyncEnumerable<object> Rows()
    {
        foreach (var row in Records) { await Task.Yield(); yield return row; }
    }

    [Theory]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    [InlineData(ExportFormat.Xml)]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Excel)]
    public async Task SkipInvalidRowsAcrossBufferedFormats(ExportFormat format)
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 1);
        using var output = new MemoryStream();
        await DataExporter.FromObjects(Records).ExportAsync(output, format,
            new DataExportOptions { ColumnMappings = Maps, ValidationReport = report, ExcelIncludeHeaders = true });
        Assert.Equal(2, report.InvalidCells);
        Assert.Equal(2, report.SkippedRows);
        Assert.Equal(1, report.OmittedWarnings);
        Assert.Equal(1, Assert.Single(report.Warnings).RowNumber);
        if (format == ExportFormat.Excel)
        {
            output.Position = 0;
            using var workbook = new XLWorkbook(output);
            var sheet = workbook.Worksheet(1);
            Assert.Equal("Good", sheet.Cell(2, 2).GetString());
            Assert.True(sheet.Cell(3, 2).IsEmpty());
        }
        else
        {
            var text = Encoding.UTF8.GetString(output.ToArray());
            Assert.Contains("Good", text);
            Assert.DoesNotContain("Bad", text);
        }
    }

    [Fact]
    public async Task ReplaceInvalidValueBypassesItsConverter()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 0);
        int calls = 0;
        using var output = new MemoryStream();
        await DataExporter.FromObjects(Records).ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { ColumnMappings = [Maps[0] with { ValueConverter = v => { calls++; return v; } }], ValidationReport = report });
        using var json = JsonDocument.Parse(output.ToArray());
        Assert.Equal(JsonValueKind.Null, json.RootElement[0].GetProperty("Score").ValueKind);
        Assert.Equal(2, json.RootElement[1].GetProperty("Score").GetInt32());
        Assert.Equal(1, calls);
        Assert.Equal(2, report.OmittedWarnings);
        Assert.Empty(report.Warnings);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StreamingWindowCountsSelectedRowsNotAcceptedRows(bool xlsx)
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        using var output = new MemoryStream();
        if (xlsx)
        {
            await DataExporter.WriteExcelStreamingAsync(Rows(), output,
                new StreamingExcelOptions { ColumnMappings = Maps, ValidationReport = report, MaxRows = 2 });
            output.Position = 0;
            using var workbook = new XLWorkbook(output);
            Assert.Equal("Good", workbook.Worksheet(1).Cell(2, 2).GetString());
            Assert.True(workbook.Worksheet(1).Cell(3, 2).IsEmpty());
        }
        else
        {
            await DataExporter.WriteTsvAsync(Rows(), output,
                new DataExportOptions { ColumnMappings = Maps, ValidationReport = report, MaxRows = 2 });
            var text = Encoding.UTF8.GetString(output.ToArray());
            Assert.Contains("Good", text);
            Assert.DoesNotContain("Bad", text);
        }
        Assert.Equal(1, report.InvalidCells);
        Assert.Equal(1, report.SkippedRows);
    }

    [Fact]
    public async Task DatabaseReaderRemainsOpenAndReportsPhysicalRow()
    {
        using var table = new DataTable();
        table.Columns.Add("Score", typeof(int));
        table.Columns.Add("Name");
        table.Rows.Add(-1, "SkipOffset");
        table.Rows.Add(-2, "Invalid");
        table.Rows.Add(3, "Valid");
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        await DataExporter.WriteCsvAsync(reader, output,
            new DataExportOptions { ColumnMappings = Maps, ValidationReport = report, RowOffset = 1 });
        Assert.Equal(2, Assert.Single(report.Warnings).RowNumber);
        Assert.Contains("Valid", Encoding.UTF8.GetString(output.ToArray()));
        Assert.False(reader.IsClosed);
    }

    [Fact]
    public async Task StrictReportRecordsFailureAndThrows()
    {
        var report = new SchemaValidationReport();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<SchemaValidationException>(() => DataExporter.FromObjects(Records).ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { ColumnMappings = Maps, ValidationReport = report }));
        Assert.Equal(1, report.InvalidCells);
    }

    [Fact]
    public async Task PredicateExceptionsAreNotDowngraded()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell);
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<InvalidOperationException>(() => DataExporter.FromObjects(Records).ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { ColumnMappings = [new("Score") { Schema = new() { Predicate = _ => throw new InvalidOperationException() } }], ValidationReport = report }));
        Assert.Equal(0, report.InvalidCells);
    }

    [Theory]
    [InlineData(-1)]
    [InlineData(10001)]
    public void WarningLimitIsBounded(int cap) => Assert.Throws<ArgumentOutOfRangeException>(() => new SchemaValidationReport(maxWarnings: cap));
}
