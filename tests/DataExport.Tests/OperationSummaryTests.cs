using System.Data;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class OperationSummaryTests : IDisposable
{
    private readonly string directory = Directory.CreateTempSubdirectory("data-summary-").FullName;
    private static readonly object[] Rows = [new { Score = 1 }, new { Score = -1 }, new { Score = 2 }, new { Score = -2 }];
    private static readonly ExportColumnMapping[] Maps = [new("Score") { Schema = new() { Minimum = 0 } }];
    private static async IAsyncEnumerable<object> StreamRows()
    {
        foreach (var row in Rows) { await Task.Yield(); yield return row; }
    }

    [Theory]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Xml)]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    [InlineData(ExportFormat.Excel)]
    public async Task SuccessfulBufferedSummaryCountsSelectedAndEmitted(ExportFormat format)
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 1);
        var result = await DataExporter.FromObjects(Rows).ExportFileAsync(Path.Combine(directory, "out"), format,
            new DataExportOptions { ColumnMappings = Maps, ValidationReport = report, RowOffset = 1, MaxRows = 2 });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Equal(format, summary.Format);
        Assert.Equal(2, summary.RowsSelected);
        Assert.Equal(1, summary.RowsWritten);
        Assert.Equal(1, summary.RowsSkippedBySchema);
        Assert.Equal(1, summary.InvalidCells);
        Assert.Equal(2, Assert.Single(summary.Warnings).RowNumber);
        Assert.Equal(new FileInfo(result.OutputPath).Length, result.OutputBytes);
        Assert.Equal(1, report.SkippedRows);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StreamingSummaryKeepsCallerReportIndependent(bool excel)
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 1);
        var path = Path.Combine(directory, "out");
        async Task<ExportFileResult> Run() => excel
            ? await DataExporter.WriteExcelFileAsync(StreamRows(), path, new StreamingExcelOptions { ColumnMappings = Maps, ValidationReport = report })
            : await DataExporter.WriteDelimitedFileAsync(StreamRows(), path, ExportFormat.Tsv, new DataExportOptions { ColumnMappings = Maps, ValidationReport = report });
        var first = Assert.IsType<OperationSummary>((await Run()).Summary);
        var second = Assert.IsType<OperationSummary>((await Run()).Summary);
        Assert.Equal(4, second.RowsSelected);
        Assert.Equal(2, second.RowsWritten);
        Assert.Equal(2, second.InvalidCells);
        Assert.Equal(1, second.OmittedWarnings);
        Assert.Equal(4, report.InvalidCells);
        Assert.Equal(3, report.OmittedWarnings);
        Assert.Equal(1, first.OmittedWarnings);
        Assert.Single(first.Warnings);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DatabaseSummaryDoesNotDependOnProgressSubscriber(bool excel)
    {
        using var table = new DataTable();
        table.Columns.Add("Score", typeof(int));
        table.Rows.Add(2); table.Rows.Add(-1);
        using var reader = table.CreateDataReader();
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 0);
        var path = Path.Combine(directory, "out");
        var result = excel
            ? await DataExporter.WriteExcelFileAsync(reader, path, new StreamingExcelOptions { ColumnMappings = Maps, ValidationReport = report })
            : await DataExporter.WriteDelimitedFileAsync(reader, path, ExportFormat.Csv, new DataExportOptions { ColumnMappings = Maps, ValidationReport = report });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Equal(2, summary.RowsWritten);
        Assert.Equal(2, summary.RowsSelected);
        Assert.Equal(0, summary.RowsSkippedBySchema);
        Assert.Equal(1, summary.InvalidCells);
        Assert.Equal(1, summary.OmittedWarnings);
        Assert.False(reader.IsClosed);
    }

    [Fact]
    public async Task ZeroSelectionReturnsZeroRows()
    {
        var result = await DataExporter.FromObjects(Rows).ExportFileAsync(Path.Combine(directory, "out"), ExportFormat.Json,
            new DataExportOptions { MaxRows = 0 });
        var summary = Assert.IsType<OperationSummary>(result.Summary);
        Assert.Equal(0, summary.RowsSelected);
        Assert.Equal(0, summary.RowsWritten);
        Assert.Empty(summary.Warnings);
        Assert.Equal(SchemaValidationMode.Strict, summary.ValidationMode);
    }

    [Fact]
    public async Task ExistingProgressCallbackStillReceivesFinalCount()
    {
        var progress = new Capture();
        var result = await DataExporter.FromObjects(Rows).ExportFileAsync(Path.Combine(directory, "out"), ExportFormat.Csv,
            new DataExportOptions { Progress = progress, ProgressIntervalRows = 2 });
        Assert.Equal(new long[] { 2, 4 }, progress.Rows);
        Assert.Equal(4, result.Summary!.RowsWritten);
    }

    private sealed class Capture : IProgress<ExportProgress>
    {
        public List<long> Rows { get; } = new();
        public void Report(ExportProgress value) => Rows.Add(value.RowsWritten);
    }
    public void Dispose() => Directory.Delete(directory, recursive: true);
}
