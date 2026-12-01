using System.Text;
using System.Text.Json;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class Phase1AcceptanceTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory("data-acceptance-").FullName;
    private string PathFor(string name = "report.csv") => Path.Combine(dir, name);
    private static readonly ExportColumnMapping[] Maps = [new("Score") { Schema = new() { Minimum = 0 } }];
    private static async IAsyncEnumerable<object> Rows(int count)
    {
        for (int i = 0; i < count; i++) { await Task.Yield(); yield return new { Score = -1, Name = "secret" }; }
    }

    [Fact]
    public async Task BoundedWarningsUnderLargeInvalidStream()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, 3);
        var result = await DataExporter.WriteDelimitedFileAsync(Rows(20000), PathFor(), options:
            new DataExportOptions { ColumnMappings = Maps, ValidationReport = report }, maxOutputBytes: 1024);
        Assert.Equal(20000, result.Summary!.RowsSelected);
        Assert.Equal(0, result.Summary.RowsWritten);
        Assert.Equal(20000, result.Summary.RowsSkippedBySchema);
        Assert.Equal(19997, result.Summary.OmittedWarnings);
        Assert.Equal(3, result.Summary.Warnings.Count);
        Assert.Equal("Score", File.ReadAllText(result.OutputPath).Trim());
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task ConcurrentExportsSharingReportHaveIndependentSummaries()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell, 2);
        var options = new DataExportOptions { ColumnMappings = Maps, ValidationReport = report };
        var results = await Task.WhenAll(
            DataExporter.WriteDelimitedFileAsync(Rows(5), PathFor("a.csv"), options: options),
            DataExporter.WriteDelimitedFileAsync(Rows(8), PathFor("b.csv"), options: options));
        Assert.Equal(5, results[0].Summary!.InvalidCells);
        Assert.Equal(8, results[1].Summary!.InvalidCells);
        Assert.Equal(13, report.InvalidCells);
        Assert.Equal(11, report.OmittedWarnings);
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task MappingMutationInProgressCallbackCannotChangeSafeOutput()
    {
        var maps = new List<ExportColumnMapping> { new("Score", "Points") };
        var exporter = DataExporter.FromObjects(new[] { new { Score = 1, Secret = "hidden" }, new { Score = 2, Secret = "hidden" } });
        var result = await exporter.ExportFileAsync(PathFor(), ExportFormat.Csv, new DataExportOptions
        {
            ColumnMappings = maps, ProgressIntervalRows = 1,
            Progress = new InlineProgress(_ => maps[0] = new("Secret", "Points"))
        });
        var text = File.ReadAllText(result.OutputPath);
        Assert.Contains("2", text);
        Assert.DoesNotContain("hidden", text);
        Assert.Equal(2, result.Summary!.RowsWritten);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MidOperationFailurePreservesDestination(bool cancel)
    {
        var path = PathFor();
        File.WriteAllText(path, "original");
        using var cts = new CancellationTokenSource();
        var options = new DataExportOptions
        {
            ProgressIntervalRows = 1,
            Progress = new InlineProgress(_ => { if (cancel) cts.Cancel(); else throw new InvalidOperationException("callback"); })
        };
        if (cancel)
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => DataExporter.WriteDelimitedFileAsync(Rows(10), path, options: options, cancellationToken: cts.Token));
        else
            await Assert.ThrowsAsync<InvalidOperationException>(() => DataExporter.WriteDelimitedFileAsync(Rows(10), path, options: options));
        Assert.Equal("original", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task TransformationFormulaProtectionAndSummaryWorkTogether()
    {
        var result = await DataExporter.FromObjects(new[] { new { Score = 1, Secret = "private" } })
            .ExportFileAsync(PathFor(), ExportFormat.Tsv, new DataExportOptions
            {
                ColumnMappings = [new("Secret", "=Header") { ValueConverter = _ => " =unsafe" }, Maps[0]]
            });
        var text = File.ReadAllText(result.OutputPath);
        Assert.Contains("'=Header", text);
        Assert.Contains("' =unsafe", text);
        Assert.DoesNotContain("private", text);
        Assert.Equal(1, result.Summary!.RowsWritten);
    }

    private sealed class InlineProgress(Action<ExportProgress> callback) : IProgress<ExportProgress>
    { public void Report(ExportProgress value) => callback(value); }
    public void Dispose() => Directory.Delete(dir, recursive: true);
}
