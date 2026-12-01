using System.Data;
using System.Text.Json;
using System.Xml.Linq;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class RolloverTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory("rollover-test-").FullName;
    private string Destination => Path.Combine(dir, "result");
    private static async IAsyncEnumerable<object> Rows(int count = 5)
    {
        for (int i = 1; i <= count; i++)
        {
            await Task.Yield();
            yield return new { Id = i, Name = "café" };
        }
    }

    [Theory]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Ndjson)]
    [InlineData(ExportFormat.Xml)]
    public async Task PartsAreIndependentlyReadable(ExportFormat format)
    {
        var result = await DataExporter.WriteRolloverAsync(Rows(), Destination, format,
            new RolloverOptions { MaxRowsPerFile = 2 }, new DataExportOptions { Columns = ["Id", "Name"] });
        Assert.Equal(new long[] { 2, 2, 1 }, result.Parts.Select(p => p.RowsWritten));
        Assert.Equal(5, result.Summary.RowsWritten);
        Assert.Equal(result.Parts.Sum(p => p.OutputBytes), result.OutputBytes);
        foreach (var part in result.Parts)
        {
            Assert.Equal(new FileInfo(part.OutputPath).Length, part.OutputBytes);
            var text = File.ReadAllText(part.OutputPath);
            if (format == ExportFormat.Json)
            {
                using var doc = JsonDocument.Parse(text);
                Assert.Equal(part.RowsWritten, doc.RootElement.GetArrayLength());
            }
            else if (format == ExportFormat.Xml)
                Assert.Equal(part.RowsWritten, XDocument.Parse(text).Root!.Elements("entry").Count());
            else
            {
                var lines = File.ReadAllLines(part.OutputPath);
                if (format == ExportFormat.Ndjson)
                {
                    Assert.Equal(part.RowsWritten, lines.Length);
                    foreach (var line in lines) using (JsonDocument.Parse(line)) { }
                }
                else
                {
                    Assert.Equal(part.RowsWritten + 1, lines.Length);
                    Assert.Equal(format == ExportFormat.Csv ? "Id,Name" : "Id\tName", lines[0]);
                }
            }
        }
        Assert.Single(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task ExactByteBudgetIncludesUtf8AndHeader()
    {
        // "Id,Name\n" is 8 bytes and each row is 8 UTF-8 bytes.
        var result = await DataExporter.WriteRolloverAsync(Rows(3), Destination, ExportFormat.Csv,
            new RolloverOptions { MaxBytesPerFile = 24 }, new DataExportOptions { Columns = ["Id", "Name"] });
        Assert.Equal(new long[] { 24, 16 }, result.Parts.Select(p => p.OutputBytes));
        Assert.Equal(new long[] { 2, 1 }, result.Parts.Select(p => p.RowsWritten));
    }

    [Fact]
    public async Task JsonBudgetReservesClosingBracket()
    {
        var result = await DataExporter.WriteRolloverAsync(Rows(3), Destination, ExportFormat.Json,
            new RolloverOptions { MaxBytesPerFile = 17 }, new DataExportOptions { Columns = ["Id"] });
        Assert.Equal(new long[] { 10, 10, 10 }, result.Parts.Select(p => p.OutputBytes));
        Assert.Equal(3, result.Parts.Count);
    }

    [Theory]
    [InlineData(ExportFormat.Json, "[]")]
    [InlineData(ExportFormat.Ndjson, "")]
    [InlineData(ExportFormat.Csv, "Id\n")]
    public async Task EmptySourceProducesOneValidPart(ExportFormat format, string expected)
    {
        var result = await DataExporter.WriteRolloverAsync(Rows(0), Destination, format,
            options: new DataExportOptions { Columns = ["Id"] });
        Assert.Equal(expected, File.ReadAllText(Assert.Single(result.Parts).OutputPath));
        Assert.Equal(0, result.Summary.RowsWritten);
    }

    [Theory]
    [InlineData(1, 1000, 1000)]
    [InlineData(100, 10, 1000)]
    [InlineData(100, 1000, 20)]
    public async Task LimitsFailWithoutPublishingPartialBatch(int files, long perFile, long total)
    {
        await Assert.ThrowsAnyAsync<IOException>(() => DataExporter.WriteRolloverAsync(Rows(), Destination, ExportFormat.Json,
            new RolloverOptions { MaxRowsPerFile = 1, MaxFiles = files, MaxBytesPerFile = perFile, MaxTotalBytes = total }));
        Assert.Empty(Directory.GetFileSystemEntries(dir));
    }

    [Fact]
    public async Task CancellationAfterFirstPartLeavesNoDestination()
    {
        using var cts = new CancellationTokenSource();
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Id = 1 };
            await Task.Yield();
            yield return new { Id = 2 };
            cts.Cancel();
            yield return new { Id = 3 };
        }
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => DataExporter.WriteRolloverAsync(Source(), Destination,
            ExportFormat.Json, new RolloverOptions { MaxRowsPerFile = 1 }, cancellationToken: cts.Token));
        Assert.Empty(Directory.GetFileSystemEntries(dir));
    }

    [Fact]
    public async Task ExistingDirectoryIsNeverReplaced()
    {
        Directory.CreateDirectory(Destination);
        File.WriteAllText(Path.Combine(Destination, "sentinel"), "old");
        await Assert.ThrowsAnyAsync<IOException>(() => DataExporter.WriteRolloverAsync(Rows(), Destination, ExportFormat.Json));
        Assert.Equal("old", File.ReadAllText(Path.Combine(Destination, "sentinel")));
        Assert.Single(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task DatabaseWindowAndSchemaTrackSourceRowsAndLeaveReaderOpen()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Rows.Add(0); table.Rows.Add(-1); table.Rows.Add(2); table.Rows.Add(3);
        using var reader = table.CreateDataReader();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var result = await DataExporter.WriteRolloverAsync(reader, Destination, ExportFormat.Json,
            new RolloverOptions { MaxRowsPerFile = 1 }, new DataExportOptions
            {
                RowOffset = 1, MaxRows = 2, ValidationReport = report,
                ColumnMappings = [new("Id", "Key") { Schema = new() { Minimum = 0 } }]
            });
        Assert.Equal(2, result.Summary.RowsSelected);
        Assert.Equal(1, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
        Assert.Equal(2, Assert.Single(result.Summary.Warnings).RowNumber);
        Assert.False(reader.IsClosed);
        Assert.True(await reader.ReadAsync());
        Assert.Equal(3, reader.GetInt32(0));
    }

    [Fact]
    public async Task MappingConverterRunsOnceEvenWhenRecordRollsOver()
    {
        int calls = 0;
        var result = await DataExporter.WriteRolloverAsync(Rows(3), Destination, ExportFormat.Csv,
            new RolloverOptions { MaxRowsPerFile = 1 }, new DataExportOptions
            { ColumnMappings = [new("Name", "=Name") { ValueConverter = _ => { calls++; return "=masked"; } }] });
        Assert.Equal(3, calls);
        Assert.All(result.Parts, p => Assert.Equal("'=Name\n'=masked\n", File.ReadAllText(p.OutputPath)));
    }


    [Theory]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Ndjson)]
    [InlineData(ExportFormat.Xml)]
    [InlineData(ExportFormat.Csv)]
    public async Task OversizedEncodedRecordDoesNotPublish(ExportFormat format)
    {
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Name = "small" };
            await Task.Yield();
            yield return new { Name = new string('界', 100_000) };
        }
        await Assert.ThrowsAnyAsync<IOException>(() => DataExporter.WriteRolloverAsync(Source(), Destination, format,
            new RolloverOptions { MaxRowsPerFile = 1, MaxBytesPerFile = 128 },
            new DataExportOptions { Columns = ["Name"] }));
        Assert.Empty(Directory.GetFileSystemEntries(dir));
    }

    [Fact]
    public async Task XmlRolloverPreservesCarriageReturnsAndEscapesMarkup()
    {
        const string original = "A<&>\r\nB";
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Text = original };
            await Task.CompletedTask;
        }
        var result = await DataExporter.WriteRolloverAsync(Source(), Destination, ExportFormat.Xml);
        var doc = XDocument.Load(Assert.Single(result.Parts).OutputPath);
        Assert.Equal(original, doc.Root!.Element("entry")!.Element("Text")!.Value);
    }

    [Fact]
    public async Task FinalProgressFailureDoesNotPublishCompletedParts()
    {
        var progress = new ThrowingProgress();
        await Assert.ThrowsAsync<InvalidOperationException>(() => DataExporter.WriteRolloverAsync(Rows(3), Destination,
            ExportFormat.Json, new RolloverOptions { MaxRowsPerFile = 1 },
            new DataExportOptions { Progress = progress, ProgressIntervalRows = 100 }));
        Assert.Empty(Directory.GetFileSystemEntries(dir));
    }

    private sealed class ThrowingProgress : IProgress<ExportProgress>
    {
        public void Report(ExportProgress value) => throw new InvalidOperationException("subscriber failed");
    }

    public void Dispose() => Directory.Delete(dir, true);
}
