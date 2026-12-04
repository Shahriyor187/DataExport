using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class SafeFileOutputTests : IDisposable
{
    private readonly string directory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
    private readonly string destination;
    private readonly DataExporter exporter = DataExporter.FromObjects(new[] { new { Name = "Amina", Score = 1450 } });

    public SafeFileOutputTests()
    {
        Directory.CreateDirectory(directory);
        destination = Path.Combine(directory, "output.csv");
        File.WriteAllText(destination, "original");
        
    }

    private Task<ExportFileResult> Write(long? limit = null, CancellationToken token = default) =>
        exporter.ExportFileAsync(destination, ExportFormat.Csv, maxOutputBytes: limit, cancellationToken: token);

    [Fact]
    public async Task SuccessfulPublicationReportsActualFileSize()
    {
        var result = await Write();
        Assert.Equal(destination, result.OutputPath);
        Assert.Equal(new FileInfo(destination).Length, result.OutputBytes);
        Assert.Contains("Amina", File.ReadAllText(destination));
        Assert.True(result.Elapsed >= TimeSpan.Zero);
        Assert.Empty(Directory.GetDirectories(directory));
    }

    [Fact]
    public async Task OutputLimitPreservesExistingFile()
    {
        await Assert.ThrowsAsync<IOException>(() => Write(1));
        Assert.Equal("original", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(directory));
    }

    [Fact]
    public async Task ExactOutputLimitIsAccepted()
    {
        var first = await Write();
        var second = await Write(first.OutputBytes);
        Assert.Equal(first.OutputBytes, second.OutputBytes);
    }

    [Fact]
    public async Task InvalidLimitPreservesExistingFile()
    {
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => Write(0));
        Assert.Equal("original", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(directory));
    }

    [Fact]
    public async Task CancellationPreservesExistingFile()
    {
        using var source = new CancellationTokenSource();
        source.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Write(token: source.Token));
        Assert.Equal("original", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(directory));
    }

    [Fact]
    public async Task RenderFailurePreservesExistingFile()
    {
        await Assert.ThrowsAnyAsync<ArgumentException>(() => exporter.ExportFileAsync(
            destination, ExportFormat.Csv, new DataExportOptions { RowOffset = -1 }));
        Assert.Equal("original", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(directory));
    }
    


    [Theory]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    public async Task StreamingLimitStopsEnumerationEarly(ExportFormat format)
    {
        int consumed = 0;
        async IAsyncEnumerable<string> Records()
        {
            for (int i = 0; i < 100; i++)
            {
                consumed++;
                await Task.Yield();
                yield return new string('a', 16384);
            }
        }
        // Use an object with a named property rather than reflecting over strings.
        async IAsyncEnumerable<Dictionary<string, object>> Rows()
        {
            await foreach (var value in Records())
                yield return new Dictionary<string, object> { ["Name"] = value };
        }
        await Assert.ThrowsAnyAsync<IOException>(() =>
            DataExporter.WriteDelimitedFileAsync(Rows(), destination, format, maxOutputBytes: 1024));
        Assert.InRange(consumed, 1, 99);
        Assert.Equal("original", File.ReadAllText(destination));
        Assert.Empty(Directory.GetDirectories(directory));
    }

    [Fact]
    public async Task StreamingExcelPublishesReadableFile()
    {
        async IAsyncEnumerable<Dictionary<string, object>> Rows()
        {
            await Task.Yield();
            yield return new Dictionary<string, object> { ["Name"] = "Amina" };
        }
        var path = Path.Combine(directory, "stream.xlsx");
        var result = await DataExporter.WriteExcelFileAsync(Rows(), path, maxOutputBytes: 1024 * 1024);
        Assert.Equal(new FileInfo(path).Length, result.OutputBytes);
        using var workbook = new ClosedXML.Excel.XLWorkbook(path);
        Assert.Equal("Amina", workbook.Worksheet(1).Cell(2, 1).GetString());
    }

    [Theory]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    public async Task DatabaseDelimitedLeavesReaderOpen(ExportFormat format)
    {
        using var table = new System.Data.DataTable();
        table.Columns.Add("Name");
        table.Rows.Add("Amina");
        using var reader = table.CreateDataReader();
        var result = await DataExporter.WriteDelimitedFileAsync(reader, destination, format, maxOutputBytes: 1024);
        Assert.False(reader.IsClosed);
        Assert.Equal(new FileInfo(destination).Length, result.OutputBytes);
        Assert.Contains("Amina", File.ReadAllText(destination));
    }

    [Fact]
    public async Task DatabaseExcelLeavesReaderOpen()
    {
        using var table = new System.Data.DataTable();
        table.Columns.Add("Name");
        table.Rows.Add("Amina");
        using var reader = table.CreateDataReader();
        var path = Path.Combine(directory, "db.xlsx");
        var result = await DataExporter.WriteExcelFileAsync(reader, path, maxOutputBytes: 1024 * 1024);
        Assert.False(reader.IsClosed);
        Assert.Equal(new FileInfo(path).Length, result.OutputBytes);
        using var workbook = new ClosedXML.Excel.XLWorkbook(path);
        Assert.Equal("Amina", workbook.Worksheet(1).Cell(2, 1).GetString());
    }

    public void Dispose() => Directory.Delete(directory, recursive: true);
}
