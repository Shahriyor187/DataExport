using System.Data;
using System.Text;
using System.Text.Json;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class StreamingJsonTests
{
    private static async IAsyncEnumerable<object> Rows()
    {
        yield return new { Name = "A\nB", Score = 1, Active = true };
        await Task.Yield();
        yield return new { Name = "C", Score = -1, Active = false };
        yield return new { Name = "D", Score = 3, Active = true };
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StreamsNativeValuesAndEscapesEmbeddedNewlines(bool ndjson)
    {
        using var output = new MemoryStream();
        if (ndjson) await DataExporter.WriteNdjsonAsync(Rows(), output);
        else await DataExporter.WriteJsonAsync(Rows(), output);
        var text = Encoding.UTF8.GetString(output.ToArray());
        Assert.True(output.CanWrite);
        if (ndjson)
        {
            var lines = text.Split('\n', StringSplitOptions.RemoveEmptyEntries);
            Assert.Equal(3, lines.Length);
            Assert.EndsWith("\n", text);
            using var doc = JsonDocument.Parse(lines[0]);
            Assert.Equal("A\nB", doc.RootElement.GetProperty("Name").GetString());
            Assert.True(doc.RootElement.GetProperty("Active").GetBoolean());
        }
        else
        {
            using var doc = JsonDocument.Parse(text);
            Assert.Equal(3, doc.RootElement.GetArrayLength());
            Assert.Equal(1, doc.RootElement[0].GetProperty("Score").GetInt32());
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ZeroRowsNeverEnumerates(bool ndjson)
    {
        int count = 0;
        async IAsyncEnumerable<int> Source()
        {
            count++;
            await Task.Yield();
            yield return 1;
        }
        using var output = new MemoryStream();
        var options = new DataExportOptions { MaxRows = 0 };
        if (ndjson) await DataExporter.WriteNdjsonAsync(Source(), output, options);
        else await DataExporter.WriteJsonAsync(Source(), output, options);
        Assert.Equal(0, count);
        Assert.Equal(ndjson ? "" : "[]", Encoding.UTF8.GetString(output.ToArray()));
    }

    [Fact]
    public async Task WindowAndSchemaDoNotReadExtraRecord()
    {
        int count = 0;
        async IAsyncEnumerable<object> Source()
        {
            await foreach (var row in Rows()) { count++; yield return row; }
        }
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        using var output = new MemoryStream();
        await DataExporter.WriteJsonAsync(Source(), output, new DataExportOptions
        {
            RowOffset = 1, MaxRows = 1, ValidationReport = report,
            ColumnMappings = [new("Score") { Schema = new() { Minimum = 0 } }]
        });
        Assert.Equal(2, count);
        Assert.Equal(2, Assert.Single(report.Warnings).RowNumber);
        Assert.Equal("[]", Encoding.UTF8.GetString(output.ToArray()));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task DatabaseProjectionReordersAndPreservesNull(bool ndjson)
    {
        using var table = new DataTable();
        table.Columns.Add("Name");
        table.Columns.Add("Score", typeof(int));
        table.Rows.Add(DBNull.Value, 42);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        var options = new DataExportOptions { ColumnMappings = [new("Score", "Points"), new("Name")] };
        if (ndjson) await DataExporter.WriteNdjsonAsync(reader, output, options);
        else await DataExporter.WriteJsonAsync(reader, output, options);
        using var doc = JsonDocument.Parse(output.ToArray());
        var row = ndjson ? doc.RootElement : doc.RootElement[0];
        Assert.Equal("Points", row.EnumerateObject().First().Name);
        Assert.Equal(42, row.GetProperty("Points").GetInt32());
        Assert.Equal(JsonValueKind.Null, row.GetProperty("Name").ValueKind);
        Assert.False(reader.IsClosed);
    }

    [Fact]
    public async Task WritesBeforeConsumingEntireSourceAndDoesNotSeek()
    {
        using var output = new NonSeekable();
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Name = "first" };
            await Task.Yield();
            Assert.Contains("first", Encoding.UTF8.GetString(output.Bytes));
            yield return new { Name = "second" };
        }
        await DataExporter.WriteJsonAsync(Source(), output);
        using var doc = JsonDocument.Parse(output.Bytes);
        Assert.Equal(2, doc.RootElement.GetArrayLength());
    }

    [Fact]
    public async Task SafeFileLimitAndCancellationPreserveDestination()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(dir.FullName, "data.ndjson");
            File.WriteAllText(path, "old");
            await Assert.ThrowsAnyAsync<IOException>(() => DataExporter.WriteJsonFileAsync(Rows(), path, ExportFormat.Ndjson, maxOutputBytes: 1));
            Assert.Equal("old", File.ReadAllText(path));
            using var cts = new CancellationTokenSource();
            cts.Cancel();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => DataExporter.WriteJsonFileAsync(Rows(), path, cancellationToken: cts.Token));
            Assert.Equal("old", File.ReadAllText(path));
            Assert.Empty(dir.GetDirectories());
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public async Task SafeSummaryTracksLenientRows()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var result = await DataExporter.WriteJsonFileAsync(Rows(), Path.Combine(dir.FullName, "data.ndjson"), ExportFormat.Ndjson,
                new DataExportOptions { ValidationReport = new(SchemaValidationMode.SkipInvalidRow),
                    ColumnMappings = [new("Score") { Schema = new() { Minimum = 0 } }] });
            Assert.Equal(3, result.Summary!.RowsSelected);
            Assert.Equal(2, result.Summary.RowsWritten);
            Assert.Equal(1, result.Summary.RowsSkippedBySchema);
            Assert.Equal(ExportFormat.Ndjson, result.Summary.Format);
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public async Task BufferedNdjsonSafeApiWorks()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var result = await DataExporter.FromObjects(new[] { new { Score = 5 } })
                .ExportFileAsync(Path.Combine(dir.FullName, "data.ndjson"), ExportFormat.Ndjson);
            Assert.Equal(1, result.Summary!.RowsWritten);
            Assert.Equal("{\"Score\":5}\n", File.ReadAllText(result.OutputPath));
        }
        finally { dir.Delete(true); }
    }

    private sealed class NonSeekable : Stream
    {
        private readonly MemoryStream inner = new();
        public byte[] Bytes => inner.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override int Read(byte[] b, int o, int c) => throw new NotSupportedException();
        public override long Seek(long o, SeekOrigin s) => throw new NotSupportedException();
        public override void SetLength(long v) => throw new NotSupportedException();
        public override void Write(byte[] b, int o, int c) => inner.Write(b, o, c);
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> b, CancellationToken ct = default) => inner.WriteAsync(b, ct);
        protected override void Dispose(bool disposing) { if (disposing) inner.Dispose(); base.Dispose(disposing); }
    }
}
