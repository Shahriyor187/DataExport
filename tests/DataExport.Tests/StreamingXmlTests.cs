using System.Data;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class StreamingXmlTests
{
    private static async IAsyncEnumerable<object> Rows()
    {
        yield return new { Name = "A<&>\r\nB", Score = 1 };
        await Task.Yield();
        yield return new { Name = "C", Score = -1 };
        yield return new { Name = "D", Score = 3 };
    }

    [Fact]
    public async Task EncodesElementNamesAndEscapesValues()
    {
        using var output = new MemoryStream();
        await DataExporter.WriteXmlAsync(Rows(), output, new DataExportOptions
        {
            ColumnMappings = [new("Name", "Student Name"), new("Score", "1Score"), new("Missing")]
        });
        Assert.True(output.CanWrite);
        var bytes = output.ToArray();
        Assert.False(bytes.AsSpan().StartsWith(new byte[] { 0xef, 0xbb, 0xbf }));
        var text = Encoding.UTF8.GetString(bytes);
        Assert.Contains("&lt;", text);
        Assert.Contains("&amp;", text);
        var doc = XDocument.Parse(text);
        var rows = doc.Root!.Elements("entry").ToArray();
        Assert.Equal(3, rows.Length);
        Assert.Equal("A<&>\r\nB", rows[0].Element("Student_x0020_Name")!.Value);
        Assert.Equal("1", rows[0].Element("_x0031_Score")!.Value);
        Assert.Equal("", rows[0].Element("Missing")!.Value);
    }

    [Fact]
    public async Task ZeroRowsDoesNotEnumerateAndProducesValidXml()
    {
        int consumed = 0;
        async IAsyncEnumerable<object> Source()
        {
            consumed++;
            await Task.Yield();
            yield return new { Score = 1 };
        }
        using var output = new MemoryStream();
        await DataExporter.WriteXmlAsync(Source(), output, new DataExportOptions { MaxRows = 0 });
        Assert.Equal(0, consumed);
        Assert.Empty(XDocument.Parse(Encoding.UTF8.GetString(output.ToArray())).Root!.Elements());
    }

    [Fact]
    public async Task NonSeekableOutputReceivesFirstRecordBeforeNextSourceRead()
    {
        using var output = new NonSeekable();
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Name = "first" };
            await Task.Yield();
            Assert.Contains("first", Encoding.UTF8.GetString(output.ToArray()));
            yield return new { Name = "second" };
        }
        await DataExporter.WriteXmlAsync(Source(), output);
        Assert.Equal(2, XDocument.Parse(Encoding.UTF8.GetString(output.ToArray())).Root!.Elements("entry").Count());
        Assert.True(output.CanWrite);
    }

    [Fact]
    public async Task SlicingAndLenientValidationUseSourceRowNumbers()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        int consumed = 0;
        async IAsyncEnumerable<object> Source()
        {
            await foreach (var row in Rows()) { consumed++; yield return row; }
        }
        using var output = new MemoryStream();
        await DataExporter.WriteXmlAsync(Source(), output, new DataExportOptions
        {
            RowOffset = 1, MaxRows = 1, ValidationReport = report,
            ColumnMappings = [new("Score") { Schema = new() { Minimum = 0 } }]
        });
        Assert.Equal(2, consumed);
        Assert.Equal(2, Assert.Single(report.Warnings).RowNumber);
        Assert.Empty(XDocument.Parse(Encoding.UTF8.GetString(output.ToArray())).Root!.Elements());
    }

    [Fact]
    public async Task DatabaseProjectionRetainsOrderAndLeavesReaderOpen()
    {
        using var table = new DataTable();
        table.Columns.Add("Name");
        table.Columns.Add("Score", typeof(int));
        table.Rows.Add(DBNull.Value, 42);
        table.Rows.Add("unused", 7);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await DataExporter.WriteXmlAsync(reader, output, new DataExportOptions
        { MaxRows = 1, ColumnMappings = [new("Score", "Points"), new("Name")] });
        var entry = XDocument.Parse(Encoding.UTF8.GetString(output.ToArray())).Root!.Element("entry")!;
        Assert.Equal(new[] { "Points", "Name" }, entry.Elements().Select(e => e.Name.LocalName));
        Assert.Equal("42", entry.Element("Points")!.Value);
        Assert.Equal("", entry.Element("Name")!.Value);
        Assert.False(reader.IsClosed);
        Assert.True(await reader.ReadAsync());
        Assert.Equal(7, reader.GetInt32(1));
    }

    [Fact]
    public async Task UnknownRequiredDatabaseFieldFailsBeforeOutput()
    {
        using var table = new DataTable();
        table.Columns.Add("Score", typeof(int));
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => DataExporter.WriteXmlAsync(reader, output,
            new DataExportOptions { ColumnMappings = [new("Missing") { Schema = new() { Required = true } }] }));
        Assert.Equal(0, error.RowNumber);
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task SafeFileReportsActualCountsAndBytes()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var result = await DataExporter.WriteXmlFileAsync(Rows(), Path.Combine(dir.FullName, "report.xml"),
                new DataExportOptions { ValidationReport = new(SchemaValidationMode.SkipInvalidRow),
                    ColumnMappings = [new("Score") { Schema = new() { Minimum = 0 } }] });
            Assert.Equal(ExportFormat.Xml, result.Summary!.Format);
            Assert.Equal(3, result.Summary.RowsSelected);
            Assert.Equal(2, result.Summary.RowsWritten);
            Assert.Equal(1, result.Summary.RowsSkippedBySchema);
            Assert.Equal(new FileInfo(result.OutputPath).Length, result.OutputBytes);
            Assert.Equal(2, XDocument.Load(result.OutputPath).Root!.Elements().Count());
            Assert.Empty(dir.GetDirectories());
        }
        finally { dir.Delete(true); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task FatalErrorOrOutputLimitPreservesExistingFile(bool invalidCharacter)
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(dir.FullName, "report.xml");
            File.WriteAllText(path, "old");
            async IAsyncEnumerable<object> Invalid()
            {
                yield return new { Name = "valid" };
                await Task.Yield();
                yield return new { Name = "\u0001" };
            }
            if (invalidCharacter)
                await Assert.ThrowsAnyAsync<ArgumentException>(() => DataExporter.WriteXmlFileAsync(Invalid(), path));
            else
                await Assert.ThrowsAnyAsync<IOException>(() => DataExporter.WriteXmlFileAsync(Rows(), path, maxOutputBytes: 4));
            Assert.Equal("old", File.ReadAllText(path));
            Assert.Empty(dir.GetDirectories());
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public async Task CancellationAfterFirstRecordPreservesExistingFile()
    {
        var dir = Directory.CreateTempSubdirectory();
        try
        {
            var path = Path.Combine(dir.FullName, "report.xml");
            File.WriteAllText(path, "old");
            using var cts = new CancellationTokenSource();
            async IAsyncEnumerable<object> Source()
            {
                yield return new { Score = 1 };
                await Task.Yield();
                cts.Cancel();
                yield return new { Score = 2 };
            }
            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => DataExporter.WriteXmlFileAsync(Source(), path, cancellationToken: cts.Token));
            Assert.Equal("old", File.ReadAllText(path));
            Assert.Empty(dir.GetDirectories());
        }
        finally { dir.Delete(true); }
    }

    private sealed class NonSeekable : Stream
    {
        private readonly MemoryStream inner = new();
        public byte[] ToArray() => inner.ToArray();
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => inner.Flush();
        public override Task FlushAsync(CancellationToken token) => inner.FlushAsync(token);
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => inner.Write(buffer, offset, count);
        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken token = default) => inner.WriteAsync(buffer, token);
        protected override void Dispose(bool disposing) { if (disposing) inner.Dispose(); base.Dispose(disposing); }
    }
}
