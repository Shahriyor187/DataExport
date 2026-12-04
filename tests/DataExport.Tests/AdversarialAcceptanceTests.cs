using DataExportPackage;
using System.Text.Json;
using Xunit;

namespace DataExport.Tests;

public sealed class AdversarialAcceptanceTests : IDisposable
{
    private readonly string root = Directory.CreateTempSubdirectory().FullName;
    private string Destination => Path.Combine(root, "report");
    private static DataExporter Source() => DataExporter.FromObjects(new[] { new { Id = 7 } });

    private sealed class Provider(Func<Stream, CancellationToken, Task> write) : IExportFormatProvider
    {
        public string FormatId => "adversarial";
        public Task WriteAsync(DataExporter source, Stream output, DataExportOptions options, CancellationToken token)
            => write(output, token);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    [InlineData(3)]
    [InlineData(4)]
    [InlineData(5)]
    [InlineData(6)]
    public async Task RecoveredByteLimitViolationCannotPublish(int method)
    {
        File.WriteAllText(Destination, "previous");
        bool rejected = false;
        var registry = new ExportFormatRegistry(new[] { new Provider(async (output, token) =>
        {
            output.WriteByte(1);
            try
            {
                switch (method)
                {
                    case 0: output.SetLength(9); break;
                    case 1: output.Position = 8; output.WriteByte(2); break;
                    case 2: output.Write(new byte[8], 0, 8); break;
                    case 3: output.Write(new byte[8].AsSpan()); break;
                    case 4: await output.WriteAsync(new byte[8], 0, 8, token); break;
                    case 5: await output.WriteAsync(new byte[8].AsMemory(), token); break;
                    case 6: output.Seek(8, SeekOrigin.Begin); output.WriteByte(2); break;
                }
            }
            catch (IOException) { rejected = true; }
            // Swallow the limit exception and return normally. Publication must still fail.
            output.Position = 0;
        }) });
        await Assert.ThrowsAsync<IOException>(() => registry.ExportFileAsync(Source(), Destination, "adversarial", maxOutputBytes: 8));
        Assert.True(rejected);
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Fact]
    public async Task ProviderCancellationAfterLastWritePreservesDestination()
    {
        File.WriteAllText(Destination, "previous");
        using var cts = new CancellationTokenSource();
        var registry = new ExportFormatRegistry(new[] { new Provider(async (output, token) =>
        {
            await output.WriteAsync("new output"u8.ToArray(), token);
            cts.Cancel();
        }) });
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => registry.ExportFileAsync(Source(), Destination,
            "adversarial", cancellationToken: cts.Token));
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Fact]
    public async Task SeekAndOverwriteWithinBudgetPublishesExactlyEightBytes()
    {
        var registry = new ExportFormatRegistry(new[] { new Provider((output, _) =>
        {
            output.SetLength(8);
            output.Seek(7, SeekOrigin.Begin);
            output.WriteByte(42);
            output.Position = 0;
            output.WriteByte(7);
            return Task.CompletedTask;
        }) });
        var result = await registry.ExportFileAsync(Source(), Destination, "adversarial", maxOutputBytes: 8);
        Assert.Equal(8, result.OutputBytes);
        Assert.Equal(new byte[] { 7, 0, 0, 0, 0, 0, 0, 42 }, File.ReadAllBytes(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(3)]
    public async Task InvalidDataFloodKeepsWarningsBoundedAndMasksValues(int cap)
    {
        const int count = 20000;
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, cap);
        async IAsyncEnumerable<object> Rows()
        {
            for (int i = 0; i < count; i++)
                yield return new { Value = "secret-" + i };
            await Task.CompletedTask;
        }
        var result = await DataExporter.WriteJsonFileAsync(Rows(), Destination, options: new()
        {
            ValidationReport = report,
            ColumnMappings = [new("Value") { Schema = new() { MaxLength = 1 } }]
        });
        Assert.Equal(count, result.Summary!.RowsSelected);
        Assert.Equal(0, result.Summary.RowsWritten);
        Assert.Equal(count, result.Summary.InvalidCells);
        Assert.Equal(count, result.Summary.RowsSkippedBySchema);
        Assert.Equal(count - cap, result.Summary.OmittedWarnings);
        Assert.Equal(cap, result.Summary.Warnings.Count);
        Assert.Equal(cap, report.Warnings.Count);
        Assert.DoesNotContain("secret-", JsonSerializer.Serialize(result.Summary.Warnings));
        Assert.Equal("[]", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    [Theory]
    [InlineData("\0")]
    [InlineData("\u0001")]
    [InlineData("\u000b")]
    public async Task IllegalXmlCharacterAfterValidRowCannotReplaceFile(string invalid)
    {
        File.WriteAllText(Destination, "previous");
        async IAsyncEnumerable<object> Rows()
        {
            yield return new { Text = "valid" };
            await Task.Yield();
            yield return new { Text = "invalid" + invalid };
        }
        await Assert.ThrowsAnyAsync<ArgumentException>(() => DataExporter.WriteXmlFileAsync(Rows(), Destination));
        Assert.Equal("previous", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(root));
    }

    public void Dispose() => Directory.Delete(root, true);
}
