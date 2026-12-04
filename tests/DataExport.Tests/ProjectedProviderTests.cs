using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class ProjectedProviderTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private sealed class Provider : IProjectedExportFormatProvider
    {
        public string FormatId => "projected";
        public List<Writer> Sessions { get; } = [];
        public bool Fail { get; init; }
        public IProjectedExportWriter CreateWriter(Stream output)
        {
            var writer = new Writer(output, Fail);
            Sessions.Add(writer);
            return writer;
        }
    }
    private sealed class Writer(Stream output, bool fail) : IProjectedExportWriter
    {
        public IReadOnlyList<string>? Headers { get; private set; }
        public List<IReadOnlyList<object?>> Rows { get; } = [];
        public bool Completed { get; private set; }
        public bool Disposed { get; private set; }
        public Task WriteHeaderAsync(IReadOnlyList<string> headers, CancellationToken token)
        { Headers = headers; return Task.CompletedTask; }
        public async Task WriteRowAsync(IReadOnlyList<object?> values, CancellationToken token)
        {
            Rows.Add(values);
            await output.WriteAsync(new byte[] { 7 }, token);
            if (fail) throw new InvalidOperationException("writer failed");
        }
        public Task CompleteAsync(CancellationToken token) { Completed = true; return Task.CompletedTask; }
        public ValueTask DisposeAsync() { Disposed = true; return ValueTask.CompletedTask; }
    }
    private sealed class Progress : IProgress<ExportProgress>
    {
        public long Last { get; private set; }
        public void Report(ExportProgress progress) => Last = progress.RowsWritten;
    }
    private static async IAsyncEnumerable<object> Source()
    {
        yield return new { Id = 0, Name = "skip" };
        yield return new { Id = -1, Name = "invalid" };
        yield return new { Id = 7, Name = "private" };
        yield return new { Id = 8, Name = "outside window" };
        await Task.CompletedTask;
    }

    [Fact]
    public async Task StreamingProjectionAppliesWindowValidationAndMasking()
    {
        var provider = new Provider();
        var validation = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var progress = new Progress();
        using var output = new MemoryStream();
        await DataExporter.WriteProjectedAsync(Source(), provider, output, new DataExportOptions
        {
            RowOffset = 1, MaxRows = 2, ValidationReport = validation, Progress = progress,
            ColumnMappings = [new("Name", "Customer") { ValueConverter = _ => "masked" },
                new("Id", "Key") { Schema = new() { Minimum = 0 } }]
        });
        var writer = Assert.Single(provider.Sessions);
        Assert.Equal(new[] { "Customer", "Key" }, writer.Headers);
        Assert.Equal(new object?[] { "masked", 7 }, Assert.Single(writer.Rows));
        Assert.Equal(1, validation.SkippedRows);
        Assert.Equal(1, progress.Last);
        Assert.True(writer.Completed);
        Assert.True(writer.Disposed);
        Assert.True(output.CanWrite);
    }

    [Fact]
    public async Task BufferedRegistryDispatchCreatesIndependentSessions()
    {
        var provider = new Provider();
        var registry = new ExportFormatRegistry(new[] { provider });
        var exporter = DataExporter.FromObjects(new[] { new { Id = 7, Name = "A" } });
        using var first = new MemoryStream();
        using var second = new MemoryStream();
        await registry.ExportAsync(exporter, first, "projected", new() { Columns = ["Id"] });
        await registry.ExportAsync(exporter, second, "projected", new() { Columns = ["Name"], MaxRows = 0 });
        Assert.Equal(2, provider.Sessions.Count);
        Assert.Equal(new object?[] { 7 }, Assert.Single(provider.Sessions[0].Rows));
        Assert.Equal(new[] { "Name" }, provider.Sessions[1].Headers);
        Assert.Empty(provider.Sessions[1].Rows);
        Assert.All(provider.Sessions, session => { Assert.True(session.Completed); Assert.True(session.Disposed); });
    }

    [Fact]
    public async Task FailureDisposesWriterWithoutCompletionOrPublication()
    {
        var provider = new Provider { Fail = true };
        var path = Path.Combine(dir, "report"); File.WriteAllText(path, "old");
        await Assert.ThrowsAsync<InvalidOperationException>(() => DataExporter.WriteProjectedFileAsync(Source(),
            provider, path, new() { Columns = ["Id"] }));
        var session = Assert.Single(provider.Sessions);
        Assert.False(session.Completed);
        Assert.True(session.Disposed);
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task MissingExplicitStreamingSchemaFailsBeforeWriterCreation()
    {
        var provider = new Provider();
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(async () =>
            await DataExporter.WriteProjectedAsync(Source(), provider, output, new()));
        Assert.Empty(provider.Sessions);
    }

    public void Dispose() => Directory.Delete(dir, true);
}
