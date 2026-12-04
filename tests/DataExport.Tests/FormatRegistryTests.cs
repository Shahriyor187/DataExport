using DataExportPackage;
using System.Text;
using Xunit;

namespace DataExport.Tests;

public sealed class FormatRegistryTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private static DataExporter Source() => DataExporter.FromObjects(new[] { new { Id = 7 } });

    private sealed class Provider(string id, Func<DataExporter, Stream, DataExportOptions, CancellationToken, Task> write) : IExportFormatProvider
    {
        public string FormatId => id;
        public Task WriteAsync(DataExporter source, Stream output, DataExportOptions options, CancellationToken token)
            => write(source, output, options, token);
    }
    private static Provider Text(string id) => new(id, (_, output, _, token) => output.WriteAsync("custom"u8.ToArray(), token).AsTask());

    [Fact]
    public async Task BuiltInDispatchPreservesSummaryAndLegacyAlias()
    {
        var registry = new ExportFormatRegistry();
        Assert.True(registry.Supports("EXCEL"));
        Assert.True(registry.Supports("xlsx"));
        Assert.False(registry.Supports("parquet"));
        Assert.Contains("xlsx", registry.SupportedFormats);
        Assert.DoesNotContain("excel", registry.SupportedFormats);
        var result = await registry.ExportFileAsync(Source(), Path.Combine(dir, "data.csv"), "CSV");
        Assert.Equal(1, result.Summary!.RowsWritten);
        Assert.Equal(ExportFormat.Csv, result.Summary.Format);
        Assert.Contains("7", File.ReadAllText(result.OutputPath));
    }

    [Fact]
    public async Task CustomRegistrationIsLocalAndSnapshotsIdentifiers()
    {
        var providers = new List<IExportFormatProvider> { Text("Example") };
        var registry = new ExportFormatRegistry(providers);
        providers.Clear();
        Assert.False(new ExportFormatRegistry().Supports("example"));
        Assert.True(registry.Supports("EXAMPLE"));
        using var output = new MemoryStream();
        await registry.ExportAsync(Source(), output, "example");
        Assert.Equal("custom", Encoding.UTF8.GetString(output.ToArray()));
        Assert.True(output.CanWrite);
    }

    [Theory]
    [InlineData("CSV")]
    [InlineData("Excel")]
    [InlineData("PARQUET")]
    [InlineData("../txt")]
    public void InvalidRegistrationRejected(string id)
        => Assert.Throws<ArgumentException>(() => new ExportFormatRegistry(new[] { Text(id) }));

    [Fact]
    public void DuplicateCustomIdsRejected()
        => Assert.Throws<ArgumentException>(() => new ExportFormatRegistry(new[] { Text("abc"), Text("ABC") }));

    [Fact]
    public async Task CustomPublicationIsBoundedAndUnknownFormatDoesNotTouchDestination()
    {
        var registry = new ExportFormatRegistry(new[] { Text("example") });
        var path = Path.Combine(dir, "output"); File.WriteAllText(path, "old");
        await Assert.ThrowsAnyAsync<IOException>(() => registry.ExportFileAsync(Source(), path, "example", maxOutputBytes: 2));
        await Assert.ThrowsAsync<NotSupportedException>(async () => await registry.ExportFileAsync(Source(), path, "unknown"));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
        var result = await registry.ExportFileAsync(Source(), path, "example", maxOutputBytes: 6);
        Assert.Null(result.Summary);
        Assert.Equal(6, result.OutputBytes);
        Assert.Equal("custom", File.ReadAllText(path));
    }

    [Fact]
    public async Task ProviderFailureAndCancellationDoNotPublish()
    {
        var registry = new ExportFormatRegistry(new[] { new Provider("fail", async (_, output, _, token) =>
        {
            await output.WriteAsync("partial"u8.ToArray(), token);
            throw new InvalidOperationException("provider failed");
        }) });
        string path = Path.Combine(dir, "output"); File.WriteAllText(path, "old");
        await Assert.ThrowsAsync<InvalidOperationException>(() => registry.ExportFileAsync(Source(), path, "fail"));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await registry.ExportFileAsync(Source(), path, "fail", cancellationToken: cts.Token));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }
    public void Dispose() => Directory.Delete(dir, true);
}
