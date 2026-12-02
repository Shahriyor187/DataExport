using ClosedXML.Excel;
using DataExportPackage;
using System.IO.Compression;
using Xunit;

namespace DataExport.Tests;

public sealed class ReportingAcceptanceTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    [Fact]
    public async Task BuilderSafeSavePreservesDestinationOnLimitAndCancellation()
    {
        using var builder = new ExcelReportBuilder();
        builder.AddSheet("Report", new[] { new { Name = "Alice" } });
        var path = Path.Combine(dir, "report.xlsx");
        var result = await builder.SaveFileAsync(path);
        Assert.Null(result.Summary);
        var original = File.ReadAllBytes(path);
        await Assert.ThrowsAnyAsync<IOException>(() => builder.SaveFileAsync(path, 1));
        using var cts = new CancellationTokenSource(); cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => builder.SaveFileAsync(path, cancellationToken: cts.Token));
        Assert.Equal(original, File.ReadAllBytes(path));
        Assert.Empty(Directory.GetDirectories(dir));
        builder.AddSheet("More", new[] { new { Name = "Bob" } });
        await builder.SaveFileAsync(path);
        using var reopened = new XLWorkbook(path);
        Assert.Equal("Bob", reopened.Worksheet("More").Cell("A2").GetString());
    }

    [Fact]
    public async Task ClosedCallerStreamAndDeletedPriorXlsxDoNotPreventLaterSave()
    {
        using var builder = new ExcelReportBuilder();
        builder.AddSheet("Report", new[] { new { Name = "Alice" } });
        using (var stream = new MemoryStream()) builder.SaveAs(stream);
        var first = Path.Combine(dir, "first.xlsx");
        builder.SaveAs(first);
        File.Delete(first);
        builder.AddSheet("More", new[] { new { Name = "Bob" } });
        var result = await builder.SaveFileAsync(Path.Combine(dir, "second.xlsx"));
        using var reopened = new XLWorkbook(result.OutputPath);
        Assert.Equal(2, reopened.Worksheets.Count);
        Assert.Equal("Bob", reopened.Worksheet("More").Cell("A2").GetString());
    }

    [Theory]
    [InlineData("duplicate")]
    [InlineData("macro")]
    public async Task TemplateArchiveRejectsAmbiguousOrMacroEntries(string kind)
    {
        var template = Path.Combine(dir, "template.xlsx");
        using (var book = new XLWorkbook()) { book.AddWorksheet("Data").Cell("A1").Value = "Name"; book.SaveAs(template); }
        using (var zip = ZipFile.Open(template, ZipArchiveMode.Update))
            zip.CreateEntry(kind == "duplicate" ? "[CONTENT_TYPES].XML" : "xl/vbaProject.bin");
        var path = Path.Combine(dir, "report.xlsx"); File.WriteAllText(path, "prior");
        var exporter = DataExporter.FromObjects(new[] { new { Name = "Alice" } });
        await Assert.ThrowsAsync<InvalidDataException>(() => exporter.ExportExcelTemplateAsync(template, path,
            new() { RowCapacity = 1 }, new() { Columns = ["Name"] }));
        Assert.Equal("prior", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public async Task HtmlRejectsMalformedTextWithoutPublishing(int mode)
    {
        var path = Path.Combine(dir, "report.html"); File.WriteAllText(path, "prior");
        string bad = "secret" + (mode == 0 ? '\uD800' : mode == 1 ? '\0' : '\u0085');
        var exporter = DataExporter.FromObjects(new[] { new { Name = bad } });
        var ex = await Assert.ThrowsAsync<InvalidDataException>(() => exporter.ExportFileAsync(path, ExportFormat.Html));
        Assert.DoesNotContain("secret", ex.Message);
        Assert.Equal("prior", File.ReadAllText(path));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
