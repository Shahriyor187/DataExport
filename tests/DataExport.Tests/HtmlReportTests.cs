using DataExportPackage;
using System.Data;
using System.Text;
using Xunit;

namespace DataExport.Tests;

public sealed class HtmlReportTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private static async IAsyncEnumerable<object> Rows()
    {
        yield return new { Name = "<script>alert(1)</script>", Score = 7 };
        await Task.Yield();
        yield return new { Name = "A&B", Score = -1 };
    }
    [Fact]
    public async Task EscapesTextAndFiltersRows()
    {
        using var output = new MemoryStream();
        await DataExporter.WriteHtmlAsync(Rows(), output, new DataExportOptions
        {
            HtmlReport = new() { Title = "<Report>" },
            ColumnMappings = [new("Name", "<Name>"), new("Score") { Schema = new() { Minimum = 0 } }],
            ValidationReport = new(SchemaValidationMode.SkipInvalidRow)
        });
        string html = Encoding.UTF8.GetString(output.ToArray());
        Assert.Contains("&lt;Report&gt;", html);
        Assert.Contains("&lt;Name&gt;", html);
        Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html);
        Assert.DoesNotContain("<script>", html);
        Assert.DoesNotContain("A&amp;B", html);
        Assert.Contains("Content-Security-Policy", html);
        Assert.Contains("@media screen and (max-width:600px){th{overflow-wrap:normal}}", html);
        Assert.EndsWith("</html>", html);
        Assert.True(output.CanWrite);
    }
    [Fact]
    public async Task BufferedAndDatabasePathsDiscoverHeaders()
    {
        var path = Path.Combine(dir, "data.html");
        var exporter = DataExporter.FromObjects(new[] { new { Id = 1 } });
        var result = await exporter.ExportFileAsync(path, ExportFormat.Html);
        Assert.Equal(1, result.Summary!.RowsWritten);
        Assert.Contains("<td>1</td>", File.ReadAllText(path));
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int)); table.Rows.Add(2);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await DataExporter.WriteHtmlAsync(reader, output);
        Assert.Contains("<td>2</td>", Encoding.UTF8.GetString(output.ToArray()));
        Assert.False(reader.IsClosed);
    }
    [Fact]
    public async Task EmptySourceWithExplicitSchemaWritesHeaders()
    {
        using var output = new MemoryStream();
        await DataExporter.WriteHtmlAsync(Rows(), output, new DataExportOptions { Columns = ["Name"], MaxRows = 0 });
        Assert.Contains("<th scope=\"col\">Name</th>", Encoding.UTF8.GetString(output.ToArray()));
        Assert.DoesNotContain("<td>", Encoding.UTF8.GetString(output.ToArray()));
    }
    [Fact]
    public async Task InvalidThemeAndOversizedCellPreserveDestination()
    {
        var path = Path.Combine(dir, "report.html"); File.WriteAllText(path, "old");
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.WriteHtmlFileAsync(Rows(), path,
            new DataExportOptions { Columns = ["Name"], HtmlReport = new() { AccentColor = "#fff;}" } }));
        await Assert.ThrowsAsync<InvalidDataException>(() => DataExporter.WriteHtmlFileAsync(Rows(), path,
            new DataExportOptions { Columns = ["Name"], HtmlReport = new() { MaxCellCharacters = 10 } }));
        Assert.Equal("old", File.ReadAllText(path));
        Assert.Empty(Directory.GetDirectories(dir));
    }
    public void Dispose() => Directory.Delete(dir, true);
}
