using System.Data;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class ColumnMappingTests
{
    private static DataExportOptions Options() => new()
    {
        ExcelIncludeHeaders = true,
        ColumnMappings = [new("Score", "Points"), new("Name", "Student")]
    };

    private static DataExporter Exporter() => DataExporter.FromObjects(new[] { new { Name = "Amina", Score = 1450, Secret = "hidden" } });

    [Theory]
    [InlineData(ExportFormat.Csv, ",")]
    [InlineData(ExportFormat.Tsv, "\t")]
    public async Task DelimitedUsesAliasesAndOrder(ExportFormat format, string separator)
    {
        using var output = new MemoryStream();
        await Exporter().ExportAsync(output, format, Options());
        var lines = Encoding.UTF8.GetString(output.ToArray()).Split('\n');
        Assert.Equal("Points" + separator + "Student", lines[0].TrimEnd('\r'));
        Assert.Equal("1450" + separator + "Amina", lines[1].TrimEnd('\r'));
    }

    [Fact]
    public async Task JsonProjectionKeepsNativeTypes()
    {
        using var output = new MemoryStream();
        await Exporter().ExportAsync(output, ExportFormat.Json, Options());
        using var json = JsonDocument.Parse(output.ToArray());
        var row = json.RootElement[0];
        Assert.Equal(new[] { "Points", "Student" }, row.EnumerateObject().Select(p => p.Name).ToArray());
        Assert.Equal(1450, row.GetProperty("Points").GetInt32());
    }

    [Fact]
    public async Task XmlProjectionEncodesNames()
    {
        using var output = new MemoryStream();
        await Exporter().ExportAsync(output, ExportFormat.Xml, new DataExportOptions { ColumnMappings = [new("Name", "Student Name")] });
        output.Position = 0;
        var entry = XDocument.Load(output).Root!.Element("entry")!;
        Assert.Equal("Amina", entry.Element("Student_x0020_Name")!.Value);
        Assert.Single(entry.Elements());
    }

    [Fact]
    public async Task StreamingDatabaseUsesSourceOrdinalsAndAliases()
    {
        using var table = new DataTable();
        table.Columns.Add("Name");
        table.Columns.Add("Score", typeof(int));
        table.Rows.Add("Amina", 1450);
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        await DataExporter.WriteTsvAsync(reader, output, Options());
        Assert.StartsWith("Points\tStudent", Encoding.UTF8.GetString(output.ToArray()));
        Assert.Contains("1450\tAmina", Encoding.UTF8.GetString(output.ToArray()));
        Assert.False(reader.IsClosed);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ExcelAliasesPreserveNumericCells(bool streaming)
    {
        using var output = new MemoryStream();
        if (streaming)
        {
            async IAsyncEnumerable<object> Rows()
            {
                await Task.Yield();
                yield return new { Name = "Amina", Score = 1450 };
            }
            await DataExporter.WriteExcelStreamingAsync(Rows(), output,
                new StreamingExcelOptions { ColumnMappings = Options().ColumnMappings });
        }
        else await Exporter().ExportAsync(output, ExportFormat.Excel, Options());
        output.Position = 0;
        using var workbook = new XLWorkbook(output);
        var sheet = workbook.Worksheet(1);
        Assert.Equal("Points", sheet.Cell(1, 1).GetString());
        Assert.Equal("Student", sheet.Cell(1, 2).GetString());
        Assert.Equal(1450d, sheet.Cell(2, 1).GetDouble());
    }

    [Fact]
    public async Task DuplicateOutputNamesRejected()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => Exporter().ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { ColumnMappings = [new("Name", "Value"), new("Score", "value")] }));
        Assert.Equal(0, output.Length);
    }

    [Fact]
    public async Task ConflictingSelectionRejected()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => Exporter().ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { Columns = ["Name"], ColumnMappings = [new("Score")] }));
    }

    [Fact]
    public async Task StreamingRecordsUseAliasesAndFormulaProtection()
    {
        async IAsyncEnumerable<object> Rows()
        {
            await Task.Yield();
            yield return new { Name = "Amina", Score = 1450 };
        }
        using var output = new MemoryStream();
        await DataExporter.WriteCsvAsync(Rows(), output, new DataExportOptions { ColumnMappings = [new("Name", "=Name")] });
        Assert.StartsWith("'=Name", Encoding.UTF8.GetString(output.ToArray()));
    }
}
