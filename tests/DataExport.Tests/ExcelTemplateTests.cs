using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class ExcelTemplateTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Output => Path.Combine(dir, "report.xlsx");
    private string Template(string? obstruction = null)
    {
        string path = Path.Combine(dir, "template.xlsx");
        using var book = new XLWorkbook();
        var sheet = book.AddWorksheet("Report");
        sheet.Cell("B2").Value = "Student";
        sheet.Cell("C2").Value = "Points";
        sheet.Range("B3:C5").Style.Fill.BackgroundColor = XLColor.LightBlue;
        sheet.Range("C3:C5").Style.NumberFormat.Format = "0.00";
        sheet.Cell("C6").FormulaA1 = "SUM(C3:C5)";
        book.AddWorksheet("Notes").Cell("A1").Value = "Keep me";
        if (obstruction == "formula") sheet.Cell("C5").FormulaA1 = "1+1";
        if (obstruction == "value") sheet.Cell("B5").Value = "existing";
        if (obstruction == "merge") sheet.Range("A4:B4").Merge();
        book.SaveAs(path);
        return path;
    }

    private static ExcelTemplateOptions Region(int rows = 3) => new()
    { WorksheetName = "Report", FirstRow = 3, FirstColumn = 2, RowCapacity = rows };

    private static DataExportOptions Options() => new()
    {
        ColumnMappings = [new("Name"), new("Score") { Schema = new() { Minimum = 0 } }],
        ValidationReport = new(SchemaValidationMode.SkipInvalidRow)
    };

    private static DataExporter Data() => DataExporter.FromObjects(new[]
    {
        new { Name = "=1+1", Score = 1450 },
        new { Name = "invalid", Score = -1 },
        new { Name = "Sara", Score = 1520 }
    });

    [Fact]
    public async Task PopulatesStyledRegionWithoutChangingOriginalOrOtherSheets()
    {
        var template = Template();
        var original = File.ReadAllBytes(template);
        var result = await Data().ExportExcelTemplateAsync(template, Output, Region(), Options());
        Assert.Equal(original, File.ReadAllBytes(template));
        Assert.Equal(3, result.Summary!.RowsSelected);
        Assert.Equal(2, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
        using var book = new XLWorkbook(Output);
        var sheet = book.Worksheet("Report");
        Assert.Equal("Student", sheet.Cell("B2").GetString());
        Assert.Equal("=1+1", sheet.Cell("B3").GetString());
        Assert.False(sheet.Cell("B3").HasFormula);
        Assert.Equal(1450d, sheet.Cell("C3").GetDouble());
        Assert.Equal("Sara", sheet.Cell("B4").GetString());
        Assert.True(sheet.Cell("B5").IsEmpty(XLCellsUsedOptions.Contents));
        Assert.Equal("0.00", sheet.Cell("C3").Style.NumberFormat.Format);
        Assert.Equal(XLColor.LightBlue, sheet.Cell("B3").Style.Fill.BackgroundColor);
        Assert.Equal("SUM(C3:C5)", sheet.Cell("C6").FormulaA1);
        Assert.Equal("Keep me", book.Worksheet("Notes").Cell("A1").GetString());
    }

    [Theory]
    [InlineData("value")]
    [InlineData("formula")]
    [InlineData("merge")]
    public async Task ReservedRegionConflictPreservesDestination(string obstruction)
    {
        var template = Template(obstruction);
        File.WriteAllText(Output, "original");
        await Assert.ThrowsAsync<InvalidDataException>(() => Data().ExportExcelTemplateAsync(template, Output, Region(), Options()));
        Assert.Equal("original", File.ReadAllText(Output));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task CapacityCountsOnlyEmittedRecords()
    {
        var template = Template();
        var result = await Data().ExportExcelTemplateAsync(template, Output, Region(2), Options());
        Assert.Equal(2, result.Summary!.RowsWritten);
        var previous = File.ReadAllBytes(Output);
        await Assert.ThrowsAnyAsync<IOException>(() => Data().ExportExcelTemplateAsync(template, Output, Region(1), Options()));
        Assert.Equal(previous, File.ReadAllBytes(Output));
    }

    [Fact]
    public async Task ZeroRowsPreservesBlankTemplateRegion()
    {
        var result = await Data().ExportExcelTemplateAsync(Template(), Output, Region(),
            new DataExportOptions { Columns = ["Name", "Score"], MaxRows = 0 });
        Assert.Equal(0, result.Summary!.RowsWritten);
        using var book = new XLWorkbook(Output);
        Assert.True(book.Worksheet("Report").Cell("B3").IsEmpty(XLCellsUsedOptions.Contents));
    }

    [Fact]
    public async Task SamePathRejectedBeforeModification()
    {
        var template = Template();
        var original = File.ReadAllBytes(template);
        await Assert.ThrowsAsync<ArgumentException>(async () => await Data().ExportExcelTemplateAsync(template, template, Region(), Options()));
        Assert.Equal(original, File.ReadAllBytes(template));
    }

    [Fact]
    public async Task ArchiveLimitPreservesExistingFile()
    {
        File.WriteAllText(Output, "original");
        await Assert.ThrowsAsync<InvalidDataException>(() => Data().ExportExcelTemplateAsync(Template(), Output,
            new ExcelTemplateOptions { WorksheetName = "Report", MaxExpandedTemplateBytes = 1 }, Options()));
        Assert.Equal("original", File.ReadAllText(Output));
    }

    [Fact]
    public async Task CancellationAndSizeLimitPreserveExistingFile()
    {
        var template = Template();
        File.WriteAllText(Output, "original");
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () =>
            await Data().ExportExcelTemplateAsync(template, Output, Region(), Options(), cancellationToken: cts.Token));
        await Assert.ThrowsAnyAsync<IOException>(() => Data().ExportExcelTemplateAsync(template, Output, Region(), Options(), maxOutputBytes: 1));
        Assert.Equal("original", File.ReadAllText(Output));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
