using ClosedXML.Excel;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class SectionedReportTests
{
    private sealed record Sale(string Name, decimal Amount);
    private static ExcelReportSection<Sale> Section(string title, params Sale[] rows) => new()
    {
        Title = title, Records = rows,
        Columns = [new("Name", "Customer", Width: 24), new("Amount", "Amount", "0.00", 16)],
        Summaries = [new(2, ExcelReportAggregate.Sum)],
        HighlightNegativeColumns = [2]
    };

    [Fact]
    public void SectionsHaveIndependentHeadersAndFormulaRanges()
    {
        using var builder = new ExcelReportBuilder();
        builder.AddSectionedSheet("Report", new[] { Section("North", new("A", 10), new("B", -2)), Section("South", new Sale("C", 5)) },
            new() { Title = "Monthly report", Subtitle = "December", BlankRowsBetweenSections = 1, AccentColor = "#123456" });
        using var output = new MemoryStream();
        builder.SaveAs(output); output.Position = 0;
        using var book = new XLWorkbook(output);
        var s = book.Worksheet("Report");
        Assert.Equal("Monthly report", s.Cell("A1").GetString());
        Assert.Equal("December", s.Cell("A2").GetString());
        Assert.Equal("North", s.Cell("A3").GetString());
        Assert.Equal("Customer", s.Cell("A4").GetString());
        Assert.Equal(10d, s.Cell("B5").GetDouble());
        Assert.Equal(-2d, s.Cell("B6").GetDouble());
        Assert.Equal("SUM(B5:B6)", s.Cell("B7").FormulaA1);
        Assert.Equal("South", s.Cell("A9").GetString());
        Assert.Equal("SUM(B11:B11)", s.Cell("B12").FormulaA1);
        Assert.Equal("0.00", s.Cell("B5").Style.NumberFormat.Format);
        Assert.Equal(XLColor.FromHtml("#123456"), s.Cell("A3").Style.Fill.BackgroundColor);
        // ClosedXML may consolidate identical conditional rules into a single multi-range rule.
        var covered = s.ConditionalFormats.SelectMany(f => f.Ranges).SelectMany(r => r.Cells()).Select(c => c.Address.ToString()).Distinct().OrderBy(x => x).ToArray();
        Assert.Equal(new[] { "B11", "B5", "B6" }, covered);
        Assert.Equal(24d, s.Column(1).Width, 1);
    }

    [Fact]
    public void EmptySectionHasZeroSumAndDoesNotReferenceHeader()
    {
        using var builder = new ExcelReportBuilder();
        builder.AddSectionedSheet("Report", new[] { Section("Empty") });
        using var output = new MemoryStream();
        builder.SaveAs(output); output.Position = 0;
        using var book = new XLWorkbook(output);
        Assert.Equal(0d, book.Worksheet(1).Cell("B3").GetDouble());
        Assert.False(book.Worksheet(1).Cell("B3").HasFormula);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void FailureRollsBackSheetAndBuilderRemainsUsable(bool rowLimit)
    {
        using var builder = new ExcelReportBuilder();
        builder.AddSheet("Existing", new[] { new Sale("Keep", 1) });
        var options = rowLimit ? new ExcelReportLayoutOptions { MaxDataRows = 1 } : new ExcelReportLayoutOptions { MaxLayoutCells = 5 };
        Assert.Throws<IOException>(() => builder.AddSectionedSheet("Report", new[] { Section("Data", new("A", 1), new("B", 2)) }, options));
        builder.AddSectionedSheet("Report", new[] { Section("Retry", new Sale("C", 3)) });
        using var output = new MemoryStream();
        builder.SaveAs(output); output.Position = 0;
        using var book = new XLWorkbook(output);
        Assert.Equal(2, book.Worksheets.Count);
        Assert.Equal("Retry", book.Worksheet("Report").Cell("A1").GetString());
        Assert.Equal("Keep", book.Worksheet("Existing").Cell("A2").GetString());
    }

    [Fact]
    public void RejectsInvalidDefinitionBeforeEnumerating()
    {
        using var builder = new ExcelReportBuilder();
        var section = new ExcelReportSection<Sale> { Title = "Data", Records = Fail(), Columns = [new("Name", "Name")], Summaries = [new(1, ExcelReportAggregate.Sum)] };
        Assert.Throws<ArgumentException>(() => builder.AddSectionedSheet("Report", new[] { section }));
        static IEnumerable<Sale> Fail() { yield return Throw(); }
        static Sale Throw() => throw new InvalidOperationException("must not enumerate");
    }

    [Fact]
    public void TextIsNotAFormulaAndCancellationRollsBack()
    {
        using var builder = new ExcelReportBuilder();
        using var cts = new CancellationTokenSource();
        IEnumerable<Sale> Source()
        {
            yield return new Sale("A", 1);
            cts.Cancel();
            yield return new Sale("B", 2);
        }
        Assert.ThrowsAny<OperationCanceledException>(() => builder.AddSectionedSheet("Report", new[]
        {
            new ExcelReportSection<Sale> { Title = "Data", Records = Source(), Columns = [new("Name", "Name")] }
        }, cancellationToken: cts.Token));
        builder.AddSectionedSheet("Report", new[] { Section("Data", new Sale("=1+1", 1)) });
        using var output = new MemoryStream();
        builder.SaveAs(output); output.Position = 0;
        using var book = new XLWorkbook(output);
        Assert.False(book.Worksheet(1).Cell("A3").HasFormula);
        Assert.Equal("=1+1", book.Worksheet(1).Cell("A3").GetString());
    }
}
