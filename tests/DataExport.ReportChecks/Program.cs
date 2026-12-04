using ClosedXML.Excel;
using DataExportPackage;

if (args.Length != 1) throw new ArgumentException("Expected output directory.");
string root = Path.GetFullPath(args[0]);
Directory.CreateDirectory(root);
string PathFor(string name) => Path.Combine(root, name);

using (var builder = new ExcelReportBuilder())
{
    builder.AddSectionedSheet("Report", new ExcelReportSection<Entry>[]
    {
        Section("North region", new("Alpha", 120), new("Beta", -30)),
        Section("South region", new("Gamma", 250), new("Delta", 50))
    }, new() { Title = "Regional report", Subtitle = "Quarterly results", AccentColor = "#24466B" });
    builder.SaveAs(PathFor("sections.xlsx"));
}
using (var book = new XLWorkbook())
{
    var sheet = book.AddWorksheet("Report");
    sheet.Range("A1:B1").Merge();
    sheet.Cell("A1").Value = "Template report";
    sheet.Range("A1:B1").Style.Fill.BackgroundColor = XLColor.FromHtml("#24466B");
    sheet.Range("A1:B1").Style.Font.FontColor = XLColor.White;
    sheet.Cell("A2").Value = "Name"; sheet.Cell("B2").Value = "Amount";
    sheet.Range("A3:B4").Style.Fill.BackgroundColor = XLColor.FromHtml("#E1EDF8");
    sheet.Cell("A5").Value = "Grand total";
    sheet.Cell("B5").FormulaA1 = "SUM(B3:B4)";
    sheet.Column(1).Width = 28; sheet.Column(2).Width = 18;
    sheet.PageSetup.PrintAreas.Add("A1:B5");
    book.SaveAs(PathFor("template.xlsx"));
}
var exporter = DataExporter.FromObjects(new[] { new Entry("Alpha", 120), new Entry("Beta", 30) });
await exporter.ExportExcelTemplateAsync(PathFor("template.xlsx"), PathFor("populated.xlsx"),
    new() { WorksheetName = "Report", FirstRow = 3, RowCapacity = 2 },
    new() { Columns = ["Name", "Amount"] });
await DataExporter.WriteHtmlFileAsync(HtmlRows(), PathFor("report.html"), new DataExportOptions
{
    Columns = ["Name", "Amount"],
    HtmlReport = new() { Title = "Browser report", Subtitle = "Unicode and print", AccentColor = "#24466B" }
});

static ExcelReportSection<Entry> Section(string title, params Entry[] records) => new()
{
    Title = title, Records = records, Columns = [new("Name", "Name", Width: 28), new("Amount", "Amount", "0", 18)],
    Summaries = [new(2, ExcelReportAggregate.Sum)], HighlightNegativeColumns = [2]
};
static async IAsyncEnumerable<Entry> HtmlRows()
{
    yield return new("Ўзбекистон", 1);
    yield return new("<script>window.fixtureExecuted=true</script>", 2);
    for (int i = 3; i <= 100; i++) yield return new("Row " + i, i);
    await Task.CompletedTask;
}
sealed record Entry(string Name, int Amount);
