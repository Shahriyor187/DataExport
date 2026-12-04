using ClosedXML.Excel;
using DataExportPackage;
using System.Text.Json;
using System.Xml.Linq;

var root = Path.Combine(Path.GetTempPath(), "DataExport-consumer-" + Guid.NewGuid().ToString("N"));
Directory.CreateDirectory(root);
try
{
    var rows = new[]
    {
        new { Name = "Amina", Score = 1450, Active = true },
        new { Name = "Ali", Score = 1400, Active = false }
    };
    var exporter = DataExporter.FromObjects(rows);

    var json = Path.Combine(root, "records.json");
    var xml = Path.Combine(root, "records.xml");
    var csv = Path.Combine(root, "records.csv");
    var xlsx = Path.Combine(root, "records.xlsx");
    exporter.ToJson(json);
    exporter.ToXml(xml);
    exporter.ToCsv(csv, new DataExportOptions { CsvProtectFormulas = true });
    exporter.ToExcel(xlsx, new DataExportOptions { ExcelIncludeHeaders = true });

    using (var document = JsonDocument.Parse(File.ReadAllText(json)))
    {
        if (document.RootElement.GetArrayLength() != 2 ||
            document.RootElement[0].GetProperty("Score").GetInt32() != 1450)
            throw new Exception("JSON content mismatch.");
    }
    var xmlDoc = XDocument.Load(xml);
    if (xmlDoc.Root?.Name.LocalName != "data" ||
        xmlDoc.Root.Elements("entry").Count() != 2)
        throw new Exception("XML content mismatch.");
    if (!File.ReadAllText(csv).Contains("Amina,1450,True", StringComparison.Ordinal))
        throw new Exception("CSV content mismatch.");
    using (var book = new XLWorkbook(xlsx))
    {
        var sheet = book.Worksheet(1);
        if (sheet.Cell("A1").GetString() != "Name" ||
            sheet.Cell("A2").GetString() != "Amina" ||
            sheet.Cell("B3").GetDouble() != 1400)
            throw new Exception("Excel content mismatch.");
    }

    var streamedPath = Path.Combine(root, "streamed.xlsx");
    await using (var stream = File.Create(streamedPath))
        await DataExporter.WriteExcelStreamingAsync(Generate(), stream,
            new StreamingExcelOptions { Columns = ["Name", "Score", "Active"] });
    using (var book = new XLWorkbook(streamedPath))
    {
        var sheet = book.Worksheet(1);
        if (sheet.LastRowUsed()!.RowNumber() != 3 ||
            sheet.Cell("A3").GetString() != "Ali" ||
            sheet.Cell("B2").GetDouble() != 1450)
            throw new Exception("Streaming XLSX content mismatch.");
    }

    using (var report = new ExcelReportBuilder())
    {
        report.AddSheet("Results", rows);
        report.SaveAs(Path.Combine(root, "report.xlsx"));
    }
    using (var book = new XLWorkbook(Path.Combine(root, "report.xlsx")))
    {
        if (book.Worksheet("Results").Cell("A2").GetString() != "Amina")
            throw new Exception("Report builder content mismatch.");
    }


    var validation = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, maxWarnings: 1);
    var safePath = Path.Combine(root, "safe.json");
    var safe = await exporter.ExportFileAsync(safePath, ExportFormat.Json, new DataExportOptions
    {
        
        ValidationReport = validation,
        ColumnMappings = [
            new("Score", "Points") { Schema = new() { Minimum = 1420 } },
            new("Name") { ValueConverter = _ => "[redacted]" }
        ]
    }, maxOutputBytes: 4096);
    if (safe.Summary is not { RowsSelected: 2, RowsWritten: 1, RowsSkippedBySchema: 1, InvalidCells: 1 } ||
        safe.OutputBytes != new FileInfo(safePath).Length || validation.Warnings.Count != 1)
        throw new Exception("Safe file summary mismatch.");
    using (var result = JsonDocument.Parse(File.ReadAllText(safePath)))
    {
        var row = result.RootElement[0];
        if (result.RootElement.GetArrayLength() != 1 || row.GetProperty("Points").GetDouble() != 1450 ||
            row.GetProperty("Name").GetString() != "[redacted]")
            throw new Exception("Safe file content mismatch.");
    }
    var original = File.ReadAllBytes(safePath);
    try
    {
        await exporter.ExportFileAsync(safePath, ExportFormat.Json, maxOutputBytes: 1);
        throw new Exception("Expected output limit rejection.");
    }
    catch (IOException) { }
    if (!original.SequenceEqual(File.ReadAllBytes(safePath)))
        throw new Exception("Safe operation replaced prior destination on failure.");

    // Verify the combined Phase 2/3 pipeline using only installed package APIs.
    var inspection = await DataExporter.InspectAsync(Generate());
    if (inspection.RowsInspected != 2 || inspection.Columns.Single(c => c.Name == "Score").InferredKind != InspectedValueKind.Integer)
        throw new Exception("Dataset inspection mismatch.");
    var nested = new DataExportOptions
    {
        JsonNestDottedNames = true,
        ColumnMappings = [
            new("Name", "Student.Name"),
            new("Score", "Student.Score") { Schema = new() { Minimum = 0 } },
            new("Active", "Student.Active")
        ]
    };
    var batch = await DataExporter.WriteRolloverAsync(Generate(), Path.Combine(root, "batch"),
        ExportFormat.Ndjson, new RolloverOptions { MaxRowsPerFile = 1 }, nested);
    if (batch.Parts.Count != 2 || batch.Summary.RowsWritten != 2)
        throw new Exception("Rollover count mismatch.");
    using (var result = JsonDocument.Parse(File.ReadAllText(batch.Parts[0].OutputPath)))
    {
        var student = result.RootElement.GetProperty("Student");
        if (student.GetProperty("Score").GetInt32() != 1450 || !student.GetProperty("Active").GetBoolean())
            throw new Exception("Hierarchical NDJSON mismatch.");
    }

    var template = Path.Combine(root, "template.xlsx");
    using (var book = new XLWorkbook())
    {
        var sheet = book.AddWorksheet("Report");
        sheet.Cell("A1").Value = "Name";
        sheet.Cell("B1").Value = "Score";
        sheet.Range("A2:B3").Style.Fill.BackgroundColor = XLColor.LightBlue;
        sheet.Cell("B4").FormulaA1 = "SUM(B2:B3)";
        book.SaveAs(template);
    }
    var populated = await exporter.ExportExcelTemplateAsync(template, Path.Combine(root, "populated.xlsx"),
        new() { WorksheetName = "Report", RowCapacity = 2 },
        new() { Columns = ["Name", "Score"] });
    using (var book = new XLWorkbook(populated.OutputPath))
        if (book.Worksheet(1).Cell("B4").FormulaA1 != "SUM(B2:B3)" ||
            book.Worksheet(1).Cell("B3").GetDouble() != 1400)
            throw new Exception("Template reporting mismatch.");
    using (var builder = new ExcelReportBuilder())
    {
        builder.AddSectionedSheet("Report", new ExcelReportSection<ConsumerRow>[]
        {
            new() { Title = "Results", Records = new[] { new ConsumerRow("Amina", 1450, true) },
                Columns = [new("Name", "Name"), new("Score", "Score")],
                Summaries = [new(2, ExcelReportAggregate.Sum)] }
        });
        var reportFile = await builder.SaveFileAsync(Path.Combine(root, "sectioned.xlsx"));
        using var book = new XLWorkbook(reportFile.OutputPath);
        if (book.Worksheet(1).Cell("B4").FormulaA1 != "SUM(B3:B3)")
            throw new Exception("Sectioned report mismatch.");
    }
    var html = await DataExporter.WriteHtmlFileAsync(Generate(), Path.Combine(root, "report.html"),
        new DataExportOptions { Columns = ["Name", "Score"], HtmlReport = new() { Title = "<Results>" } });
    if (html.Summary?.RowsWritten != 2 || !File.ReadAllText(html.OutputPath).Contains("&lt;Results&gt;"))
        throw new Exception("HTML report mismatch.");

    var map = new ExportRowMap<ConsumerRow>([new("Name", x => x.Name), new("Score", x => x.Score)]);
    var registry = new ExportFormatRegistry();
    var mapped = DataExporter.FromMapped(new[] { new ConsumerRow("Amina", 1450, true) }, map);
    var mappedFile = await registry.ExportFileAsync(mapped, Path.Combine(root, "mapped.csv"), "csv");
    if (mappedFile.Summary?.RowsWritten != 1 || !File.ReadAllText(mappedFile.OutputPath).Contains("Amina,1450"))
        throw new Exception("Explicit mapping registry mismatch.");
    var transformed = ExportParallel.SelectAsync(Generate(), (row, _) => ValueTask.FromResult(row with { Score = row.Score + 1 }), 2);
    var parallelFile = await DataExporter.WriteDelimitedFileAsync(map.ProjectAsync(transformed), Path.Combine(root, "parallel.csv"),
        options: new() { Columns = map.Columns });
    if (parallelFile.Summary?.RowsWritten != 2 || !File.ReadAllText(parallelFile.OutputPath).Contains("Amina,1451"))
        throw new Exception("Parallel mapping mismatch.");
    var generated = DataExporter.FromMapped(new[] { new ConsumerRow("Amina", 1450, true) }, ConsumerRow.GeneratedExportMap);
    var generatedFile = await generated.ExportFileAsync(Path.Combine(root, "generated.json"), ExportFormat.Json);
    using (var doc = JsonDocument.Parse(File.ReadAllBytes(generatedFile.OutputPath)))
    {
        var row = doc.RootElement[0];
        if (row.GetProperty("Name").GetString() != "Amina" || row.GetProperty("Score").GetInt32() != 1450 ||
            row.TryGetProperty("Active", out _))
            throw new Exception("Installed generator mapping mismatch.");
    }
    if (File.Exists(Path.Combine(AppContext.BaseDirectory, "DataExport.Generator.dll")))
        throw new Exception("Compiler extension leaked into runtime output.");
    Console.WriteLine("Packed DataExport consumer OK: " +
        System.Runtime.InteropServices.RuntimeInformation.FrameworkDescription);
}
finally
{
    if (Directory.Exists(root))
        Directory.Delete(root, recursive: true);
}

static async IAsyncEnumerable<ConsumerRow> Generate()
{
    yield return new ConsumerRow("Amina", 1450, true);
    yield return new ConsumerRow("Ali", 1400, false);
    await Task.CompletedTask;
}

[GenerateExportMap]
public sealed partial record ConsumerRow(
    [property: ExportMapField(Order = 0)] string Name,
    [property: ExportMapField(Order = 1)] int Score,
    bool Active);
