using DataExportPackage;
using ClosedXML.Excel;
using System.Diagnostics;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

CultureInfo.CurrentCulture = CultureInfo.InvariantCulture;
CultureInfo.CurrentUICulture = CultureInfo.InvariantCulture;
string mode = args[0];
int count = int.Parse(args[1], CultureInfo.InvariantCulture);
string root = Directory.CreateTempSubdirectory("release-comparison-").FullName;
try
{
    string path = Path.Combine(root, "output." + mode);
    async Task Run(int rows)
    {
        await using var output = File.Create(path);
        if (mode == "csv") await DataExporter.WriteCsvAsync(Source(rows), output, new DataExportOptions { Columns = ["Id", "Name"] });
        else if (mode == "tsv") await DataExporter.WriteTsvAsync(Source(rows), output, new DataExportOptions { Columns = ["Id", "Name"] });
        else if (mode == "xlsx") await DataExporter.WriteExcelStreamingAsync(Source(rows), output, new StreamingExcelOptions { Columns = ["Id", "Name"] });
        else throw new ArgumentException("Unknown workload.");
    }
    await Run(1000);
    GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
    using var process = Process.GetCurrentProcess();
    process.Refresh();
    long baseline = process.WorkingSet64, allocated = GC.GetTotalAllocatedBytes(true), start = Stopwatch.GetTimestamp();
    await Run(count);
    double ms = Stopwatch.GetElapsedTime(start).TotalMilliseconds;
    long allocation = GC.GetTotalAllocatedBytes(true) - allocated;
    process.Refresh();
    long peak = process.PeakWorkingSet64, bytes = new FileInfo(path).Length;
    // Validate outside measured section, including all cells and row order.
    using var hash = IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
    void Verify(int i, int id, string text)
    {
        if (id != i || text != "Student " + i) throw new InvalidDataException("Row mismatch: " + i);
        hash.AppendData(Encoding.UTF8.GetBytes($"{id}:{text}\n"));
    }
    if (mode == "xlsx")
    {
        using var workbook = new XLWorkbook(path);
        var sheet = workbook.Worksheet(1);
        if (sheet.Cell(1,1).GetString() != "Id" || sheet.Cell(1,2).GetString() != "Name" ||
            sheet.LastRowUsed()?.RowNumber() != count + 1) throw new InvalidDataException("Workbook dimensions or headers.");
        for (int i=0; i<count; i++) Verify(i, (int)sheet.Cell(i+2,1).GetDouble(), sheet.Cell(i+2,2).GetString());
    }
    else
    {
        char delimiter = mode == "csv" ? ',' : '\t';
        using var reader = File.OpenText(path);
        if (reader.ReadLine() != $"Id{delimiter}Name") throw new InvalidDataException("Header mismatch.");
        for (int i=0; i<count; i++)
        {
            var cells = (reader.ReadLine() ?? throw new InvalidDataException("Missing row.")).Split(delimiter);
            if (cells.Length != 2) throw new InvalidDataException("Unexpected columns.");
            Verify(i, int.Parse(cells[0], CultureInfo.InvariantCulture), cells[1]);
        }
        if (reader.ReadLine() != null) throw new InvalidDataException("Extra row.");
    }
    Console.WriteLine(JsonSerializer.Serialize(new {mode, rows=count, milliseconds=ms, allocatedBytes=allocation,
        baselineWorkingSetBytes=baseline, peakWorkingSetBytes=peak, outputBytes=bytes,
        sha256=Convert.ToHexString(hash.GetHashAndReset()), runtime=Environment.Version.ToString()}));
}
finally { Directory.Delete(root,true); }

static async IAsyncEnumerable<object> Source(int count)
{
    for (int i=0; i<count; i++) yield return new { Id=i, Name="Student "+i };
    await Task.CompletedTask;
}
