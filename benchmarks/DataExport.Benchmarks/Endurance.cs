using DataExportPackage;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Text.Json;
using System.Xml;

internal static class Endurance
{
    private const int Count = 100_000;
    private sealed record Row(int Id, string Text);
    private static async IAsyncEnumerable<Row> Rows(int count, Action<int>? onRow = null,
        [EnumeratorCancellation] CancellationToken token = default)
    {
        for (int i = 0; i < count; i++)
        {
            token.ThrowIfCancellationRequested();
            onRow?.Invoke(i);
            yield return new Row(i, "Row " + i);
        }
        await Task.CompletedTask;
    }
    private static void VerifyJson(string path, int offset, int count)
    {
        using var reader = File.OpenText(path);
        for (int i = offset; i < offset+count; i++)
        {
            using var doc = JsonDocument.Parse(reader.ReadLine() ?? throw new InvalidDataException("Missing NDJSON row."));
            var row = doc.RootElement;
            if (row.GetProperty("Id").GetInt32() != i || row.GetProperty("Text").GetString() != "Row " + i)
                throw new InvalidDataException("NDJSON row mismatch.");
        }
        if (reader.ReadLine() is not null) throw new InvalidDataException("Extra NDJSON row.");
    }
    private static void VerifyCsv(string path, int count)
    {
        using var reader = File.OpenText(path);
        if (reader.ReadLine() != "Id,Text") throw new InvalidDataException("CSV header mismatch.");
        for (int i = 0; i < count; i++)
            if (reader.ReadLine() != $"{i},Row {i}") throw new InvalidDataException("CSV row mismatch.");
        if (reader.ReadLine() is not null) throw new InvalidDataException("Extra CSV row.");
    }

    internal static async Task RunAsync()
    {
        string root = Directory.CreateTempSubdirectory("dataexport-endurance-").FullName;
        var options = new DataExportOptions { Columns = ["Id", "Text"] };
        var results = new List<object>();
        try
        {
            for (int round = 0; round < 5; round++)
            {
                long started = Stopwatch.GetTimestamp(), allocated = GC.GetTotalAllocatedBytes(true);
                string csv = Path.Combine(root, "report.csv"), batch = Path.Combine(root, "batch");
                var result = await DataExporter.WriteDelimitedFileAsync(
                    ExportParallel.SelectAsync(Rows(Count), (row, _) => ValueTask.FromResult(row), 4),
                    csv, options: options);
                if (result.Summary?.RowsWritten != Count) throw new InvalidDataException("CSV summary mismatch.");
                VerifyCsv(csv, Count);
                var rollover = await DataExporter.WriteRolloverAsync(Rows(Count), batch, ExportFormat.Ndjson,
                    new RolloverOptions { MaxRowsPerFile = 25_000 }, options);
                if (rollover.Parts.Count != 4 || rollover.Summary.RowsWritten != Count)
                    throw new InvalidDataException("Rollover summary mismatch.");
                int offset = 0;
                foreach (var part in rollover.Parts)
                {
                    VerifyJson(part.OutputPath, offset, checked((int)part.RowsWritten));
                    offset += checked((int)part.RowsWritten);
                    if (new FileInfo(part.OutputPath).Length != part.OutputBytes)
                        throw new InvalidDataException("Rollover bytes mismatch.");
                }
                if (offset != Count) throw new InvalidDataException("Rollover row mismatch.");
                Directory.Delete(batch, true);
                using (var cts = new CancellationTokenSource())
                {
                    try
                    {
                        await DataExporter.WriteDelimitedFileAsync(Rows(Count, i => { if (i == 5000) cts.Cancel(); }),
                            csv, options: options, cancellationToken: cts.Token);
                        throw new InvalidOperationException("Expected cancellation.");
                    }
                    catch (OperationCanceledException) when (cts.IsCancellationRequested) { }
                }
                try
                {
                    await DataExporter.WriteDelimitedFileAsync(Rows(Count), csv, options: options, maxOutputBytes: 10_000);
                    throw new InvalidOperationException("Expected byte limit.");
                }
                catch (IOException) { }
                VerifyCsv(csv, Count);
                if (Directory.EnumerateDirectories(root).Any()) throw new InvalidDataException("Leaked staging directory.");
                File.Delete(csv);
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                using var process = Process.GetCurrentProcess();
                results.Add(new { round, rows = Count*2, seconds = Stopwatch.GetElapsedTime(started).TotalSeconds,
                    allocatedBytes = GC.GetTotalAllocatedBytes(true)-allocated, liveManagedBytes = GC.GetTotalMemory(false),
                    workingSetBytes = process.WorkingSet64, peakWorkingSetBytes = process.PeakWorkingSet64, verified = true });
            }
            Console.WriteLine("ENDURANCE " + JsonSerializer.Serialize(new { rounds = results }));
        }
        finally { Directory.Delete(root, true); }
    }
}
