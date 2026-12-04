using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text.Json;
using DataExportPackage;

internal static class Phase2Benchmark
{
    private sealed record DataRow(int Id, string Name, int Score, bool Active);
    private static DataRow Row(int i) => new(i, "Student " + i.ToString(CultureInfo.InvariantCulture), 800 + i % 800, i % 2 == 0);
    private static async IAsyncEnumerable<DataRow> Rows(int count, [EnumeratorCancellation] CancellationToken token = default)
    {
        for (int i = 0; i < count; i++)
        {
            token.ThrowIfCancellationRequested();
            yield return Row(i);
        }
        await Task.CompletedTask;
    }

    public static async Task RunAsync(string[] args)
    {
        if (args.Length != 4 || args[1] is not ("buffered-json" or "stream-json" or "stream-ndjson" or "buffered-xml" or "stream-xml" or "rollover-json") ||
            !int.TryParse(args[2], out int count) || count is < 1 or > 1_000_000)
            throw new ArgumentException("Usage: --phase2 <mode> <rows> <new-output-path>");
        string mode = args[1], path = Path.GetFullPath(args[3]);
        var format = mode.EndsWith("xml") ? ExportFormat.Xml : mode == "stream-ndjson" ? ExportFormat.Ndjson : ExportFormat.Json;
        var warmup = path + ".warmup";
        try
        {
            // Small equal-size warmup isolates JIT without hiding large buffered memory costs.
            await Export(warmup, Math.Min(count, 100));
            if (Directory.Exists(warmup)) Directory.Delete(warmup, true); else File.Delete(warmup);
            GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
            using var process = Process.GetCurrentProcess();
            process.Refresh();
            long baseline = process.WorkingSet64;
            long allocated = GC.GetTotalAllocatedBytes(true);
            var timer = Stopwatch.StartNew();
            var (bytes, written, parts) = await Export(path, count);
            timer.Stop();
            allocated = GC.GetTotalAllocatedBytes(true) - allocated;
            process.Refresh();
            if (written != count) throw new InvalidDataException("Unexpected summary row count.");
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                mode, rows = count, elapsedMs = timer.Elapsed.TotalMilliseconds,
                rowsPerSecond = count / timer.Elapsed.TotalSeconds, allocatedBytes = allocated,
                baselineWorkingSetBytes = baseline, peakWorkingSetBytes = process.PeakWorkingSet64,
                outputBytes = bytes, parts, dotnet = Environment.Version.ToString(),
                processorCount = Environment.ProcessorCount
            }));
        }
        finally
        {
            if (Directory.Exists(warmup)) Directory.Delete(warmup, true);
            else if (File.Exists(warmup)) File.Delete(warmup);
        }

        async Task<(long Bytes, long Written, int Parts)> Export(string target, int n)
        {
            if (mode == "rollover-json")
            {
                var batch = await DataExporter.WriteRolloverAsync(Rows(n), target, ExportFormat.Json,
                    new RolloverOptions { MaxRowsPerFile = 25_000, MaxTotalBytes = 2L * 1024 * 1024 * 1024 });
                return (batch.OutputBytes, batch.Summary.RowsWritten, batch.Parts.Count);
            }
            ExportFileResult result;
            if (mode.StartsWith("buffered", StringComparison.Ordinal))
                result = await DataExporter.FromObjects(Enumerable.Range(0, n).Select(Row)).ExportFileAsync(target, format);
            else if (format == ExportFormat.Xml)
                result = await DataExporter.WriteXmlFileAsync(Rows(n), target);
            else result = await DataExporter.WriteJsonFileAsync(Rows(n), target, format);
            return (result.OutputBytes, result.Summary!.RowsWritten, 1);
        }
    }
}
