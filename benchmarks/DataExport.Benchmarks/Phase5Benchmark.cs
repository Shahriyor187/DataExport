using DataExportPackage;
using System.Diagnostics;
using System.Diagnostics.Metrics;
using System.Security.Cryptography;
using System.Text.Json;

[GenerateExportMap]
internal partial record BenchCustomer(
    [property: ExportMapField(Order = 0)] int Id,
    [property: ExportMapField(Order = 1)] string Name);

internal static class Phase5Benchmark
{
    private const int Count = 20000;
    private static readonly BenchCustomer[] Data = Enumerable.Range(0, Count).Select(i => new BenchCustomer(i, "Customer " + i)).ToArray();
    private static readonly ExportRowMap<BenchCustomer> Explicit = new([new("Id", x => x.Id), new("Name", x => x.Name)]);
    private static readonly DataExportOptions Options = new() { Columns = ["Id", "Name"] };
    private static async IAsyncEnumerable<BenchCustomer> Source()
    {
        foreach (var item in Data) yield return item;
        await Task.CompletedTask;
    }
    private static BenchCustomer Transform(BenchCustomer item)
    {
        uint value = (uint)item.Id;
        for (int i = 0; i < 2000; i++) value = unchecked(value * 1664525u + 1013904223u);
        return item with { Id = (int)(value & 0x7fffffff) };
    }
    private static async IAsyncEnumerable<BenchCustomer> Sequential()
    {
        foreach (var item in Data) yield return Transform(item);
        await Task.CompletedTask;
    }
    private static async Task<string> Buffered(DataExporter exporter)
    {
        using var output = new MemoryStream();
        await exporter.ExportAsync(output, ExportFormat.Csv, Options);
        return Convert.ToHexString(SHA256.HashData(output.ToArray()));
    }
    private static async Task<string> Streamed(IAsyncEnumerable<BenchCustomer> rows)
    {
        using var output = new MemoryStream();
        await DataExporter.WriteCsvAsync(rows, output, Options);
        return Convert.ToHexString(SHA256.HashData(output.ToArray()));
    }

    public static async Task RunAsync()
    {
        string dir = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string path = Path.Combine(dir, "report.csv");
            async Task<string> FileRun(bool observe)
            {
                using var listener = new MeterListener();
                using var traces = new ActivityListener
                {
                    ShouldListenTo = s => s.Name == ExportTelemetry.ActivitySourceName,
                    Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllData
                };
                if (observe)
                {
                    listener.InstrumentPublished = (i,l) => { if (i.Meter.Name == ExportTelemetry.MeterName) l.EnableMeasurementEvents(i); };
                    listener.SetMeasurementEventCallback<long>((_,_,_,_) => {});
                    listener.SetMeasurementEventCallback<double>((_,_,_,_) => {});
                    listener.Start();
                    ActivitySource.AddActivityListener(traces);
                }
                var result = await DataExporter.WriteDelimitedFileAsync(Source(), path, options: Options);
                if (result.Summary?.RowsWritten != Count) throw new InvalidDataException("Row count mismatch.");
                return Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));
            }
            var cases = new (string Group, string Name, Func<Task<string>> Run)[]
            {
                ("mapping", "reflection", () => Buffered(DataExporter.FromObjects(Data))),
                ("mapping", "explicit", () => Buffered(DataExporter.FromMapped(Data, Explicit))),
                ("mapping", "generated", () => Buffered(DataExporter.FromMapped(Data, BenchCustomer.GeneratedExportMap))),
                ("transform", "sequential", () => Streamed(Sequential())),
                ("transform", "parallel-1", () => Streamed(ExportParallel.SelectAsync(Source(), (x,_) => ValueTask.FromResult(Transform(x)), 1))),
                ("transform", "parallel-4", () => Streamed(ExportParallel.SelectAsync(Source(), (x,_) => ValueTask.FromResult(Transform(x)), 4))),
                ("telemetry", "no-listener", () => FileRun(false)),
                ("telemetry", "listeners", () => FileRun(true))
            };
            var expected = new Dictionary<string,string>();
            var results = new List<object>();
            foreach (var c in cases)
            {
                string hash = await c.Run();
                if (expected.TryGetValue(c.Group, out var prior) && prior != hash) throw new InvalidDataException("Output mismatch: " + c.Name);
                expected[c.Group] = hash;
            }
            for (int trial = 0; trial < 5; trial++)
            for (int i = 0; i < cases.Length; i++)
            {
                var c = cases[(i+trial)%cases.Length];
                GC.Collect(); GC.WaitForPendingFinalizers(); GC.Collect();
                long allocated = GC.GetTotalAllocatedBytes(true), started = Stopwatch.GetTimestamp();
                string hash = await c.Run();
                double ms = Stopwatch.GetElapsedTime(started).TotalMilliseconds;
                long bytes = GC.GetTotalAllocatedBytes(true)-allocated;
                if (hash != expected[c.Group]) throw new InvalidDataException("Output changed: " + c.Name);
                results.Add(new { c.Group, c.Name, trial, rows = Count, milliseconds = ms, allocatedBytes = bytes, rowsPerSecond = Count*1000/ms, sha256 = hash });
            }
            Console.WriteLine(JsonSerializer.Serialize(new { runtime = Environment.Version.ToString(), processors = Environment.ProcessorCount, results }, new JsonSerializerOptions { WriteIndented = true }));
        }
        finally { Directory.Delete(dir, true); }
    }
}
