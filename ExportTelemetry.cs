using System.Diagnostics;
using System.Diagnostics.Metrics;

namespace DataExportPackage;

/// <summary>Opt-in diagnostics for staged file operations; no network transport is installed.</summary>
public static class ExportTelemetry
{
    /// <summary>Name of the activity source for diagnostic subscriptions.</summary>
    public const string ActivitySourceName = "DataExport";
    /// <summary>Name of the meter for diagnostic subscriptions.</summary>
    public const string MeterName = "DataExport";

    // Keep observer-triggering initialization inside guarded calls.
    private static class Instruments
    {
        internal static readonly ActivitySource Source = new(ActivitySourceName);
        internal static readonly Meter Meter = new(MeterName);
        internal static readonly Counter<long> Operations = Meter.CreateCounter<long>("dataexport.file.operations", "{operation}");
        internal static readonly Histogram<double> Duration = Meter.CreateHistogram<double>("dataexport.file.duration", "s");
        internal static readonly Counter<long> Bytes = Meter.CreateCounter<long>("dataexport.file.bytes", "By");
        internal static readonly Counter<long> Rows = Meter.CreateCounter<long>("dataexport.file.rows", "{row}");
        internal static readonly Counter<long> InvalidCells = Meter.CreateCounter<long>("dataexport.file.invalid_cells", "{cell}");
    }

    internal static Activity? Start()
    {
        var previous = Activity.Current;
        try { return Instruments.Source.StartActivity("dataexport.file", ActivityKind.Internal); }
        catch (Exception) { try { Activity.Current = previous; } catch (Exception) { } return null; }
    }

    private static string Format(OperationSummary? summary) => summary?.Format switch
    {
        ExportFormat.Csv => "csv", ExportFormat.Tsv => "tsv", ExportFormat.Json => "json",
        ExportFormat.Ndjson => "ndjson", ExportFormat.Xml => "xml", ExportFormat.Excel => "xlsx",
        ExportFormat.Html => "html", ExportFormat.Parquet => "parquet", _ => "unknown"
    };

    internal static void End(Activity? activity, long started, string outcome, long? bytes, OperationSummary? summary)
    {
        var tags = new TagList { { "outcome", outcome }, { "format", Format(summary) } };
        double seconds = Stopwatch.GetElapsedTime(started).TotalSeconds;
        try
        {
            if (activity is not null)
            {
                activity.SetTag("outcome", outcome);
                activity.SetTag("format", Format(summary));
                if (bytes.HasValue) activity.SetTag("output.bytes", bytes.Value);
                if (summary is not null)
                {
                    activity.SetTag("rows.written", summary.RowsWritten);
                    activity.SetTag("invalid.cells", summary.InvalidCells);
                }
                if (outcome == "failure") activity.SetStatus(ActivityStatusCode.Error);
                else if (outcome == "success") activity.SetStatus(ActivityStatusCode.Ok);
            }
        }
        catch (Exception) { }
        try { Instruments.Operations.Add(1, tags); } catch (Exception) { }
        try { Instruments.Duration.Record(seconds, tags); } catch (Exception) { }
        if (bytes.HasValue) { try { Instruments.Bytes.Add(bytes.Value, tags); } catch (Exception) { } }
        if (summary is not null)
        {
            try { Instruments.Rows.Add(summary.RowsWritten, tags); } catch (Exception) { }
            try { Instruments.InvalidCells.Add(summary.InvalidCells, tags); } catch (Exception) { }
        }
        try { activity?.Dispose(); } catch (Exception) { }
    }
}
