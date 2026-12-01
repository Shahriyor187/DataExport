namespace DataExportPackage;

/// <summary>Immutable statistics for one successfully published file. Counts refer to logical data records, not physical file lines.</summary>
public sealed class OperationSummary
{
    internal OperationSummary(ExportFormat format, long written, SchemaValidationReport report)
    {
        Format = format;
        RowsWritten = written;
        RowsSkippedBySchema = report.SkippedRows;
        RowsSelected = written + RowsSkippedBySchema;
        ValidationMode = report.Mode;
        InvalidCells = report.InvalidCells;
        OmittedWarnings = report.OmittedWarnings;
        Warnings = Array.AsReadOnly(report.Warnings.ToArray());
    }
    /// <summary>Output format.</summary>
    public ExportFormat Format { get; }
    /// <summary>Selected records after slicing, before schema filtering.</summary>
    public long RowsSelected { get; }
    /// <summary>Emitted logical records excluding headers.</summary>
    public long RowsWritten { get; }
    /// <summary>Records discarded by schema validation.</summary>
    public long RowsSkippedBySchema { get; }
    /// <summary>Validation mode used for this operation.</summary>
    public SchemaValidationMode ValidationMode { get; }
    /// <summary>Invalid source cells in this operation.</summary>
    public long InvalidCells { get; }
    /// <summary>Warnings omitted by the warning cap.</summary>
    public long OmittedWarnings { get; }
    /// <summary>Read-only bounded snapshot of warnings for this operation.</summary>
    public IReadOnlyList<SchemaWarning> Warnings { get; }
}

// Direct synchronous capture, independent of any caller's asynchronous progress delivery.
internal sealed class OperationCapture(IProgress<ExportProgress>? downstream, SchemaValidationReport? report, ExportFormat format)
    : IProgress<ExportProgress>
{
    private long written;
    internal SchemaValidationReport Report { get; } = SchemaValidationReport.ForOperation(report);
    public void ReportProgress(ExportProgress value)
    {
        written = value.RowsWritten;
        downstream?.Report(value);
    }
    void IProgress<ExportProgress>.Report(ExportProgress value) => ReportProgress(value);
    internal OperationSummary Snapshot() => new(format, written, Report);
}
