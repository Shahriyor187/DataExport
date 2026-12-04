using System.Data.Common;

namespace DataExportPackage;

public sealed partial class DataExporter
{
    /// <summary>
    /// Writes to a private staging file, validates the final byte length and publishes by rename.
    /// The destination remains unchanged if rendering, size validation or cancellation fails before publication.
    /// The optional positive size limit bounds writes to the staging file, not renderer scratch space or memory.
    /// </summary>
    public Task<ExportFileResult> ExportFileAsync(string outputFile, ExportFormat format,
        DataExportOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        if (!Enum.IsDefined(format))
            throw new ArgumentOutOfRangeException(nameof(format));
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => ExportAsync(output, format, options, token), cancellationToken, capture.Snapshot);
    }

    /// <summary>Streams CSV or TSV records into a bounded staging file before publication. The source is not buffered in full.</summary>
    public static Task<ExportFileResult> WriteDelimitedFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        ExportFormat format = ExportFormat.Csv, DataExportOptions? options = null,
        long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        Func<Stream, CancellationToken, Task> write = format switch
        {
            ExportFormat.Csv => (output, token) => WriteCsvAsync(records, output, options, token),
            ExportFormat.Tsv => (output, token) => WriteTsvAsync(records, output, options, token),
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, write, cancellationToken, capture.Snapshot);
    }

    /// <summary>Streams the current database result set to a staged CSV or TSV file. The reader remains caller-owned.</summary>
    public static Task<ExportFileResult> WriteDelimitedFileAsync(DbDataReader reader, string outputFile,
        ExportFormat format = ExportFormat.Csv, DataExportOptions? options = null,
        long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        Func<Stream, CancellationToken, Task> write = format switch
        {
            ExportFormat.Csv => (output, token) => WriteCsvAsync(reader, output, options, token),
            ExportFormat.Tsv => (output, token) => WriteTsvAsync(reader, output, options, token),
            _ => throw new ArgumentOutOfRangeException(nameof(format))
        };
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, write, cancellationToken, capture.Snapshot);
    }

    /// <summary>Streams records to a staged XLSX file with an optional output byte budget.</summary>
    public static Task<ExportFileResult> WriteExcelFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        StreamingExcelOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        options ??= new StreamingExcelOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Excel);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteExcelStreamingAsync(records, output, options, token), cancellationToken, capture.Snapshot);
    }

    /// <summary>Streams a database result set to a staged XLSX file. The reader remains caller-owned.</summary>
    public static Task<ExportFileResult> WriteExcelFileAsync(DbDataReader reader, string outputFile,
        StreamingExcelOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        options ??= new StreamingExcelOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Excel);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteExcelStreamingAsync(reader, output, options, token), cancellationToken, capture.Snapshot);
    }
}
