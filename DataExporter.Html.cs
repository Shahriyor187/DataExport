using System.Data.Common;
using System.Runtime.CompilerServices;

namespace DataExportPackage;

public sealed partial class DataExporter
{
    /// <summary>Streams a standalone HTML report. Explicit columns or mappings required.</summary>
    public static Task WriteHtmlAsync<T>(IAsyncEnumerable<T> records, Stream output,
        DataExportOptions options, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(options);
        var plan = StructuredProjection(options) ?? throw new ArgumentException("Streaming HTML requires explicit columns or mappings.", nameof(options));
        return WriteStructuredRecordsAsync(records, output, ExportFormat.Html, options, cancellationToken);
    }

    /// <summary>Streams the current database result set as HTML. Reader and output remain open.</summary>
    public static Task WriteHtmlAsync(DbDataReader reader, Stream output, DataExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        WriteDatabaseStructuredAsync(reader, output, ExportFormat.Html, options, cancellationToken);

    /// <summary>Writes a staged HTML report from asynchronous records.</summary>
    public static Task<ExportFileResult> WriteHtmlFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        DataExportOptions options, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(options);
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Html);
        var copy = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteHtmlAsync(records, output, copy, token), cancellationToken, capture.Snapshot);
    }

    /// <summary>Writes a staged HTML report from a database reader.</summary>
    public static Task<ExportFileResult> WriteHtmlFileAsync(DbDataReader reader, string outputFile,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        options ??= new();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Html);
        var copy = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteHtmlAsync(reader, output, copy, token), cancellationToken, capture.Snapshot);
    }

    private Task WriteBufferedHtmlAsync(Stream output, DataExportOptions options, CancellationToken token)
    {
        var plan = StructuredProjection(options) ?? GetColumns(token).Select(n => new ExportColumnMapping(n)).ToArray();
        async IAsyncEnumerable<Dictionary<string, object>> Rows([EnumeratorCancellation] CancellationToken ct)
        {
            var (start, count) = RowWindow(options);
            for (int i = 0; i < count; i++)
            {
                ct.ThrowIfCancellationRequested();
                var row = ProjectStructuredRow(_data[start+i], plan, options.ValidationReport, (long)start+i+1);
                if (row is not null) yield return row;
            }
            await Task.CompletedTask;
        }
        return WriteHtmlCoreAsync(Rows(token), output, options, plan.Select(m => m.OutputHeader ?? m.SourceName).ToArray(), token);
    }

    private static async Task WriteHtmlCoreAsync(IAsyncEnumerable<Dictionary<string, object>> rows,
        Stream output, DataExportOptions options, string[] headers, CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(output);
        token.ThrowIfCancellationRequested();
        if (!output.CanWrite) throw new ArgumentException("Output must be writable.");
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows,
            options.ValidationReport?.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token);
        var writer = new HtmlReportWriter(output, options.HtmlReport ?? new(), token);
        await writer.Start(headers).ConfigureAwait(false);
        await foreach (var row in rows.WithCancellation(token).ConfigureAwait(false))
        {
            await writer.Row(headers.Select(h => row.TryGetValue(h, out var value) && value is not DBNull ? FormatValue(value) : "")).ConfigureAwait(false);
            progress?.RowWritten();
        }
        await writer.Finish().ConfigureAwait(false);
        progress?.Finish();
    }
}
