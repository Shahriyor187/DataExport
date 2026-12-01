using System.Data.Common;
using System.Xml;

namespace DataExportPackage;

public sealed partial class DataExporter
{
    /// <summary>Streams UTF-8 XML from async records. The caller owns the output stream.</summary>
    public static Task WriteXmlAsync<T>(IAsyncEnumerable<T> records, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteStructuredRecordsAsync(records, output, ExportFormat.Xml, options, cancellationToken);

    /// <summary>Streams the current database result set as XML. The reader and stream remain caller-owned.</summary>
    public static Task WriteXmlAsync(DbDataReader reader, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteDatabaseStructuredAsync(reader, output, ExportFormat.Xml, options, cancellationToken);

    /// <summary>Streams async records to a staged XML file with an optional staging byte budget.</summary>
    public static Task<ExportFileResult> WriteXmlFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Xml);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteStructuredRecordsAsync(records, output, ExportFormat.Xml, options, token),
            cancellationToken, capture.Snapshot);
    }

    /// <summary>Streams a database reader to a staged XML file, without disposing the reader.</summary>
    public static Task<ExportFileResult> WriteXmlFileAsync(DbDataReader reader, string outputFile,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Xml);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteDatabaseStructuredAsync(reader, output, ExportFormat.Xml, options, token),
            cancellationToken, capture.Snapshot);
    }

    private static async Task WriteXmlCoreAsync(IAsyncEnumerable<Dictionary<string, object>> rows,
        Stream output, DataExportOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(output);
        if (!output.CanWrite) throw new ArgumentException("Output must be writable.", nameof(output));
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows,
            options.MaxRows == 0 ? 0 : options.ValidationReport?.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token);

        // XmlWriter owns only its bounded encoder buffer, never a full document.
        // Avoid closing an incomplete document as though the export succeeded.
        await using (var writer = XmlWriter.Create(output, new XmlWriterSettings
        {
            Async = true,
            Encoding = Utf8WithoutBom,
            CloseOutput = false,
            WriteEndDocumentOnClose = false,
            CheckCharacters = true,
            NewLineHandling = NewLineHandling.Entitize,
            Indent = false
        }))
        {
            await writer.WriteStartDocumentAsync().ConfigureAwait(false);
            await writer.WriteStartElementAsync(null, "data", null).ConfigureAwait(false);
            long written = 0;
            await foreach (var row in rows.WithCancellation(token).ConfigureAwait(false))
            {
                token.ThrowIfCancellationRequested();
                await writer.WriteStartElementAsync(null, "entry", null).ConfigureAwait(false);
                foreach (var pair in row)
                {
                    token.ThrowIfCancellationRequested();
                    // Encode source names, do not concatenate raw XML.
                    var name = XmlConvert.EncodeLocalName(string.IsNullOrEmpty(pair.Key) ? "_" : pair.Key);
                    await writer.WriteElementStringAsync(null, name, null,
                        FormatValue(pair.Value is DBNull ? null : pair.Value)).ConfigureAwait(false);
                }
                await writer.WriteEndElementAsync().ConfigureAwait(false);
                written++;
                // Bound latency on small records without flushing every single row.
                if (written == 1 || written % 256 == 0)
                    await writer.FlushAsync().ConfigureAwait(false);
                token.ThrowIfCancellationRequested();
                progress?.RowWritten();
            }
            token.ThrowIfCancellationRequested();
            await writer.WriteEndElementAsync().ConfigureAwait(false);
            await writer.WriteEndDocumentAsync().ConfigureAwait(false);
            await writer.FlushAsync().ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
        }
        await output.FlushAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        progress?.Finish();
    }
}
