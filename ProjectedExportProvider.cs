using System.Runtime.CompilerServices;

namespace DataExportPackage;

/// <summary>A per-operation custom writer. Implementations must leave output open.</summary>
public interface IProjectedExportWriter : IAsyncDisposable
{
    /// <summary>Writes the ordered output column names.</summary>
    Task WriteHeaderAsync(IReadOnlyList<string> headers, CancellationToken cancellationToken);
    /// <summary>Writes one projected and validated row in header order.</summary>
    Task WriteRowAsync(IReadOnlyList<object?> values, CancellationToken cancellationToken);
    /// <summary>Finishes output before the operation is reported complete.</summary>
    Task CompleteAsync(CancellationToken cancellationToken);
}

/// <summary>Custom provider whose input is projected and validated by DataExport.</summary>
public interface IProjectedExportFormatProvider : IExportFormatProvider
{
    /// <summary>Creates a new operation-scoped writer for the supplied stream.</summary>
    IProjectedExportWriter CreateWriter(Stream output);

    Task IExportFormatProvider.WriteAsync(DataExporter source, Stream output, DataExportOptions options,
        CancellationToken cancellationToken) =>
        source.WriteProjectedAsync(this, output, options, cancellationToken);
}

public sealed partial class DataExporter
{
    /// <summary>Writes buffered data using a trusted per-operation projected writer.</summary>
    public Task WriteProjectedAsync(IProjectedExportFormatProvider provider, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(provider);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new();
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        var plan = StructuredProjection(options) ?? GetColumns(cancellationToken).Select(n => new ExportColumnMapping(n)).ToArray();
        return WriteProjectedCoreAsync(Source(), provider, output, plan, options, cancellationToken);

        async IAsyncEnumerable<Dictionary<string, object>> Source()
        {
            foreach (var row in _data) yield return row;
            await Task.CompletedTask;
        }
    }

    /// <summary>Streams projected records. Explicit columns or mappings are required.</summary>
    public static Task WriteProjectedAsync<T>(IAsyncEnumerable<T> records, IProjectedExportFormatProvider provider,
        Stream output, DataExportOptions options, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(provider);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        var plan = StructuredProjection(options) ?? throw new ArgumentException("Streaming providers require explicit columns or mappings.", nameof(options));
        return WriteProjectedCoreAsync(records, provider, output, plan, options, cancellationToken);
    }

    /// <summary>Safely publishes a streamed custom format. Summary is null; progress and validation are available separately.</summary>
    public static Task<ExportFileResult> WriteProjectedFileAsync<T>(IAsyncEnumerable<T> records,
        IProjectedExportFormatProvider provider, string outputFile, DataExportOptions options,
        long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(provider);
        ArgumentNullException.ThrowIfNull(options);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteProjectedAsync(records, provider, output, options, token), cancellationToken, () => null);
    }

    private static async Task WriteProjectedCoreAsync<T>(IAsyncEnumerable<T> records,
        IProjectedExportFormatProvider provider, Stream output, ExportColumnMapping[] plan,
        DataExportOptions options, CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(output);
        token.ThrowIfCancellationRequested();
        if (!output.CanWrite) throw new ArgumentException("Output must be writable.", nameof(output));
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        if (plan.Length is < 1 or > 16_384) throw new ArgumentException("Projected providers require 1 to 16384 columns.");
        var headers = Array.AsReadOnly(plan.Select(m => m.OutputHeader ?? m.SourceName).ToArray());
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows,
            options.MaxRows == 0 ? 0 : options.ValidationReport?.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token);
        // Capture the policy and immutable plan before invoking external code.
        var report = SchemaValidationReport.ForOperation(options.ValidationReport);
        long offset = options.RowOffset;
        long? maxRows = options.MaxRows;
        long skipped = 0, selected = 0;
        await using (var writer = provider.CreateWriter(output) ?? throw new InvalidOperationException("Provider returned no writer."))
        {
            await writer.WriteHeaderAsync(headers, token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
            if (maxRows != 0)
            {
                await foreach (var record in records.WithCancellation(token).ConfigureAwait(false))
                {
                    token.ThrowIfCancellationRequested();
                    if (skipped < offset) { skipped++; continue; }
                    if (record is null) throw new ArgumentException("Records must not contain null objects.", nameof(records));
                    selected++;
                    var row = ProjectStructuredRow(ObjectToRow(record), plan, report, checked(offset + selected));
                    if (row is not null)
                    {
                        var values = Array.AsReadOnly(headers.Select(h => row[h] is DBNull ? null : row[h]).ToArray());
                        await writer.WriteRowAsync(values, token).ConfigureAwait(false);
                        progress?.RowWritten();
                    }
                    token.ThrowIfCancellationRequested();
                    if (maxRows is long limit && selected >= limit) break;
                }
            }
            token.ThrowIfCancellationRequested();
            await writer.CompleteAsync(token).ConfigureAwait(false);
            token.ThrowIfCancellationRequested();
        }
        await output.FlushAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        progress?.Finish();
    }
}
