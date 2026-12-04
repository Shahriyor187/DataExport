using System.Data.Common;
using System.Runtime.CompilerServices;
using System.Text.Json;

namespace DataExportPackage;

public sealed partial class DataExporter
{
    private static readonly JsonSerializerOptions CompactJson = new() { WriteIndented = false };
    private static readonly byte[] JsonOpen = [(byte)'['];
    private static readonly byte[] JsonClose = [(byte)']'];
    private static readonly byte[] JsonComma = [(byte)','];
    private static readonly byte[] JsonNewline = [(byte)'\n'];

    /// <summary>Streams a JSON array of objects or NDJSON from asynchronous records. The caller owns the output.</summary>
    public static Task WriteJsonAsync<T>(IAsyncEnumerable<T> records, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteStructuredRecordsAsync(records, output, ExportFormat.Json, options, cancellationToken);

    /// <summary>Streams compact newline-delimited JSON from asynchronous records, using UTF-8 without BOM.</summary>
    public static Task WriteNdjsonAsync<T>(IAsyncEnumerable<T> records, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteStructuredRecordsAsync(records, output, ExportFormat.Ndjson, options, cancellationToken);

    /// <summary>Streams the current database result set as a JSON array. Reader and output remain caller-owned.</summary>
    public static Task WriteJsonAsync(DbDataReader reader, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteDatabaseStructuredAsync(reader, output, ExportFormat.Json, options, cancellationToken);

    /// <summary>Streams the current database result set as NDJSON. Reader and output remain caller-owned.</summary>
    public static Task WriteNdjsonAsync(DbDataReader reader, Stream output,
        DataExportOptions? options = null, CancellationToken cancellationToken = default) =>
        WriteDatabaseStructuredAsync(reader, output, ExportFormat.Ndjson, options, cancellationToken);

    /// <summary>Writes a staged JSON or NDJSON file from async records with an optional byte budget.</summary>
    public static Task<ExportFileResult> WriteJsonFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        ExportFormat format = ExportFormat.Json, DataExportOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        ValidateJsonFormat(format);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteStructuredRecordsAsync(records, output, format, options, token),
            cancellationToken, capture.Snapshot);
    }

    /// <summary>Writes a staged JSON or NDJSON file from a database reader, leaving it open.</summary>
    public static Task<ExportFileResult> WriteJsonFileAsync(DbDataReader reader, string outputFile,
        ExportFormat format = ExportFormat.Json, DataExportOptions? options = null, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        ValidateJsonFormat(format);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => WriteDatabaseStructuredAsync(reader, output, format, options, token),
            cancellationToken, capture.Snapshot);
    }

    /// <summary>Writes buffered records to a legacy path as NDJSON. Use ExportFileAsync for safe publication.</summary>
    public void ToNdjson(string filePath, DataExportOptions? options = null)
    {
        ValidateFilePath(filePath);
        options ??= new DataExportOptions();
        var plan = StructuredProjection(options);
        ValidateJsonHierarchy(options, plan);
        var progress = BufferedProgress(options);
        var (start, count) = RowWindow(options);
        using var output = File.Create(filePath);
        for (int i = 0; i < count; i++)
        {
            var row = ProjectStructuredRow(_data[start + i], plan, options.ValidationReport, (long)start + i + 1);
            if (row is null) continue;
            JsonSerializer.Serialize(output, ShapeJsonRow(row, options), CompactJson);
            output.Write(JsonNewline);
            progress?.RowWritten();
        }
        output.Flush();
        progress?.Finish();
    }

    private static void ValidateJsonFormat(ExportFormat format)
    {
        if (format is not (ExportFormat.Json or ExportFormat.Ndjson))
            throw new ArgumentOutOfRangeException(nameof(format));
    }

    private static ExportColumnMapping[]? StructuredProjection(DataExportOptions options)
    {
        var mapping = ResolveColumnMappings(options);
        if (mapping is not null) return mapping;
        if (options.Columns is null) return null;
        var columns = options.Columns.ToArray();
        if (columns.Any(string.IsNullOrWhiteSpace) || columns.Distinct(StringComparer.Ordinal).Count() != columns.Length)
            throw new ArgumentException("Columns must contain unique, nonempty names.", nameof(options));
        return columns.Select(name => new ExportColumnMapping(name)).ToArray();
    }

    private static Dictionary<string, object>? ProjectStructuredRow(Dictionary<string, object> source,
        ExportColumnMapping[]? plan, SchemaValidationReport? report, long rowNumber)
    {
        if (plan is null) return source;
        bool invalid = false;
        var result = new Dictionary<string, object>(plan.Length, StringComparer.Ordinal);
        foreach (var mapping in plan)
        {
            var exists = mapping.TryRead(source, out var value);
            result.Add(mapping.OutputHeader ?? mapping.SourceName,
                mapping.ValidateAndTransform(value, exists, rowNumber, report, ref invalid)!);
        }
        return report?.ShouldSkip(invalid) == true ? null : result;
    }

    private static async Task WriteStructuredRecordsAsync<T>(IAsyncEnumerable<T> records, Stream output,
        ExportFormat format, DataExportOptions? options, CancellationToken token)
    {
        ArgumentNullException.ThrowIfNull(records);
        options ??= new DataExportOptions();
        var plan = StructuredProjection(options);
        if (format is ExportFormat.Json or ExportFormat.Ndjson) ValidateJsonHierarchy(options, plan);
        async IAsyncEnumerable<Dictionary<string, object>> Selected([EnumeratorCancellation] CancellationToken ct)
        {
            long skipped = 0, selected = 0;
            if (options.MaxRows == 0) yield break;
            await foreach (var record in records.WithCancellation(ct).ConfigureAwait(false))
            {
                ct.ThrowIfCancellationRequested();
                if (skipped < options.RowOffset) { skipped++; continue; }
                if (record is null) throw new ArgumentException("Records must not contain null objects.", nameof(records));
                var source = ObjectToRow(record);
                selected++;
                var row = ProjectStructuredRow(source, plan, options.ValidationReport, checked(options.RowOffset + selected));
                if (row is not null) yield return row;
                if (options.MaxRows is long limit && selected >= limit) yield break;
            }
        }
        if (format == ExportFormat.Html)
            await WriteHtmlCoreAsync(Selected(token), output, options,
                (plan ?? throw new ArgumentException("HTML requires explicit columns.")).Select(m => m.OutputHeader ?? m.SourceName).ToArray(), token).ConfigureAwait(false);
        else
    await WriteStructuredCoreAsync(Selected(token), output, format, options, token).ConfigureAwait(false);
    }

    private static async Task WriteDatabaseStructuredAsync(DbDataReader reader, Stream output, ExportFormat format,
        DataExportOptions? options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(reader);
        if (reader.IsClosed) throw new InvalidOperationException("Database reader is closed.");
        options ??= new DataExportOptions();
        var plan = StructuredProjection(options);
        NestedSourcePath.RejectDatabaseMappings(plan);
        var names = Enumerable.Range(0, reader.FieldCount).Select(reader.GetName).ToArray();
        if (names.Any(string.IsNullOrWhiteSpace) || names.Distinct(StringComparer.Ordinal).Count() != names.Length)
            throw new ArgumentException("Database field names must be unique and nonempty.", nameof(reader));
        var ordinals = names.Select((name, index) => (name, index)).ToDictionary(x => x.name, x => x.index, StringComparer.Ordinal);
        if (plan is not null)
            foreach (var mapping in plan)
                if (!ordinals.ContainsKey(mapping.SourceName))
                {
                    if (mapping.Schema?.Required == true)
                        throw new SchemaValidationException(SchemaErrorCode.MissingField, 0, mapping.SourceName);
                    throw new ArgumentException($"Unknown database column '{mapping.SourceName}'.", nameof(options));
                }
        if (format is (ExportFormat.Json or ExportFormat.Ndjson) && options.JsonNestDottedNames)
            JsonHierarchy.Validate(plan?.Select(m => m.OutputHeader ?? m.SourceName) ?? names);
        var chosen = plan is null ? null : new HashSet<string>(plan.Select(m => m.SourceName), StringComparer.Ordinal);
        var readOrder = Enumerable.Range(0, names.Length).Where(i => chosen is null || chosen.Contains(names[i])).ToArray();

        async IAsyncEnumerable<Dictionary<string, object>> Selected([EnumeratorCancellation] CancellationToken ct)
        {
            long skipped = 0, selected = 0;
            while (options.MaxRows is null || selected < options.MaxRows.Value)
            {
                ct.ThrowIfCancellationRequested();
                if (!await reader.ReadAsync(ct).ConfigureAwait(false)) yield break;
                ct.ThrowIfCancellationRequested();
                if (skipped < options.RowOffset) { skipped++; continue; }
                var source = new Dictionary<string, object>(readOrder.Length, StringComparer.Ordinal);
                foreach (var index in readOrder)
                {
                    ct.ThrowIfCancellationRequested();
                    var isNull = await reader.IsDBNullAsync(index, ct).ConfigureAwait(false);
                    ct.ThrowIfCancellationRequested();
                    source.Add(names[index], isNull ? null! : reader.GetValue(index));
                }
                selected++;
                var row = ProjectStructuredRow(source, plan, options.ValidationReport, checked(options.RowOffset + selected));
                if (row is not null) yield return row;
            }
        }
        if (format == ExportFormat.Html)
            await WriteHtmlCoreAsync(Selected(token), output, options,
                plan?.Select(m => m.OutputHeader ?? m.SourceName).ToArray() ?? names, token).ConfigureAwait(false);
        else
            await WriteStructuredCoreAsync(Selected(token), output, format, options, token).ConfigureAwait(false);
    }

    private static Task WriteStructuredCoreAsync(IAsyncEnumerable<Dictionary<string, object>> rows,
        Stream output, ExportFormat format, DataExportOptions options, CancellationToken token) =>
        format == ExportFormat.Xml
            ? WriteXmlCoreAsync(rows, output, options, token)
            : WriteJsonCoreAsync(rows, output, format, options, token);

    private static async Task WriteJsonCoreAsync(IAsyncEnumerable<Dictionary<string, object>> rows,
        Stream output, ExportFormat format, DataExportOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(output);
        if (!output.CanWrite) throw new ArgumentException("Output must be writable.", nameof(output));
        ValidateJsonFormat(format);
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        var progress = ExportProgressTracker.Create(options.Progress, options.ProgressIntervalRows,
            options.MaxRows == 0 ? 0 : options.ValidationReport?.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token);
        bool array = format == ExportFormat.Json, first = true;
        if (array) await output.WriteAsync(JsonOpen.AsMemory(), token).ConfigureAwait(false);
        await foreach (var row in rows.WithCancellation(token).ConfigureAwait(false))
        {
            token.ThrowIfCancellationRequested();
            if (array && !first) await output.WriteAsync(JsonComma.AsMemory(), token).ConfigureAwait(false);
            await JsonSerializer.SerializeAsync(output, ShapeJsonRow(row, options), CompactJson, token).ConfigureAwait(false);
            if (!array) await output.WriteAsync(JsonNewline.AsMemory(), token).ConfigureAwait(false);
            first = false;
            progress?.RowWritten();
        }
        token.ThrowIfCancellationRequested();
        if (array) await output.WriteAsync(JsonClose.AsMemory(), token).ConfigureAwait(false);
        await output.FlushAsync(token).ConfigureAwait(false);
        token.ThrowIfCancellationRequested();
        progress?.Finish();
    }
}
