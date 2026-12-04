using System.Data.Common;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json;
using System.Xml;

namespace DataExportPackage;

/// <summary>Resource limits for a staged, multi-file export. All limits count actual emitted data.</summary>
public sealed class RolloverOptions
{
    /// <summary>Maximum emitted data records per part, excluding headers.</summary>
    public long MaxRowsPerFile { get; init; } = 100_000;
    /// <summary>Maximum actual UTF-8 bytes per part, including headers and framing.</summary>
    public long MaxBytesPerFile { get; init; } = 64L * 1024 * 1024;
    /// <summary>Maximum number of files in the published batch.</summary>
    public int MaxFiles { get; init; } = 1000;
    /// <summary>Maximum combined bytes of all part files.</summary>
    public long MaxTotalBytes { get; init; } = 1024L * 1024 * 1024;
}

/// <summary>One independently readable part of a published batch.</summary>
public sealed record RolloverPart(string OutputPath, long RowsWritten, long OutputBytes);

/// <summary>Details of a successfully published batch directory.</summary>
public sealed record RolloverResult(string OutputDirectory, IReadOnlyList<RolloverPart> Parts,
    long OutputBytes, TimeSpan Elapsed, OperationSummary Summary);

public sealed partial class DataExporter
{
    /// <summary>Streams records into a new directory of independently readable CSV, TSV, JSON, NDJSON or XML files.
    /// Delimited async sources require explicit Columns or ColumnMappings. Existing directories are never replaced.</summary>
    public static Task<RolloverResult> WriteRolloverAsync<T>(IAsyncEnumerable<T> records, string outputDirectory,
        ExportFormat format, RolloverOptions? rollover = null, DataExportOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        var plan = StructuredProjection(options);
        if ((format is ExportFormat.Csv or ExportFormat.Tsv) && plan is null)
            throw new ArgumentException("Delimited rollover requires explicit columns or mappings.", nameof(options));
        return WriteRolloverCoreAsync(Selected(cancellationToken), outputDirectory, format,
            rollover ?? new RolloverOptions(), options, plan, capture, cancellationToken);

        async IAsyncEnumerable<Dictionary<string, object>> Selected([EnumeratorCancellation] CancellationToken ct)
        {
            long skipped = 0, selected = 0;
            if (options.MaxRows == 0) yield break;
            await foreach (var record in records.WithCancellation(ct).ConfigureAwait(false))
            {
                ct.ThrowIfCancellationRequested();
                if (skipped < options.RowOffset) { skipped++; continue; }
                if (record is null) throw new ArgumentException("Records must not contain null objects.", nameof(records));
                var projected = ProjectStructuredRow(ObjectToRow(record), plan, capture.Report, checked(options.RowOffset + ++selected));
                if (projected is not null) yield return projected;
                if (options.MaxRows is long limit && selected >= limit) yield break;
            }
        }
    }

    /// <summary>Streams the current database result set into a new batch directory. The reader remains open.</summary>
    public static Task<RolloverResult> WriteRolloverAsync(DbDataReader reader, string outputDirectory,
        ExportFormat format, RolloverOptions? rollover = null, DataExportOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        cancellationToken.ThrowIfCancellationRequested();
        if (reader.IsClosed) throw new InvalidOperationException("Database reader is closed.");
        options ??= new DataExportOptions();
        var capture = new OperationCapture(options.Progress, options.ValidationReport, format);
        options = options.WithOperationCapture(capture);
        var names = Enumerable.Range(0, reader.FieldCount).Select(reader.GetName).ToArray();
        if (names.Any(string.IsNullOrWhiteSpace) || names.Distinct(StringComparer.Ordinal).Count() != names.Length)
            throw new ArgumentException("Database field names must be unique and nonempty.", nameof(reader));
        var plan = StructuredProjection(options) ?? names.Select(n => new ExportColumnMapping(n)).ToArray();
        NestedSourcePath.RejectDatabaseMappings(plan);
        var nameSet = new HashSet<string>(names, StringComparer.Ordinal);
        foreach (var mapping in plan)
            if (!nameSet.Contains(mapping.SourceName))
            {
                if (mapping.Schema?.Required == true)
                    throw new SchemaValidationException(SchemaErrorCode.MissingField, 0, mapping.SourceName);
                throw new ArgumentException("Unknown database column.", nameof(options));
            }
        var chosen = new HashSet<string>(plan.Select(m => m.SourceName), StringComparer.Ordinal);
        var readOrder = Enumerable.Range(0, names.Length).Where(i => chosen.Contains(names[i])).ToArray();
        return WriteRolloverCoreAsync(Selected(cancellationToken), outputDirectory, format,
            rollover ?? new RolloverOptions(), options, plan, capture, cancellationToken);

        async IAsyncEnumerable<Dictionary<string, object>> Selected([EnumeratorCancellation] CancellationToken ct)
        {
            long skipped = 0, selected = 0;
            while (options.MaxRows is null || selected < options.MaxRows.Value)
            {
                ct.ThrowIfCancellationRequested();
                if (!await reader.ReadAsync(ct).ConfigureAwait(false)) yield break;
                ct.ThrowIfCancellationRequested();
                if (skipped < options.RowOffset) { skipped++; continue; }
                var row = new Dictionary<string, object>(readOrder.Length, StringComparer.Ordinal);
                foreach (int ordinal in readOrder)
                {
                    ct.ThrowIfCancellationRequested();
                    bool isNull = await reader.IsDBNullAsync(ordinal, ct).ConfigureAwait(false);
                    ct.ThrowIfCancellationRequested();
                    row.Add(names[ordinal], isNull ? null! : reader.GetValue(ordinal));
                }
                var projected = ProjectStructuredRow(row, plan, capture.Report, checked(options.RowOffset + ++selected));
                if (projected is not null) yield return projected;
            }
        }
    }

    private static async Task<RolloverResult> WriteRolloverCoreAsync(
        IAsyncEnumerable<Dictionary<string, object>> records, string outputDirectory, ExportFormat format,
        RolloverOptions limits, DataExportOptions options, ExportColumnMapping[]? plan,
        OperationCapture capture, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentException.ThrowIfNullOrWhiteSpace(outputDirectory);
        if (format is not (ExportFormat.Csv or ExportFormat.Tsv or ExportFormat.Json or ExportFormat.Ndjson or ExportFormat.Xml))
            throw new ArgumentOutOfRangeException(nameof(format));
        if (limits.MaxRowsPerFile <= 0 || limits.MaxBytesPerFile <= 0 || limits.MaxFiles <= 0 ||
            limits.MaxFiles > 100_000 || limits.MaxTotalBytes <= 0)
            throw new ArgumentException("Rollover limits must be positive; MaxFiles cannot exceed 100,000.", nameof(limits));
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        if (format is ExportFormat.Json or ExportFormat.Ndjson) ValidateJsonHierarchy(options, plan);
        ExportProgressTracker.Validate(options.ProgressIntervalRows, options.TotalRows);
        bool delimited = format is ExportFormat.Csv or ExportFormat.Tsv;
        char delimiter = format == ExportFormat.Tsv ? '\t' : options.CsvDelimiter;
        if (delimited && (delimiter is '\0' or '\r' or '\n' or '"'))
            throw new ArgumentException("Invalid delimiter.", nameof(options));
        if (delimited && options.CsvEncoding is { } encoding &&
            (encoding.CodePage != Encoding.UTF8.CodePage || encoding.GetPreamble().Length != 0))
            throw new ArgumentException("Rollover supports UTF-8 without BOM only.", nameof(options));
        if (delimited && (plan is null || plan.Length == 0))
            throw new ArgumentException("Delimited rollover requires at least one column.", nameof(options));

        string destination = Path.TrimEndingDirectorySeparator(Path.GetFullPath(outputDirectory));
        string parent = Path.GetDirectoryName(destination) ?? throw new ArgumentException("Destination must be a new child directory.");
        if (!Directory.Exists(parent)) throw new DirectoryNotFoundException("Destination parent must exist.");
        if (Directory.Exists(destination) || File.Exists(destination)) throw new IOException("Destination already exists.");

        string extension = format switch { ExportFormat.Json => "json", ExportFormat.Ndjson => "ndjson",
            ExportFormat.Xml => "xml", ExportFormat.Tsv => "tsv", _ => "csv" };
        byte[] prefix = format switch
        {
            ExportFormat.Json => JsonOpen,
            ExportFormat.Xml => Utf8WithoutBom.GetBytes("<?xml version=\"1.0\" encoding=\"utf-8\"?><data>"),
            _ when delimited && options.CsvIncludeHeaders => Utf8WithoutBom.GetBytes(
                JoinCsv(plan!.Select(m => CsvValue(m.OutputHeader ?? m.SourceName, options.CsvProtectFormulas)), delimiter) + "\n"),
            _ => []
        };
        byte[] suffix = format switch { ExportFormat.Json => JsonClose,
            ExportFormat.Xml => Utf8WithoutBom.GetBytes("</data>"), _ => [] };
        long framing = (long)prefix.Length + suffix.Length;
        if (framing > limits.MaxBytesPerFile || framing > limits.MaxTotalBytes)
            throw new IOException("Part framing exceeds rollover byte budget.");

        var progress = ExportProgressTracker.Create(capture, options.ProgressIntervalRows,
            options.MaxRows == 0 ? 0 : capture.Report.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token);
        var clock = Stopwatch.StartNew();
        var stage = Path.Combine(parent, ".data-rollover-" + Guid.NewGuid().ToString("N"));
        if (OperatingSystem.IsWindows()) Directory.CreateDirectory(stage);
        else Directory.CreateDirectory(stage, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        var parts = new List<RolloverPart>();
        FileStream? current = null;
        long completedBytes = 0, currentBytes = 0, currentRows = 0;
        string? currentName = null;
        bool published = false;
        try
        {
            await foreach (var row in records.WithCancellation(token).ConfigureAwait(false))
            {
                token.ThrowIfCancellationRequested();
                // Serialize once. Byte limits include delimiters, repeated headers and closing framing.
                byte[] payload = SerializeRolloverRow(format is ExportFormat.Json or ExportFormat.Ndjson ? ShapeJsonRow(row, options) : row, format, delimiter, options.CsvProtectFormulas,
                    Math.Min(limits.MaxBytesPerFile - framing, limits.MaxTotalBytes - framing));
                long baseBytes = (long)payload.Length + framing;
                if (baseBytes > limits.MaxBytesPerFile)
                    throw new IOException("A single record cannot fit within the part byte limit.");
                long separator = format == ExportFormat.Json && currentRows > 0 ? 1 : 0;
                if (current is not null && (currentRows >= limits.MaxRowsPerFile ||
                    payload.LongLength + separator + suffix.Length > limits.MaxBytesPerFile - currentBytes))
                {
                    await FinishPart().ConfigureAwait(false);
                    separator = 0;
                }
                if (current is null) await OpenPart().ConfigureAwait(false);
                long needed = payload.LongLength + separator + suffix.Length;
                if (needed > limits.MaxTotalBytes - completedBytes - currentBytes)
                    throw new IOException("Batch exceeds total byte limit.");
                if (separator != 0)
                {
                    await current!.WriteAsync(JsonComma.AsMemory(), token).ConfigureAwait(false);
                    currentBytes++;
                }
                await current!.WriteAsync(payload.AsMemory(), token).ConfigureAwait(false);
                currentBytes += payload.Length;
                currentRows++;
                progress?.RowWritten();
            }
            // Empty input is one valid empty part (header-only for delimited output).
            if (current is null && parts.Count == 0) await OpenPart().ConfigureAwait(false);
            if (current is not null) await FinishPart().ConfigureAwait(false);
            progress?.Finish();
            var summary = capture.Snapshot();
            var result = new RolloverResult(destination, Array.AsReadOnly(parts.ToArray()), completedBytes, clock.Elapsed, summary);
            token.ThrowIfCancellationRequested();
            Directory.Move(stage, destination);
            published = true;
            return result;
        }
        finally
        {
            try { if (current is not null) await current.DisposeAsync().ConfigureAwait(false); }
            finally
            {
                if (!published)
                {
                    try { Directory.Delete(stage, true); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }

        async Task OpenPart()
        {
            token.ThrowIfCancellationRequested();
            if (parts.Count >= limits.MaxFiles) throw new IOException("Batch exceeds the file count limit.");
            if (framing > limits.MaxTotalBytes - completedBytes) throw new IOException("Batch exceeds total byte limit.");
            currentName = $"part-{parts.Count + 1:D6}.{extension}";
            var fileOptions = new FileStreamOptions
            { Mode = FileMode.CreateNew, Access = FileAccess.Write, Share = FileShare.None, Options = FileOptions.Asynchronous };
            if (!OperatingSystem.IsWindows()) fileOptions.UnixCreateMode = UnixFileMode.UserRead | UnixFileMode.UserWrite;
            current = new FileStream(Path.Combine(stage, currentName), fileOptions);
            currentBytes = 0;
            currentRows = 0;
            await current.WriteAsync(prefix.AsMemory(), token).ConfigureAwait(false);
            currentBytes = prefix.Length;
        }

        async Task FinishPart()
        {
            if (suffix.Length > limits.MaxTotalBytes - completedBytes - currentBytes)
                throw new IOException("Batch exceeds total byte limit.");
            await current!.WriteAsync(suffix.AsMemory(), token).ConfigureAwait(false);
            currentBytes += suffix.Length;
            await current.FlushAsync(token).ConfigureAwait(false);
            await current.DisposeAsync().ConfigureAwait(false);
            current = null;
            parts.Add(new RolloverPart(Path.Combine(destination, currentName!), currentRows, currentBytes));
            completedBytes += currentBytes;
            currentRows = 0;
            currentBytes = 0;
        }
    }

    private static byte[] SerializeRolloverRow(Dictionary<string, object> row, ExportFormat format,
        char delimiter, bool protect, long maxPayloadBytes)
    {
        if (format is ExportFormat.Csv or ExportFormat.Tsv)
        {
            var line = JoinCsv(row.Values.Select(v => CsvValue(v, protect)), delimiter) + "\n";
            if (Utf8WithoutBom.GetByteCount(line) > maxPayloadBytes)
                throw new IOException("A single record cannot fit within the byte limit.");
            return Utf8WithoutBom.GetBytes(line);
        }

        // Bound the encoded row buffer while serializing rather than checking only
        // after a complete byte array has been allocated. Serializer-internal and
        // source-value allocations are not covered by this logical byte budget.
        using var buffer = new MemoryStream();
        using var bounded = new BoundedOutputStream(buffer, maxPayloadBytes);
        if (format == ExportFormat.Xml)
        {
            using (var writer = XmlWriter.Create(bounded, new XmlWriterSettings
            {
                Encoding = Utf8WithoutBom, OmitXmlDeclaration = true,
                ConformanceLevel = ConformanceLevel.Fragment, CloseOutput = false,
                CheckCharacters = true, WriteEndDocumentOnClose = false,
                NewLineHandling = NewLineHandling.Entitize
            }))
            {
                writer.WriteStartElement("entry");
                foreach (var pair in row)
                    writer.WriteElementString(XmlConvert.EncodeLocalName(string.IsNullOrEmpty(pair.Key) ? "_" : pair.Key),
                        FormatValue(pair.Value is DBNull ? null : pair.Value));
                writer.WriteEndElement();
                writer.Flush();
            }
        }
        else
        {
            JsonSerializer.Serialize(bounded, row, CompactJson);
            if (format == ExportFormat.Ndjson) bounded.WriteByte((byte)'\n');
        }
        bounded.EnsureWithinLimit();
        return buffer.ToArray();
    }
}
