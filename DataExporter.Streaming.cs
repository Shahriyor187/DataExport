using System.Data.Common;
using System.Runtime.CompilerServices;

namespace DataExportPackage;

/// <summary>Options for the forward-only XLSX writer.</summary>
public sealed class StreamingExcelOptions
{
    /// <summary>Optional row progress notifications. Await the export itself to determine success.</summary>
    public IProgress<ExportProgress>? Progress { get => progress; init => progress = value; }
    private IProgress<ExportProgress>? progress;
    /// <summary>Number of data rows between progress notifications.</summary>
    public int ProgressIntervalRows { get; init; } = 1000;
    /// <summary>Optional estimated number of output data rows for streaming sources, after row selection.</summary>
    public long? TotalRows { get; init; }

    /// <summary>Number of data records to skip before exporting. Headers are excluded.</summary>
    public long RowOffset { get; init; }
    /// <summary>Maximum data records to export, or null for unlimited. Zero exports no data.</summary>
    public long? MaxRows { get; init; }

    /// <summary>Explicit input property/field names and order. Required when later records have different keys.</summary>
    public IReadOnlyList<string>? Columns { get; set; }

    /// <summary>Explicit ordered source names and aliases. Cannot be combined with Columns or ColumnHeaders.</summary>
    public IReadOnlyList<ExportColumnMapping>? ColumnMappings { get => columnMappings; init => columnMappings = value; }
    private IReadOnlyList<ExportColumnMapping>? columnMappings;

    /// <summary>Optional validation policy and bounded warning collector. Null uses strict mode.</summary>
    public SchemaValidationReport? ValidationReport { get => validationReport; init => validationReport = value; }
    private SchemaValidationReport? validationReport;

    internal StreamingExcelOptions WithOperationCapture(OperationCapture capture)
    {
        var copy = (StreamingExcelOptions)MemberwiseClone();
        copy.progress = capture;
        copy.validationReport = capture.Report;
        copy.Columns = Columns?.ToArray();
        copy.columnMappings = ColumnMappings?.Select(m => m is null ? null! : m with
        { Culture = m.Culture is null ? null : System.Globalization.CultureInfo.ReadOnly((System.Globalization.CultureInfo)m.Culture.Clone()) }).ToArray();
        copy.ColumnHeaders = ColumnHeaders is Dictionary<string, string> headers
            ? new Dictionary<string, string>(headers, headers.Comparer)
            : ColumnHeaders;
        return copy;
    }


    internal ExportColumnMapping[]? ResolvedValueMappings { get; init; }

    internal StreamingExcelOptions ResolveColumnMappings()
    {
        if (ColumnMappings is null) return this;
        if (Columns is not null || ColumnHeaders is not null)
            throw new ArgumentException("ColumnMappings cannot be combined with Columns or ColumnHeaders.");
        var mapping = ColumnMappingPlan.Create(ColumnMappings);
        return new StreamingExcelOptions
        {
            Columns = mapping.Select(c => c.SourceName).ToArray(),
            ResolvedValueMappings = mapping,
            ValidationReport = ValidationReport,
            ColumnHeaders = mapping.ToDictionary(c => c.SourceName, c => c.OutputHeader ?? c.SourceName, StringComparer.Ordinal),
            WorksheetName = WorksheetName, IncludeHeaders = IncludeHeaders,
            SplitLargeWorksheets = SplitLargeWorksheets, MaxRowsPerWorksheet = MaxRowsPerWorksheet,
            RowOffset = RowOffset, MaxRows = MaxRows, Progress = Progress,
            ProgressIntervalRows = ProgressIntervalRows, TotalRows = TotalRows
        };
    }

    /// <summary>Optional display headers keyed by input column name.</summary>
    public IReadOnlyDictionary<string, string>? ColumnHeaders { get; set; }

    /// <summary>Base worksheet name; automatically suffixed for additional sheets.</summary>
    public string WorksheetName { get; set; } = "Data";

    /// <summary>Include a bold header row on every worksheet.</summary>
    public bool IncludeHeaders { get; set; } = true;

    /// <summary>Split into additional worksheets when the row limit is reached.</summary>
    public bool SplitLargeWorksheets { get; set; } = true;

    /// <summary>Maximum physical rows per sheet, including any header. Default is Excel's actual limit.</summary>
    public int MaxRowsPerWorksheet { get; set; } = 1_048_576;
}

public sealed partial class DataExporter
{
    /// <summary>
    /// Writes worksheet XML incrementally from the source instead of buffering all input rows.
    /// Open XML package generation may still increase process memory as output grows.
    /// The caller owns and must dispose the destination stream.
    /// </summary>
    public static async Task WriteExcelStreamingAsync<T>(
        IAsyncEnumerable<T> records, Stream destination,
        StreamingExcelOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(records);
        options = (options ?? new StreamingExcelOptions()).ResolveColumnMappings();
        ValidateStreamingExcelArguments(destination, options);
        async IAsyncEnumerable<IReadOnlyDictionary<string, object?>> Rows(
            [EnumeratorCancellation] CancellationToken ct)
        {
            await foreach (var value in records.WithCancellation(ct).ConfigureAwait(false))
            {
                ct.ThrowIfCancellationRequested();
                if (value is null)
                    throw new ArgumentException("Records cannot contain null objects.", nameof(records));
                // The legacy row dictionary permits null values at runtime. Nullable annotations do not change its CLR type.
                yield return (IReadOnlyDictionary<string, object?>)(object)ObjectToRow(value);
            }
        }
        await WriteExcelStreamingCoreAsync(Rows(cancellationToken), destination, options, cancellationToken)
            .ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>
    /// Writes a database query result straight to XLSX, advancing the supplied reader with ReadAsync.
    /// The reader and destination stream remain owned by the caller.
    /// </summary>
    public static async Task WriteExcelStreamingAsync(
        DbDataReader reader, Stream destination,
        StreamingExcelOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(reader);
        options = (options ?? new StreamingExcelOptions()).ResolveColumnMappings();
        ValidateStreamingExcelArguments(destination, options);
        var fieldNames = Enumerable.Range(0, reader.FieldCount).Select(reader.GetName).ToArray();
        if (fieldNames.Distinct(StringComparer.Ordinal).Count() != fieldNames.Length)
            throw new ArgumentException("Database field names must be unique. Alias duplicate columns in the query.", nameof(reader));
        NestedSourcePath.RejectDatabaseMappings(options.ResolvedValueMappings);
        if (options.ResolvedValueMappings is { } mappings)
        {
            var available = new HashSet<string>(fieldNames, StringComparer.Ordinal);
            foreach (var map in mappings)
                if (map.Schema?.Required == true && !available.Contains(map.SourceName))
                    throw new SchemaValidationException(SchemaErrorCode.MissingField, 0, map.SourceName);
        }
        if (options.Columns is null)
            options = new StreamingExcelOptions
            {
                Columns = fieldNames,
                ValidationReport = options.ValidationReport,
                ColumnHeaders = options.ColumnHeaders,
                WorksheetName = options.WorksheetName,
                IncludeHeaders = options.IncludeHeaders,
                SplitLargeWorksheets = options.SplitLargeWorksheets,
                MaxRowsPerWorksheet = options.MaxRowsPerWorksheet,
                RowOffset = options.RowOffset,
                MaxRows = options.MaxRows,
                Progress = options.Progress,
                ProgressIntervalRows = options.ProgressIntervalRows,
                TotalRows = options.TotalRows
            };

        // The ZIP writer applies the row window. Supply empty rows for its
        // skipped records so no skipped or unselected field values are loaded.
        // Preserve the existing behavior for missing requested columns (blank cells).
        var selected = new HashSet<string>(options.Columns!, StringComparer.Ordinal);
        var readOrdinals = Enumerable.Range(0, fieldNames.Length)
            .Where(i => selected.Contains(fieldNames[i])).ToArray();
        var skippedRow = new Dictionary<string, object?>(StringComparer.Ordinal);

        async IAsyncEnumerable<IReadOnlyDictionary<string, object?>> Rows(
            [EnumeratorCancellation] CancellationToken ct)
        {
            long remainingSkip = options.RowOffset;
            while (true)
            {
                ct.ThrowIfCancellationRequested();
                var hasRow = await reader.ReadAsync(ct).ConfigureAwait(false);
                ct.ThrowIfCancellationRequested();
                if (!hasRow) yield break;
                if (remainingSkip > 0)
                {
                    remainingSkip--;
                    yield return skippedRow;
                    continue;
                }
                var row = new Dictionary<string, object?>(readOrdinals.Length, StringComparer.Ordinal);
                foreach (var i in readOrdinals)
                {
                    ct.ThrowIfCancellationRequested();
                    var isNull = await reader.IsDBNullAsync(i, ct).ConfigureAwait(false);
                    ct.ThrowIfCancellationRequested();
                    var value = isNull ? null : reader.GetValue(i);
                    ct.ThrowIfCancellationRequested();
                    row.Add(fieldNames[i], value);
                }
                yield return row;
            }
        }

        await WriteExcelStreamingCoreAsync(Rows(cancellationToken), destination, options, cancellationToken)
            .ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
    }

    private static Task WriteExcelStreamingCoreAsync(
        IAsyncEnumerable<IReadOnlyDictionary<string, object?>> rows, Stream output,
        StreamingExcelOptions options, CancellationToken cancellationToken) =>
        WriteExcelZipCoreAsync(rows, output, options, cancellationToken);

    private static void ValidateStreamingExcelArguments(Stream destination, StreamingExcelOptions options)
    {
        ValidateRowWindow(options.RowOffset, options.MaxRows);
        ExportProgressTracker.Validate(options.ProgressIntervalRows, options.TotalRows);
        ArgumentNullException.ThrowIfNull(destination);
        // ZipArchiveMode.Create supports writable non-seekable streams.
        if (!destination.CanWrite)
            throw new ArgumentException("Destination must be a writable stream.", nameof(destination));
        if (options.MaxRowsPerWorksheet < (options.IncludeHeaders ? 2 : 1) ||
            options.MaxRowsPerWorksheet > 1_048_576)
            throw new ArgumentOutOfRangeException(nameof(options.MaxRowsPerWorksheet));
        ArgumentException.ThrowIfNullOrWhiteSpace(options.WorksheetName);
        if (options.WorksheetName.IndexOfAny(['[', ']', ':', '*', '?', '/', '\\']) >= 0 ||
            options.WorksheetName.Length > 31)
            throw new ArgumentException("Invalid Excel worksheet name.", nameof(options));
        ValidateStreamingColumns(options.Columns);
    }

    private static void ValidateStreamingColumns(IReadOnlyList<string>? columns)
    {
        if (columns is null) return;
        if (columns.Count > 16_384)
            throw new ArgumentException("Excel supports at most 16,384 columns.", nameof(columns));
        if (columns.Any(string.IsNullOrWhiteSpace) ||
            columns.Distinct(StringComparer.Ordinal).Count() != columns.Count)
            throw new ArgumentException("Column names must be unique and nonempty.", nameof(columns));
    }

}
