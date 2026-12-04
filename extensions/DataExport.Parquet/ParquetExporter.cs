using System.Data.Common;
using System.Runtime.CompilerServices;
using System.Text;
using DataExportPackage;
using Parquet;
using Parquet.Data;
using Parquet.Schema;

namespace DataExportPackage.ParquetExport;

/// <summary>Supported flat nullable Parquet columns. No implicit numeric or text coercion.</summary>
public enum ParquetValueKind { Int32, Int64, Double, Boolean, String, Decimal, Date, UtcTimestamp }

/// <summary>Explicit compression selection. Default preserves the dependency's default.</summary>
public enum ParquetCompression { Default, Uncompressed, Snappy, Gzip }

/// <summary>Explicit output type and existing source mapping policy.</summary>
public sealed record ParquetExportColumn(ExportColumnMapping Mapping, ParquetValueKind Kind)
{
    /// <summary>Whether the output field permits null after source validation and transformation.</summary>
    public bool IsNullable { get; init; } = true;
    /// <summary>Decimal precision, 1 through 28. Used only for Decimal fields.</summary>
    public int DecimalPrecision { get; init; } = 18;
    /// <summary>Decimal fractional digits. Values requiring rounding are rejected.</summary>
    public int DecimalScale { get; init; } = 2;
}

/// <summary>Limits for one Parquet export. Row group bounds are not process memory guarantees.</summary>
public sealed class ParquetExportOptions
{
    public ParquetCompression Compression { get; init; }
    public int RowGroupSize { get; init; } = 10_000;
    public int MaxRowGroups { get; init; } = 10_000;
    public long MaxRowGroupCells { get; init; } = 1_000_000;
    public long MaxRowGroupTextBytes { get; init; } = 32L * 1024 * 1024;
}

public static class ParquetExporter
{
    private static readonly UTF8Encoding StrictUtf8 = new(false, true);
    /// <summary>Writes async records to a staged Parquet file. Explicit columns define the stable schema.</summary>
    public static Task<ExportFileResult> WriteFileAsync<T>(IAsyncEnumerable<T> records, string outputFile,
        IReadOnlyList<ParquetExportColumn> columns, ParquetExportOptions? parquetOptions = null,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        return Run(records.SelectRows(cancellationToken), outputFile, columns, parquetOptions, options, maxOutputBytes, cancellationToken);
    }

    /// <summary>Writes the current database result set; the caller retains reader ownership.</summary>
    public static Task<ExportFileResult> WriteFileAsync(DbDataReader reader, string outputFile,
        IReadOnlyList<ParquetExportColumn> columns, ParquetExportOptions? parquetOptions = null,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(columns);
        if (reader.IsClosed) throw new InvalidOperationException("Database reader is closed.");
        NestedSourcePath.RejectDatabaseMappings(columns.Select(c => c?.Mapping ?? throw new ArgumentException("Invalid column.")).ToArray());
        var names = Enumerable.Range(0, reader.FieldCount).Select(reader.GetName).ToArray();
        if (names.Any(string.IsNullOrWhiteSpace) || names.Distinct(StringComparer.Ordinal).Count() != names.Length)
            throw new ArgumentException("Database field names must be unique and nonempty.", nameof(reader));
        var requested = new HashSet<string>(columns.Select(c => c?.Mapping?.SourceName ?? throw new ArgumentException("Invalid column.")), StringComparer.Ordinal);
        foreach (var name in requested)
            if (!names.Contains(name, StringComparer.Ordinal))
                throw new ArgumentException("Unknown database source column.", nameof(columns));
        var ordinals = Enumerable.Range(0, names.Length).Where(i => requested.Contains(names[i])).ToArray();
        return Run(ReadDatabase(), outputFile, columns, parquetOptions, options, maxOutputBytes, cancellationToken);

        async IAsyncEnumerable<Dictionary<string, object>> ReadDatabase([EnumeratorCancellation] CancellationToken ct = default)
        {
            while (await reader.ReadAsync(ct).ConfigureAwait(false))
            {
                ct.ThrowIfCancellationRequested();
                var row = new Dictionary<string, object>(ordinals.Length, StringComparer.Ordinal);
                foreach (int i in ordinals)
                {
                    ct.ThrowIfCancellationRequested();
                    row.Add(names[i], await reader.IsDBNullAsync(i, ct).ConfigureAwait(false) ? null! : reader.GetValue(i));
                }
                yield return row;
            }
        }
    }

    private static async IAsyncEnumerable<Dictionary<string, object>> SelectRows<T>(this IAsyncEnumerable<T> records,
        [EnumeratorCancellation] CancellationToken ct)
    {
        await foreach (var record in records.WithCancellation(ct).ConfigureAwait(false))
        {
            ct.ThrowIfCancellationRequested();
            if (record is null) throw new ArgumentException("Null source record.");
            yield return DataExporter.ObjectToRow(record);
        }
    }

    private static Task<ExportFileResult> Run(IAsyncEnumerable<Dictionary<string, object>> records,
        string outputFile, IReadOnlyList<ParquetExportColumn> columns, ParquetExportOptions? limits,
        DataExportOptions? options, long? maxOutputBytes, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(columns);
        options ??= new DataExportOptions();
        limits ??= new ParquetExportOptions();
        if (options.Columns is not null || options.ColumnMappings is not null)
            throw new ArgumentException("Specify mappings through ParquetExportColumn.", nameof(options));
        if (options.RowOffset < 0 || options.MaxRows is < 0)
            throw new ArgumentOutOfRangeException(nameof(options));
        ExportProgressTracker.Validate(options.ProgressIntervalRows, options.TotalRows);
        if (limits.RowGroupSize is < 1 or > 1_000_000 || limits.MaxRowGroups is < 1 or > 100_000 ||
            limits.MaxRowGroupCells <= 0 || limits.MaxRowGroupTextBytes <= 0 ||
            columns.Count == 0 || (long)columns.Count * limits.RowGroupSize > limits.MaxRowGroupCells)
            throw new ArgumentException("Invalid row group limits or column count.");
        if (!Enum.IsDefined(limits.Compression)) throw new ArgumentOutOfRangeException(nameof(limits));
        var specifications = columns.ToArray();
        var maps = ColumnMappingPlan.Create(specifications.Select(c => c?.Mapping ?? throw new ArgumentException("Invalid column.")).ToArray())
            .Select(m => m with { Culture = m.Culture is null ? null :
                System.Globalization.CultureInfo.ReadOnly((System.Globalization.CultureInfo)m.Culture.Clone()) }).ToArray();
        var fields = maps.Select((m, i) => CreateField(m.OutputHeader ?? m.SourceName, specifications[i])).ToArray();
        var schema = new ParquetSchema(fields);
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Parquet);
        var progress = ExportProgressTracker.Create(capture, options.ProgressIntervalRows,
            capture.Report.Mode == SchemaValidationMode.SkipInvalidRow ? null : options.TotalRows, token)!;

        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, async (output, ct) =>
        {
            // Non-owning wrapper protects the staging stream even if the dependency closes its wrapper.
            using var borrowed = new BoundedOutputStream(output, long.MaxValue);
            using (var writer = await ParquetWriter.CreateAsync(schema, borrowed, cancellationToken: ct).ConfigureAwait(false))
            {
                if (limits.Compression != ParquetCompression.Default)
                    writer.CompressionMethod = limits.Compression switch
                    {
                        ParquetCompression.Uncompressed => CompressionMethod.None,
                        ParquetCompression.Snappy => CompressionMethod.Snappy,
                        ParquetCompression.Gzip => CompressionMethod.Gzip,
                        _ => throw new ArgumentOutOfRangeException(nameof(limits))
                    };
                var group = new List<object?[]>(Math.Min(limits.RowGroupSize, 1024));
                int groups = 0;
                long textBytes = 0, skipped = 0, selected = 0;
                if (options.MaxRows != 0)
                    await foreach (var record in records.WithCancellation(ct).ConfigureAwait(false))
                    {
                        ct.ThrowIfCancellationRequested();
                        if (skipped < options.RowOffset) { skipped++; continue; }
                        long rowNumber = checked(options.RowOffset + ++selected);
                        bool invalid = false;
                        var values = new object?[maps.Length];
                        for (int i = 0; i < maps.Length; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            bool exists = maps[i].TryRead(record, out var raw);
                            values[i] = maps[i].ValidateAndTransform(raw, exists, rowNumber, capture.Report, ref invalid);
                        }
                        if (!capture.Report.ShouldSkip(invalid))
                        {
                            long rowText = 0;
                            for (int i = 0; i < values.Length; i++)
                            {
                                if (values[i] is DBNull) values[i] = null;
                                ValidateType(values[i], specifications[i], rowNumber, fields[i].Name);
                                if (values[i] is string text)
                                {
                                    try { rowText = checked(rowText + StrictUtf8.GetByteCount(text)); }
                                    catch (EncoderFallbackException)
                                    {
                                        throw new InvalidDataException($"Invalid UTF-16 text at row {rowNumber}, column '{fields[i].Name}'.");
                                    }
                                }
                            }
                            if (rowText > limits.MaxRowGroupTextBytes)
                                throw new IOException("A row exceeds the row group text byte limit.");
                            if (group.Count != 0 && (group.Count == limits.RowGroupSize || rowText > limits.MaxRowGroupTextBytes - textBytes))
                                await FlushGroup().ConfigureAwait(false);
                            group.Add(values);
                            textBytes += rowText;
                        }
                        if (options.MaxRows is long max && selected >= max) break;
                    }
                if (group.Count != 0) await FlushGroup().ConfigureAwait(false);
                ct.ThrowIfCancellationRequested();

                async Task FlushGroup()
                {
                    ct.ThrowIfCancellationRequested();
                    if (groups >= limits.MaxRowGroups) throw new IOException("Parquet row group count exceeds limit.");
                    using (var rowGroup = writer.CreateRowGroup())
                    {
                        for (int i = 0; i < fields.Length; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var data = ColumnData(group, i, specifications[i]);
                            await rowGroup.WriteColumnAsync(new DataColumn(fields[i], data), ct).ConfigureAwait(false);
                        }
                    }
                    groups++;
                    foreach (var _ in group) progress.RowWritten();
                    group.Clear();
                    textBytes = 0;
                }
            }
            ct.ThrowIfCancellationRequested();
            progress.Finish();
        }, token, capture.Snapshot);
    }

    private static DataField CreateField(string name, ParquetExportColumn column)
    {
        try { StrictUtf8.GetByteCount(name); }
        catch (EncoderFallbackException) { throw new ArgumentException("Parquet field names must contain valid UTF-16.", nameof(column)); }
        if (column.Kind == ParquetValueKind.Decimal &&
            (column.DecimalPrecision is < 1 or > 28 || column.DecimalScale < 0 ||
             column.DecimalScale > column.DecimalPrecision))
            throw new ArgumentException("Decimal precision must be 1..28 and scale 0..precision.", nameof(column));
        return column.Kind switch
        {
            ParquetValueKind.Int32 => new DataField(name, typeof(int), isNullable: column.IsNullable),
            ParquetValueKind.Int64 => new DataField(name, typeof(long), isNullable: column.IsNullable),
            ParquetValueKind.Double => new DataField(name, typeof(double), isNullable: column.IsNullable),
            ParquetValueKind.Boolean => new DataField(name, typeof(bool), isNullable: column.IsNullable),
            ParquetValueKind.String => new DataField(name, typeof(string), isNullable: column.IsNullable),
            ParquetValueKind.Decimal => new DecimalDataField(name, column.DecimalPrecision, column.DecimalScale, isNullable: column.IsNullable),
            ParquetValueKind.Date => new DateTimeDataField(name, DateTimeFormat.Date, isNullable: column.IsNullable),
            ParquetValueKind.UtcTimestamp => new DateTimeDataField(name, DateTimeFormat.DateAndTime, isNullable: column.IsNullable),
            _ => throw new ArgumentOutOfRangeException(nameof(column))
        };
    }

    private static bool FitsDecimal(decimal value, ParquetExportColumn column)
    {
        if (decimal.Round(value, column.DecimalScale) != value) return false;
        decimal bound = 1;
        for (int i = 0; i < column.DecimalPrecision - column.DecimalScale; i++) bound *= 10;
        return value > -bound && value < bound;
    }

    private static void ValidateType(object? value, ParquetExportColumn column, long row, string name)
    {
        if (value is null && column.IsNullable) return;
        bool valid = column.Kind switch
        {
            ParquetValueKind.Int32 => value is int,
            ParquetValueKind.Int64 => value is long,
            ParquetValueKind.Double => value is double d && double.IsFinite(d),
            ParquetValueKind.Boolean => value is bool,
            ParquetValueKind.String => value is string,
            ParquetValueKind.Decimal => value is decimal number && FitsDecimal(number, column),
            ParquetValueKind.Date => value is DateTime date && date.Kind == DateTimeKind.Utc && date.TimeOfDay == TimeSpan.Zero,
            ParquetValueKind.UtcTimestamp => value is DateTime instant && instant.Kind == DateTimeKind.Utc &&
                instant.Ticks % TimeSpan.TicksPerMillisecond == 0,
            _ => false
        };
        if (!valid) throw new InvalidDataException($"Parquet output constraint failed at row {row}, column '{name}'.");
    }

    private static Array Values<T>(List<object?[]> rows, int i, bool nullable) where T : struct =>
        nullable ? rows.Select(r => (T?)r[i]).ToArray() : rows.Select(r => (T)r[i]!).ToArray();

    private static Array ColumnData(List<object?[]> rows, int i, ParquetExportColumn column) => column.Kind switch
    {
        ParquetValueKind.Int32 => Values<int>(rows, i, column.IsNullable),
        ParquetValueKind.Int64 => Values<long>(rows, i, column.IsNullable),
        ParquetValueKind.Double => Values<double>(rows, i, column.IsNullable),
        ParquetValueKind.Boolean => Values<bool>(rows, i, column.IsNullable),
        ParquetValueKind.Decimal => Values<decimal>(rows, i, column.IsNullable),
        ParquetValueKind.Date or ParquetValueKind.UtcTimestamp => Values<DateTime>(rows, i, column.IsNullable),
        ParquetValueKind.String => rows.Select(r => (string?)r[i]).ToArray(),
        _ => throw new ArgumentOutOfRangeException(nameof(column))
    };
}
