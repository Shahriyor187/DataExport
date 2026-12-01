using System.Data.Common;
using System.Runtime.CompilerServices;
using System.Text;
using DataExportPackage;
using Parquet;
using Parquet.Data;
using Parquet.Schema;

namespace DataExportPackage.ParquetExport;

/// <summary>Supported flat nullable Parquet columns. No implicit numeric or text coercion.</summary>
public enum ParquetValueKind { Int32, Int64, Double, Boolean, String }

/// <summary>Explicit output type and existing source mapping policy.</summary>
public sealed record ParquetExportColumn(ExportColumnMapping Mapping, ParquetValueKind Kind);

/// <summary>Limits for one Parquet export. Row group bounds are not process memory guarantees.</summary>
public sealed class ParquetExportOptions
{
    public int RowGroupSize { get; init; } = 10_000;
    public int MaxRowGroups { get; init; } = 10_000;
    public long MaxRowGroupCells { get; init; } = 1_000_000;
    public long MaxRowGroupTextBytes { get; init; } = 32L * 1024 * 1024;
}

public static class ParquetExporter
{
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
        var specifications = columns.ToArray();
        var maps = ColumnMappingPlan.Create(specifications.Select(c => c?.Mapping ?? throw new ArgumentException("Invalid column.")).ToArray())
            .Select(m => m with { Culture = m.Culture is null ? null :
                System.Globalization.CultureInfo.ReadOnly((System.Globalization.CultureInfo)m.Culture.Clone()) }).ToArray();
        var fields = maps.Select((m, i) => CreateField(m.OutputHeader ?? m.SourceName, specifications[i].Kind)).ToArray();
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
                            bool exists = record.TryGetValue(maps[i].SourceName, out var raw);
                            values[i] = maps[i].ValidateAndTransform(raw, exists, rowNumber, capture.Report, ref invalid);
                        }
                        if (!capture.Report.ShouldSkip(invalid))
                        {
                            long rowText = 0;
                            for (int i = 0; i < values.Length; i++)
                            {
                                if (values[i] is DBNull) values[i] = null;
                                ValidateType(values[i], specifications[i].Kind, rowNumber, fields[i].Name);
                                if (values[i] is string text) rowText = checked(rowText + Encoding.UTF8.GetByteCount(text));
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
                            var data = ColumnData(group, i, specifications[i].Kind);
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

    private static DataField CreateField(string name, ParquetValueKind kind) => kind switch
    {
        ParquetValueKind.Int32 => new DataField<int?>(name),
        ParquetValueKind.Int64 => new DataField<long?>(name),
        ParquetValueKind.Double => new DataField<double?>(name),
        ParquetValueKind.Boolean => new DataField<bool?>(name),
        ParquetValueKind.String => new DataField(name, typeof(string), isNullable: true),
        _ => throw new ArgumentOutOfRangeException(nameof(kind))
    };

    private static void ValidateType(object? value, ParquetValueKind kind, long row, string name)
    {
        if (value is null) return;
        bool valid = kind switch
        {
            ParquetValueKind.Int32 => value is int,
            ParquetValueKind.Int64 => value is long,
            ParquetValueKind.Double => value is double d && double.IsFinite(d),
            ParquetValueKind.Boolean => value is bool,
            ParquetValueKind.String => value is string,
            _ => false
        };
        if (!valid) throw new InvalidDataException($"Parquet output type mismatch at row {row}, column '{name}'.");
    }

    private static Array ColumnData(List<object?[]> rows, int i, ParquetValueKind kind) => kind switch
    {
        ParquetValueKind.Int32 => rows.Select(r => (int?)r[i]).ToArray(),
        ParquetValueKind.Int64 => rows.Select(r => (long?)r[i]).ToArray(),
        ParquetValueKind.Double => rows.Select(r => (double?)r[i]).ToArray(),
        ParquetValueKind.Boolean => rows.Select(r => (bool?)r[i]).ToArray(),
        ParquetValueKind.String => rows.Select(r => (string?)r[i]).ToArray(),
        _ => throw new ArgumentOutOfRangeException(nameof(kind))
    };
}
