using System.Collections;
using System.Data.Common;

namespace DataExportPackage;

/// <summary>Bounded source inspection. No value samples are retained.</summary>
public sealed class DatasetInspectionOptions
{
    /// <summary>Maximum number of source rows to inspect.</summary>
    public int MaxRows { get; init; } = 10_000;
    /// <summary>Maximum number of discovered columns.</summary>
    public int MaxColumns { get; init; } = 1024;
    /// <summary>Maximum number of source cells to observe.</summary>
    public long MaxObservedCells { get; init; } = 1_000_000;
}

/// <summary>Broad runtime value categories, not a guarantee of future row types.</summary>
public enum InspectedValueKind
{
    /// <summary>Integral numeric value.</summary>
    Integer,
    /// <summary>Binary floating-point value.</summary>
    FloatingPoint,
    /// <summary>Decimal numeric value.</summary>
    Decimal,
    /// <summary>Boolean value.</summary>
    Boolean,
    /// <summary>Text value.</summary>
    Text,
    /// <summary>Date and time value.</summary>
    DateTime,
    /// <summary>Date and time with an offset.</summary>
    DateTimeOffset,
    /// <summary>Date-only value.</summary>
    Date,
    /// <summary>Time-only value.</summary>
    Time,
    /// <summary>Time interval.</summary>
    Duration,
    /// <summary>Globally unique identifier.</summary>
    Guid,
    /// <summary>Binary data.</summary>
    Binary,
    /// <summary>Other object value.</summary>
    Object,
    /// <summary>Collection value.</summary>
    Collection
}

/// <summary>Statistics for a discovered source column within the inspected sample.</summary>
public sealed record DatasetColumnInspection(string Name, long PresentCount, long MissingCount,
    long NullCount, long BlankTextCount, long NonFiniteCount, int MaxTextLength,
    IReadOnlyList<InspectedValueKind> ObservedKinds)
{
    /// <summary>Single observed non-null category, or null for mixed or unobserved values.</summary>
    public InspectedValueKind? InferredKind => ObservedKinds.Count == 1 ? ObservedKinds[0] : null;
}

/// <summary>A sample report. Reaching the cap does not prove there are more rows.</summary>
public sealed record DatasetInspectionResult(long RowsInspected, bool RowLimitReached,
    IReadOnlyList<DatasetColumnInspection> Columns);

public sealed partial class DataExporter
{
    /// <summary>Inspects buffered source rows, not transformed output.</summary>
    public DatasetInspectionResult Inspect(DatasetInspectionOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        var stats = new DatasetInspector(options ?? new());
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var row in _data)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (stats.AtLimit) break;
            stats.Add(row, cancellationToken);
        }
        return stats.Snapshot();
    }

    /// <summary>Consumes at most MaxRows from an async source. The source is not rewound.</summary>
    public static async Task<DatasetInspectionResult> InspectAsync<T>(IAsyncEnumerable<T> records,
        DatasetInspectionOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        cancellationToken.ThrowIfCancellationRequested();
        var stats = new DatasetInspector(options ?? new());
        if (stats.AtLimit) return stats.Snapshot();
        await foreach (var record in records.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (record is null) throw new ArgumentException("Null source record.", nameof(records));
            stats.Add(ObjectToRow(record), cancellationToken);
            if (stats.AtLimit) break;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return stats.Snapshot();
    }

    /// <summary>Inspects the current database result set, consuming at most MaxRows without closing the reader.</summary>
    public static async Task<DatasetInspectionResult> InspectAsync(DbDataReader reader,
        DatasetInspectionOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(reader);
        cancellationToken.ThrowIfCancellationRequested();
        if (reader.IsClosed) throw new InvalidOperationException("Database reader is closed.");
        var stats = new DatasetInspector(options ?? new());
        if (reader.FieldCount > stats.MaxColumns)
            throw new InvalidDataException("Inspection column limit exceeded.");
        var names = Enumerable.Range(0, reader.FieldCount).Select(reader.GetName).ToArray();
        if (names.Distinct(StringComparer.Ordinal).Count() != names.Length)
            throw new ArgumentException("Database column names must be unique.", nameof(reader));
        foreach (var name in names) stats.Declare(name);
        while (!stats.AtLimit && await reader.ReadAsync(cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var row = new Dictionary<string, object>(names.Length, StringComparer.Ordinal);
            for (int i = 0; i < names.Length; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                row.Add(names[i], await reader.IsDBNullAsync(i, cancellationToken).ConfigureAwait(false)
                    ? null! : reader.GetValue(i));
            }
            stats.Add(row, cancellationToken);
        }
        cancellationToken.ThrowIfCancellationRequested();
        return stats.Snapshot();
    }

    private sealed class DatasetInspector
    {
        private readonly DatasetInspectionOptions options;
        private readonly Dictionary<string, Column> columns = new(StringComparer.Ordinal);
        private long rows, cells;
        internal int MaxColumns => options.MaxColumns;
        internal bool AtLimit => rows >= options.MaxRows;

        internal DatasetInspector(DatasetInspectionOptions options)
        {
            if (options.MaxRows is < 0 or > 1_000_000 || options.MaxColumns is < 1 or > 16_384 ||
                options.MaxObservedCells <= 0)
                throw new ArgumentOutOfRangeException(nameof(options));
            this.options = options;
        }

        internal Column Declare(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 1024)
                throw new InvalidDataException("Invalid inspection column name.");
            if (columns.TryGetValue(name, out var existing)) return existing;
            if (columns.Count >= options.MaxColumns) throw new InvalidDataException("Inspection column limit exceeded.");
            var column = new Column();
            columns.Add(name, column);
            return column;
        }

        internal void Add(Dictionary<string, object> row, CancellationToken token)
        {
            if (row.Count > options.MaxObservedCells - cells)
                throw new InvalidDataException("Inspection observed cell limit exceeded.");
            cells += row.Count;
            rows++;
            foreach (var pair in row)
            {
                token.ThrowIfCancellationRequested();
                var column = Declare(pair.Key);
                column.Present++;
                if (pair.Value is null or DBNull) { column.Null++; continue; }
                column.Kinds.Add(Classify(pair.Value));
                if (pair.Value is string text)
                {
                    if (string.IsNullOrWhiteSpace(text)) column.Blank++;
                    column.MaxLength = Math.Max(column.MaxLength, text.Length);
                }
                if (pair.Value is double d && !double.IsFinite(d) || pair.Value is float f && !float.IsFinite(f) ||
                    pair.Value is Half h && !Half.IsFinite(h)) column.NonFinite++;
            }
        }

        internal DatasetInspectionResult Snapshot() => new(rows, AtLimit,
            Array.AsReadOnly(columns.Select(p => new DatasetColumnInspection(p.Key, p.Value.Present,
                rows - p.Value.Present, p.Value.Null, p.Value.Blank, p.Value.NonFinite, p.Value.MaxLength,
                Array.AsReadOnly(p.Value.Kinds.OrderBy(k => k).ToArray()))).ToArray()));

        private static InspectedValueKind Classify(object value) => value switch
        {
            byte or sbyte or short or ushort or int or uint or long or ulong or Int128 or UInt128 => InspectedValueKind.Integer,
            double or float or Half => InspectedValueKind.FloatingPoint,
            decimal => InspectedValueKind.Decimal,
            bool => InspectedValueKind.Boolean,
            string or char => InspectedValueKind.Text,
            DateTime => InspectedValueKind.DateTime,
            DateTimeOffset => InspectedValueKind.DateTimeOffset,
            DateOnly => InspectedValueKind.Date,
            TimeOnly => InspectedValueKind.Time,
            TimeSpan => InspectedValueKind.Duration,
            Guid => InspectedValueKind.Guid,
            byte[] => InspectedValueKind.Binary,
            IDictionary => InspectedValueKind.Object,
            IEnumerable => InspectedValueKind.Collection,
            _ => InspectedValueKind.Object
        };

        internal sealed class Column
        {
            internal long Present, Null, Blank, NonFinite;
            internal int MaxLength;
            internal HashSet<InspectedValueKind> Kinds { get; } = new();
        }
    }
}
