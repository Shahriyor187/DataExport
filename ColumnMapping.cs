using System.Globalization;

namespace DataExportPackage;

/// <summary>Maps a source property, dictionary key or database column to an optional output name.</summary>
/// <param name="SourceName">Case-sensitive source name.</param>
/// <param name="OutputHeader">Output name; null preserves the source name.</param>
public sealed record ExportColumnMapping(string SourceName, string? OutputHeader = null)
{
    /// <summary>Opt in to a dot-separated, case-sensitive source property/key path.
    /// The default treats SourceName as a literal column name.</summary>
    public bool UseNestedPath { get; init; }

    internal bool TryRead<TValue>(IReadOnlyDictionary<string, TValue> row, out object? value)
    {
        if (UseNestedPath) return NestedSourcePath.TryRead(row, SourceName, out value);
        bool exists = row.TryGetValue(SourceName, out var raw);
        value = raw;
        return exists;
    }

    /// <summary>Optional synchronous transformation, including null. Exceptions propagate.</summary>
    public Func<object?, object?>? ValueConverter { get; init; }
    /// <summary>Explicit .NET format string; produces text in every format.</summary>
    public string? Format { get; init; }
    /// <summary>Optional text formatting culture; specifying it produces text.</summary>
    public CultureInfo? Culture { get; init; }
    /// <summary>Replacement for null after conversion.</summary>
    public string? NullText { get; init; }
    /// <summary>Target zone for UTC DateTime or DateTimeOffset values.</summary>
    public TimeZoneInfo? TimeZone { get; init; }

    /// <summary>Optional strict validation of the original source value.</summary>
    public ColumnSchema? Schema { get; init; }

    internal object? ValidateAndTransform(object? value, bool exists, long rowNumber,
        SchemaValidationReport? report, ref bool invalid)
    {
        if (Schema is not null && !Schema.Check(value, exists, rowNumber, SourceName, report))
        {
            invalid = true;
            return null;
        }
        return Transform(value);
    }

    internal object? Transform(object? value)
    {
        if (ValueConverter is null && Format is null && Culture is null && NullText is null && TimeZone is null)
            return value;
        if (value is DBNull) value = null;
        if (ValueConverter is not null) value = ValueConverter(value);
        if (value is null or DBNull) return NullText;
        if (TimeZone is not null)
            value = value switch
            {
                DateTimeOffset offset => TimeZoneInfo.ConvertTime(offset, TimeZone),
                DateTime date when date.Kind == DateTimeKind.Utc => TimeZoneInfo.ConvertTime(new DateTimeOffset(date), TimeZone),
                _ => throw new ArgumentException("Time zone conversion requires UTC DateTime or DateTimeOffset.")
            };
        if (Format is null && Culture is null) return value;
        var culture = Culture ?? CultureInfo.InvariantCulture;
        if (value is IFormattable formattable) return formattable.ToString(Format, culture);
        if (Format is not null) throw new FormatException("A format string requires an IFormattable value.");
        return Convert.ToString(value, culture);
    }
}

internal static class ColumnMappingPlan
{
    internal static ExportColumnMapping[] Create(IReadOnlyList<ExportColumnMapping> mappings)
    {
        if (mappings.Count == 0) throw new ArgumentException("ColumnMappings cannot be empty.");
        var result = mappings.ToArray();
        var sources = new HashSet<string>(StringComparer.Ordinal);
        var outputs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var map in result)
        {
            if (map is null || string.IsNullOrWhiteSpace(map.SourceName) ||
                string.IsNullOrWhiteSpace(map.OutputHeader ?? map.SourceName))
                throw new ArgumentException("Column mappings require nonempty names.");
            if (map.UseNestedPath) NestedSourcePath.Validate(map.SourceName);
            map.Schema?.ValidateDefinition();
            if (!sources.Add(map.SourceName) || !outputs.Add(map.OutputHeader ?? map.SourceName))
                throw new ArgumentException("Column mappings require unique sources and output names.");
        }
        return result;
    }
}

public sealed partial class DataExporter
{
    private static ExportColumnMapping[]? ResolveColumnMappings(DataExportOptions options)
    {
        if (options.ColumnMappings is null) return null;
        if (options.Columns is not null)
            throw new ArgumentException("ColumnMappings cannot be combined with Columns.", nameof(options));
        return ColumnMappingPlan.Create(options.ColumnMappings);
    }

    private static List<string>? MappedColumnNames(DataExportOptions options) =>
        ResolveColumnMappings(options)?.Select(c => c.SourceName).ToList();

    private static IReadOnlyList<string> OutputHeaders(IReadOnlyList<string> columns, DataExportOptions options) =>
        ResolveColumnMappings(options)?.Select(c => c.OutputHeader ?? c.SourceName).ToArray() ?? columns;

    private IEnumerable<Dictionary<string, object>> StructuredRows(DataExportOptions options,
        ExportProgressTracker? progress, CancellationToken token = default)
    {
        var mapping = ResolveColumnMappings(options);
        if (mapping is null)
            return progress is null ? SelectedRows(options) : TrackedRows(options, progress, token);
        return Project(SelectedRows(options), mapping, options.RowOffset, token, options.ValidationReport, progress);

        static IEnumerable<Dictionary<string, object>> Project(IEnumerable<Dictionary<string, object>> source,
            ExportColumnMapping[] plan, long offset, CancellationToken cancellationToken, SchemaValidationReport? report, ExportProgressTracker? progress)
        {
            long rowNumber = offset;
            foreach (var row in source)
            {
                rowNumber++;
                cancellationToken.ThrowIfCancellationRequested();
                bool invalid = false;
                var projected = new Dictionary<string, object>(plan.Length, StringComparer.Ordinal);
                foreach (var column in plan)
                {
                    var exists = column.TryRead(row, out var value);
                    projected.Add(column.OutputHeader ?? column.SourceName, column.ValidateAndTransform(value, exists, rowNumber, report, ref invalid)!);
                }
                if (report?.ShouldSkip(invalid) == true) continue;
                yield return projected;
                progress?.RowWritten();
            }
        }
    }
}
