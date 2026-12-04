using System.Runtime.CompilerServices;

namespace DataExportPackage;

/// <summary>Named, strongly typed source selector. No runtime property discovery is required.</summary>
public sealed record ExportField<T>(string Name, Func<T, object?> Select);

/// <summary>Immutable ordered mapping plan. Selectors are trusted caller code.</summary>
public sealed class ExportRowMap<T>
{
    private readonly ExportField<T>[] fields;
    /// <summary>Ordered names of the mapped fields.</summary>
    public IReadOnlyList<string> Columns { get; }

    /// <summary>Creates an immutable mapping from the supplied field selectors.</summary>
    public ExportRowMap(IEnumerable<ExportField<T>> fields)
    {
        ArgumentNullException.ThrowIfNull(fields);
        var snapshot = new List<ExportField<T>>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var field in fields)
        {
            if (snapshot.Count >= 16_384) throw new ArgumentException("Too many mapped fields.", nameof(fields));
            if (field is null || string.IsNullOrWhiteSpace(field.Name) || field.Name.Length > 1024 ||
                field.Select is null || !names.Add(field.Name))
                throw new ArgumentException("Invalid or duplicate mapped field.", nameof(fields));
            snapshot.Add(field);
        }
        if (snapshot.Count == 0) throw new ArgumentException("At least one mapped field is required.", nameof(fields));
        this.fields = snapshot.ToArray();
        Columns = Array.AsReadOnly(this.fields.Select(f => f.Name).ToArray());
    }

    /// <summary>Returns a fresh flat row. Null values remain present; names are literal.</summary>
    public Dictionary<string, object> Map(T record)
    {
        if (record is null) throw new ArgumentException("Source record cannot be null.", nameof(record));
        var row = new Dictionary<string, object>(fields.Length, StringComparer.Ordinal);
        foreach (var field in fields) row.Add(field.Name, field.Select(record)!);
        return row;
    }

    /// <summary>Maps records lazily, preserving source order.</summary>
    public IEnumerable<Dictionary<string, object>> Project(IEnumerable<T> records)
    {
        ArgumentNullException.ThrowIfNull(records);
        return records.Select(Map);
    }

    /// <summary>Forward-only mapping adapter. Disposes the source enumerator on early exit.</summary>
    public async IAsyncEnumerable<Dictionary<string, object>> ProjectAsync(IAsyncEnumerable<T> records,
        [EnumeratorCancellation] CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(records);
        cancellationToken.ThrowIfCancellationRequested();
        await foreach (var record in records.WithCancellation(cancellationToken).ConfigureAwait(false))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var row = Map(record);
            cancellationToken.ThrowIfCancellationRequested();
            yield return row;
        }
        cancellationToken.ThrowIfCancellationRequested();
    }
}

public sealed partial class DataExporter
{
    /// <summary>Builds a buffered exporter from explicit typed selectors rather than reflected properties.</summary>
    public static DataExporter FromMapped<T>(IEnumerable<T> records, ExportRowMap<T> map)
    {
        ArgumentNullException.ThrowIfNull(records);
        ArgumentNullException.ThrowIfNull(map);
        return new DataExporter(map.Project(records).ToList());
    }
}
