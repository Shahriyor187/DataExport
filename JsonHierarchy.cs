namespace DataExportPackage;

// The branch marker is separate from leaf values, so a dictionary-valued leaf
// cannot accidentally be merged with a descendant path.
internal static class JsonHierarchy
{
    internal static void Validate(IEnumerable<string> names) =>
        Shape(names.Select(n => new KeyValuePair<string, object?>(n, null)));

    internal static Dictionary<string, object> Shape<T>(IEnumerable<KeyValuePair<string, T>> fields)
    {
        var root = new Branch();
        foreach (var field in fields)
        {
            string path = field.Key;
            if (path.Length > 1024) throw new ArgumentException("JSON output path exceeds 1024 characters.");
            for (int i = 0; i < path.Length; i++)
            {
                if (!char.IsSurrogate(path[i])) continue;
                if (!char.IsHighSurrogate(path[i]) || i + 1 >= path.Length || !char.IsLowSurrogate(path[i + 1]))
                    throw new ArgumentException("JSON output paths must contain valid UTF-16.");
                i++;
            }
            var segments = path.Split('.');
            if (segments.Length > 16 || segments.Any(string.IsNullOrWhiteSpace))
                throw new ArgumentException("JSON output paths require 1..16 nonempty segments.");
            var branch = root;
            for (int i = 0; i < segments.Length - 1; i++)
            {
                string segment = segments[i];
                if (!branch.Values.TryGetValue(segment, out var existing))
                {
                    var child = new Branch();
                    branch.Values.Add(segment, child);
                    branch = child;
                }
                else if (existing is Branch child) branch = child;
                else throw new ArgumentException("Conflicting JSON leaf and object paths.");
            }
            if (!branch.Values.TryAdd(segments[^1], field.Value!))
                throw new ArgumentException("Conflicting or duplicate JSON output paths.");
        }
        return Materialize(root);
    }

    private sealed class Branch
    {
        internal Dictionary<string, object> Values { get; } = new(StringComparer.Ordinal);
    }

    private static Dictionary<string, object> Materialize(Branch branch)
    {
        var result = new Dictionary<string, object>(branch.Values.Count, StringComparer.Ordinal);
        foreach (var pair in branch.Values)
            result.Add(pair.Key, pair.Value is Branch child ? Materialize(child) : pair.Value);
        return result;
    }
}

public sealed partial class DataExporter
{
    private static void ValidateJsonHierarchy(DataExportOptions options, ExportColumnMapping[]? plan)
    {
        if (options.JsonNestDottedNames && plan is not null)
            JsonHierarchy.Validate(plan.Select(m => m.OutputHeader ?? m.SourceName));
    }

    private static Dictionary<string, object> ShapeJsonRow(Dictionary<string, object> row, DataExportOptions options) =>
        options.JsonNestDottedNames ? JsonHierarchy.Shape(row) : row;

    private IEnumerable<Dictionary<string, object>> JsonOutputRows(DataExportOptions options,
        ExportProgressTracker? progress, CancellationToken token = default)
    {
        ValidateJsonHierarchy(options, ResolveColumnMappings(options));
        var rows = StructuredRows(options, progress, token);
        return options.JsonNestDottedNames ? rows.Select(row => JsonHierarchy.Shape(row)) : rows;
    }
}
