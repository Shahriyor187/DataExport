using System.Collections;
using System.Reflection;

namespace DataExportPackage;

// Explicit finite traversal; never recursively walks an object graph or expands collections.
internal static class NestedSourcePath
{
    internal static void Validate(string path)
    {
        if (path.Length > 1024) throw new ArgumentException("Nested source path exceeds 1024 characters.");
        var segments = path.Split('.');
        if (segments.Length > 16 || segments.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("Nested source paths require 1..16 nonempty segments.");
    }

    internal static void RejectDatabaseMappings(IEnumerable<ExportColumnMapping>? maps)
    {
        if (maps?.Any(m => m?.UseNestedPath == true) == true)
            throw new ArgumentException("Nested source paths are not supported for database readers. Alias columns in the query.");
    }

    internal static bool TryRead<TValue>(IReadOnlyDictionary<string, TValue> row, string path, out object? value)
    {
        value = row;
        foreach (string segment in path.Split('.'))
        {
            if (value is null or DBNull) { value = null; return false; }
            if (value is IReadOnlyDictionary<string, object?> readOnly)
            {
                // Enforce ordinal semantics even for caller-provided case-insensitive maps.
                bool found = false;
                object? next = null;
                foreach (var pair in readOnly)
                    if (string.Equals(pair.Key, segment, StringComparison.Ordinal))
                    { next = pair.Value; found = true; break; }
                value = next;
                if (!found) return false;
            }
            else if (value is IDictionary dictionary)
            {
                bool found = false;
                object? next = null;
                foreach (DictionaryEntry pair in dictionary)
                    if (pair.Key is string key && string.Equals(key, segment, StringComparison.Ordinal))
                    { next = pair.Value; found = true; break; }
                value = next;
                if (!found) return false;
            }
            else
            {
                if (value is string or IEnumerable || value.GetType().IsPrimitive || value.GetType().IsEnum)
                { value = null; return false; }
                var property = value.GetType().GetProperty(segment, BindingFlags.Instance | BindingFlags.Public);
                if (property?.GetMethod is not { IsPublic: true, IsStatic: false } ||
                    property.GetIndexParameters().Length != 0)
                { value = null; return false; }
                value = property.GetValue(value);
            }
        }
        if (value is DBNull) value = null;
        return true;
    }
}
