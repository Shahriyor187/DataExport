namespace DataExportPackage;

/// <summary>Handling of invalid selected data cells. Metadata and operational errors always fail.</summary>
public enum SchemaValidationMode
{
    /// <summary>Fail at the first invalid cell (default).</summary>
    Strict,
    /// <summary>Emit null/blank for invalid cells, bypassing their converters.</summary>
    ReplaceInvalidCell,
    /// <summary>Discard any selected row containing an invalid cell.</summary>
    SkipInvalidRow
}

/// <summary>A validation failure without the original cell value.</summary>
/// <param name="Code">Machine-readable failure code.</param>
/// <param name="RowNumber">Source row number.</param>
/// <param name="Column">Source column name.</param>
public sealed record SchemaWarning(SchemaErrorCode Code, long RowNumber, string Column);

/// <summary>Explicit caller-owned validation policy and bounded diagnostics. Use a fresh instance per operation.</summary>
public sealed class SchemaValidationReport
{
    private readonly object gate = new();
    private readonly List<SchemaWarning> warnings = new();
    private long invalidCells, skippedRows;
    private SchemaValidationReport? parent;

    /// <summary>Create a report with at most 10,000 stored warnings; zero retains counters only.</summary>
    public SchemaValidationReport(SchemaValidationMode mode = SchemaValidationMode.Strict, int maxWarnings = 100)
    {
        if (!Enum.IsDefined(mode)) throw new ArgumentOutOfRangeException(nameof(mode));
        if (maxWarnings < 0 || maxWarnings > 10_000) throw new ArgumentOutOfRangeException(nameof(maxWarnings));
        Mode = mode;
        MaxWarnings = maxWarnings;
    }

    /// <summary>Chosen validation policy.</summary>
    public SchemaValidationMode Mode { get; }
    /// <summary>Maximum stored warnings.</summary>
    public int MaxWarnings { get; }
    /// <summary>Total invalid cells encountered, including omitted warnings.</summary>
    public long InvalidCells { get { lock (gate) return invalidCells; } }
    /// <summary>Rows discarded by the schema policy.</summary>
    public long SkippedRows { get { lock (gate) return skippedRows; } }
    /// <summary>Number of warnings omitted because of the storage cap.</summary>
    public long OmittedWarnings { get { lock (gate) return invalidCells - warnings.Count; } }
    /// <summary>A snapshot of stored warnings in encounter order.</summary>
    public IReadOnlyList<SchemaWarning> Warnings { get { lock (gate) return warnings.ToArray(); } }

    internal static SchemaValidationReport ForOperation(SchemaValidationReport? parent) =>
        new(parent?.Mode ?? SchemaValidationMode.Strict, parent?.MaxWarnings ?? 100) { parent = parent };

    internal void Record(SchemaErrorCode code, long row, string column)
    {
        lock (gate)
        {
            invalidCells++;
            if (warnings.Count < MaxWarnings) warnings.Add(new(code, row, column));
        }
        parent?.Record(code, row, column);
    }

    internal bool ShouldSkip(bool invalid)
    {
        if (!invalid || Mode != SchemaValidationMode.SkipInvalidRow) return false;
        lock (gate) skippedRows++;
        parent?.ShouldSkip(true);
        return true;
    }
}
