using System.Globalization;

namespace DataExportPackage;

/// <summary>Reason a source value failed schema validation.</summary>
public enum SchemaErrorCode
{
    /// <summary>Required source field is absent.</summary>
    MissingField,
    /// <summary>Null is not permitted.</summary>
    NullNotAllowed,
    /// <summary>The native value is not assignable to the expected type.</summary>
    TypeMismatch,
    /// <summary>The numeric value is outside the inclusive range or cannot be represented as a decimal.</summary>
    NumericRange,
    /// <summary>The string exceeds its maximum UTF-16 length or is not a string.</summary>
    StringLength,
    /// <summary>The custom predicate returned false.</summary>
    CustomRule
}

/// <summary>Schema failure without including the rejected value.</summary>
public sealed class SchemaValidationException : IOException
{
    internal SchemaValidationException(SchemaErrorCode code, long rowNumber, string column)
        : base($"Schema validation failed: {code}, row {rowNumber}, column '{column}'.")
    {
        Code = code;
        RowNumber = rowNumber;
        Column = column;
    }

    /// <summary>Machine-readable reason.</summary>
    public SchemaErrorCode Code { get; }
    /// <summary>One-based source record number; zero denotes source schema metadata.</summary>
    public long RowNumber { get; }
    /// <summary>Source column name.</summary>
    public string Column { get; }
}

/// <summary>Opt-in rules on the native source value, before any transformation.</summary>
public sealed class ColumnSchema
{
    /// <summary>Require the source field to exist; independent of nullability.</summary>
    public bool Required { get; init; }
    /// <summary>Permit null/DBNull when the source field exists. Defaults to true.</summary>
    public bool AllowNull { get; init; } = true;
    /// <summary>Expected assignable CLR type, without parsing or coercion.</summary>
    public Type? ExpectedType { get; init; }
    /// <summary>Inclusive minimum for primitive numeric values representable as decimal.</summary>
    public decimal? Minimum { get; init; }
    /// <summary>Inclusive maximum for primitive numeric values representable as decimal.</summary>
    public decimal? Maximum { get; init; }
    /// <summary>Maximum UTF-16 code units of a non-null string.</summary>
    public int? MaxLength { get; init; }
    /// <summary>Trusted predicate for present, non-null native values. Exceptions propagate.</summary>
    public Func<object, bool>? Predicate { get; init; }

    internal void ValidateDefinition()
    {
        if (Minimum is decimal min && Maximum is decimal max && min > max)
            throw new ArgumentException("Schema minimum exceeds maximum.");
        if (MaxLength is < 0)
            throw new ArgumentException("Schema MaxLength cannot be negative.");
        if (ExpectedType is { } type && (type == typeof(void) || type.ContainsGenericParameters || type.IsByRef || type.IsPointer))
            throw new ArgumentException("Schema ExpectedType must be a closed value or reference type.");
    }

    internal bool Check(object? value, bool exists, long rowNumber, string column, SchemaValidationReport? report)
    {
        var violation = GetViolation(value, exists);
        if (violation is not SchemaErrorCode code) return true;
        report?.Record(code, rowNumber, column);
        if (report is null || report.Mode == SchemaValidationMode.Strict)
            throw new SchemaValidationException(code, rowNumber, column);
        return false;
    }

    private SchemaErrorCode? GetViolation(object? value, bool exists)
    {
        if (!exists && Required) return SchemaErrorCode.MissingField;
        if (value is null or DBNull)
        {
            return AllowNull ? null : SchemaErrorCode.NullNotAllowed;
        }
        if (ExpectedType is { } expected && !(Nullable.GetUnderlyingType(expected) ?? expected).IsInstanceOfType(value))
            return SchemaErrorCode.TypeMismatch;
        if (Minimum is not null || Maximum is not null)
        {
            if (value is not (byte or sbyte or short or ushort or int or uint or long or ulong or float or double or decimal))
                return SchemaErrorCode.NumericRange;
            decimal number;
            try { number = Convert.ToDecimal(value, CultureInfo.InvariantCulture); }
            catch (OverflowException) { return SchemaErrorCode.NumericRange; }
            if ((Minimum is decimal min && number < min) || (Maximum is decimal max && number > max))
                return SchemaErrorCode.NumericRange;
        }
        if (MaxLength is int length && (value is not string text || text.Length > length))
            return SchemaErrorCode.StringLength;
        if (Predicate is not null && !Predicate(value))
            return SchemaErrorCode.CustomRule;
        return null;
    }
}
