namespace DataExportPackage;

/// <summary>Opts a top-level partial model into compile-time export mapping.</summary>
[AttributeUsage(AttributeTargets.Class | AttributeTargets.Struct, Inherited = false)]
public sealed class GenerateExportMapAttribute : Attribute { }

/// <summary>Explicitly includes a declared property in the generated export map.</summary>
[AttributeUsage(AttributeTargets.Property, Inherited = false)]
public sealed class ExportMapFieldAttribute(string? name = null) : Attribute
{
    /// <summary>Optional output name; null retains the property name.</summary>
    public string? Name { get; } = name;
    /// <summary>Ordering key used by the generated mapping.</summary>
    public int Order { get; set; }
}
