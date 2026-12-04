namespace DataExportPackage;

/// <summary>Trusted custom format implementation. Do not dispose the supplied output,
/// retain it after completion, or report completion before all writes finish.</summary>
public interface IExportFormatProvider
{
    /// <summary>Identifier used to select this provider.</summary>
    string FormatId { get; }
    /// <summary>Writes the requested format to the caller-owned output stream.</summary>
    Task WriteAsync(DataExporter source, Stream output, DataExportOptions options, CancellationToken cancellationToken);
}

/// <summary>Immutable, instance-scoped format dispatch. No assembly scanning or global registration.</summary>
public sealed class ExportFormatRegistry
{
    private static readonly Dictionary<string, ExportFormat> BuiltIns = new(StringComparer.OrdinalIgnoreCase)
    {
        ["csv"] = ExportFormat.Csv, ["tsv"] = ExportFormat.Tsv, ["json"] = ExportFormat.Json,
        ["ndjson"] = ExportFormat.Ndjson, ["xml"] = ExportFormat.Xml, ["xlsx"] = ExportFormat.Excel,
        ["excel"] = ExportFormat.Excel, ["html"] = ExportFormat.Html
    };
    private readonly Dictionary<string, IExportFormatProvider> custom = new(StringComparer.OrdinalIgnoreCase);
    /// <summary>Canonical identifiers of the built-in and registered formats.</summary>
    public IReadOnlyList<string> SupportedFormats { get; }

    /// <summary>Creates a registry with optional trusted custom providers.</summary>
    public ExportFormatRegistry(IEnumerable<IExportFormatProvider>? providers = null)
    {
        if (providers is not null)
        {
            foreach (var provider in providers)
            {
                ArgumentNullException.ThrowIfNull(provider);
                string id = ValidateId(provider.FormatId);
                if (custom.Count >= 64 || BuiltIns.ContainsKey(id) ||
                    id.Equals("parquet", StringComparison.OrdinalIgnoreCase) || !custom.TryAdd(id, provider))
                    throw new ArgumentException("Duplicate, reserved or excessive format registrations.", nameof(providers));
            }
        }
        SupportedFormats = Array.AsReadOnly(BuiltIns.Keys.Where(id => id != "excel")
            .Concat(custom.Keys.Select(id => id.ToLowerInvariant())).OrderBy(id => id, StringComparer.Ordinal).ToArray());
    }

    private static string ValidateId(string id)
    {
        ArgumentNullException.ThrowIfNull(id);
        if (id.Length is < 1 or > 32 || !char.IsAsciiLetter(id[0]) ||
            id.Any(c => !(char.IsAsciiLetterOrDigit(c) || c is '-' or '_')))
            throw new ArgumentException("Format ID must be an ASCII identifier of 1 to 32 characters.", nameof(id));
        return id;
    }

    /// <summary>Returns whether the supplied valid format identifier is registered.</summary>
    public bool Supports(string formatId)
    {
        string id = ValidateId(formatId);
        return BuiltIns.ContainsKey(id) || custom.ContainsKey(id);
    }

    private IExportFormatProvider ResolveCustom(string id) =>
        custom.TryGetValue(id, out var provider) ? provider :
            throw new NotSupportedException("The requested export format is not registered.");

    /// <summary>Dispatches a built-in or explicitly registered provider to a caller-owned stream.</summary>
    public async Task ExportAsync(DataExporter source, Stream output, string formatId,
        DataExportOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(output);
        cancellationToken.ThrowIfCancellationRequested();
        if (!output.CanWrite) throw new ArgumentException("Output must be writable.", nameof(output));
        string id = ValidateId(formatId);
        options ??= new();
        if (BuiltIns.TryGetValue(id, out var format))
            await source.ExportAsync(output, format, options, cancellationToken).ConfigureAwait(false);
        else
            await ResolveCustom(id).WriteAsync(source, output, options, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
    }

    /// <summary>Publishes through the existing safe-file engine. Custom providers have no built-in row summary.</summary>
    public Task<ExportFileResult> ExportFileAsync(DataExporter source, string outputFile, string formatId,
        DataExportOptions? options = null, long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        string id = ValidateId(formatId);
        if (BuiltIns.TryGetValue(id, out var format))
            return source.ExportFileAsync(outputFile, format, options, maxOutputBytes, cancellationToken);
        var provider = ResolveCustom(id);
        options ??= new();
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes,
            (output, token) => provider.WriteAsync(source, output, options, token),
            cancellationToken, () => null);
    }
}
