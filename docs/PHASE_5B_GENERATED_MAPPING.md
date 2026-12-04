# Phase 5B — generated export maps (unreleased)

The optional non-packable compiler project uses Roslyn 4.8 and an incremental generator targeting netstandard2.0. Reference the core normally and add a project reference to the generator with OutputItemType="Analyzer" ReferenceOutputAssembly="false". There is no Roslyn runtime reference in DataExport. This describes the historical Phase 5 project-reference workflow. Phase 6E bundles the analyzer in the existing candidate NuGet package; see [installed analyzer acceptance](PHASE_6E_ANALYZER.md).

    [GenerateExportMap]
    public partial record Customer(
        [property: ExportMapField("Id", Order = 0)] int Id,
        [property: ExportMapField("Customer.Name", Order = 1)] string Name);

    var exporter = DataExporter.FromMapped(customers, Customer.GeneratedExportMap);

Only explicitly marked, declared readable properties are included. Ordering is by Order, then ordinal property name. Names are literal, case-insensitively unique; dotted JSON output remains an independent option. Unmarked properties are never read. Accessors may be non-public because generation is inside the partial type. Supported models are top-level non-generic partial classes/records/structs, not file-local or ref-like types. Invalid model declarations, invalid/duplicate fields and empty/oversized maps report DEX001–DEX003 during compilation. No inherited-member discovery, field mapping, constructor generation, or automatic recursive traversal. Generated selectors avoid reflection for source extraction, not necessarily serialization or other dependencies. Positive compiler integration tests build on both core target frameworks. Negative diagnostics and installed analyzer distribution were subsequently verified in Phase 6E.
