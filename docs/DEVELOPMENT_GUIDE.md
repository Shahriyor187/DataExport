# DataExport development guide (unreleased)

Published NuGet v2.1.0 remains the stable version. This guide describes the development candidate, not the currently downloadable package. The candidate targets .NET 8 and .NET 10; C# examples use collection expressions (C# 12 or later). The source package version has not been bumped. Use the clean local-package test instructions below rather than installing an unannounced version from NuGet.

## Choose your pipeline

| Goal | Candidate API | Important boundary |
| --- | --- | --- |
| Export an existing collection | FromObjects / FromDataTable / ExportFileAsync | Retains records in memory |
| Async CSV/TSV/XLSX | WriteDelimitedFileAsync / WriteExcelFileAsync | Forward-only records, staged file |
| Structured streaming | WriteJsonFileAsync (JSON/NDJSON), WriteXmlFileAsync | Source enumerated once |
| Partition large exports | WriteRolloverAsync | New directory only; enforce row/byte/file budgets |
| Profile data | InspectAsync | Consumes source; requery for export |
| Structured aliases | ColumnMappings, UseNestedPath, JsonNestDottedNames | Explicit paths, reject conflicts |
| Styled reports | ExportExcelTemplateAsync / AddSectionedSheet / SaveFileAsync | Buffered workbook, trusted templates |
| HTML | WriteHtmlFileAsync | Encoded text; not arbitrary HTML input |
| Mapping | ExportRowMap<T>, GeneratedExportMap | Source extraction avoids reflection |
| Extension | ExportFormatRegistry, projected providers | Trusted in-process callbacks |
| Observability | ExportTelemetry | Safe-file boundary only |
| Parallel work | ExportParallel.SelectAsync | Ordered, bounded in-flight record count |
| Parquet | extensions/DataExport.Parquet | Optional non-packable source project; not a distributed core feature |

## Runnable example

[Program.cs.txt](../examples/DevelopmentPreview/Program.cs.txt) is a complete console example using generated mappings, ordered parallel transformation, schema filtering, hierarchical JSON, staged output and HTML. It uses synthetic data and checks the output. To run the example on both frameworks with the exact locally packed candidate from the repository root (Bash, .NET 8 and 10 SDKs):

```bash
dotnet pack DataExport.csproj -c Release -o artifacts
bash .github/scripts/test-local-package.sh
```

This runs the installed consumer, the example and negative compiler fixtures. Use a fresh artifacts folder. The script isolates package restore and maps the library to the local feed. The analyzer is included in the candidate; use the normal PackageReference when released. A supported Roslyn 4.8 or newer compiler is needed. Generated mapping does not establish whole-library trimming/AOT compatibility; see [scoped assessment](PHASE_5C_AOT_ASSESSMENT.md).

## Migration and production boundaries

Existing released APIs remain available. Prefer safe-file APIs for replacement of existing files, and await successful completion before advertising a download. Direct stream output may be partial on failure. Safe publication protects the prior destination before rename, not against an untrusted filesystem actor, crash or concurrent writers. Use application-owned paths, authorization, quotas and cancellation. Byte caps do not limit all heap/scratch allocations. Do not log raw records or assume warning counts indicate success. Schema validation runs before mapping transformation; strict is default, lenient modes explicitly replace or skip. Keep CSV formula protection enabled for untrusted text; not a universal spreadsheet guarantee. Never interpolate untrusted values into formulas or SQL. Use trusted templates and providers only. Limit concurrency, row counts, field lengths and wall time at the application boundary. See [production guide](PRODUCTION_GUIDE.md).

## Reference and acceptance

- [Mapping and schema](PHASE_1C_COLUMN_MAPPING.md), [validation](PHASE_1F_VALIDATION_MODES.md), [summaries](PHASE_1G_OPERATION_SUMMARIES.md), [JSON](PHASE_2A_JSON_STREAMING.md), [XML](PHASE_2B_XML_STREAMING.md), [rollover](PHASE_2F_ROLLOVER.md).
- [Inspection](PHASE_3F_INSPECTION.md), [nested mapping](PHASE_3D_NESTED_MAPPING.md), [JSON hierarchy](PHASE_3E_JSON_SHAPING.md), [optional Parquet](PHASE_3A_PARQUET.md), [templates](PHASE_4A_EXCEL_TEMPLATES.md), [sectioned reports](PHASE_4B_SECTIONED_REPORTS.md), [HTML](PHASE_4F_HTML.md).
- [Explicit](PHASE_5A_EXPLICIT_MAPPING.md) and [generated mappings](PHASE_5B_GENERATED_MAPPING.md), [registry](PHASE_5D_FORMAT_REGISTRY.md), [projected writers](PHASE_5E_PROJECTED_PROVIDERS.md), [telemetry](PHASE_5F_TELEMETRY.md), [parallel transforms](PHASE_5G_PARALLEL.md).
- [Stress](PHASE_6A_STRESS.md), [fuzz](PHASE_6B_FUZZ.md), [adversarial acceptance](PHASE_6C_SECURITY.md), [analyzer packaging](PHASE_6E_ANALYZER.md), [performance comparison](PHASE_6F_REGRESSION.md). No security certification or universal speed claim.

The verified release comparison [run 47295499340](https://github.com/Shahriyor187/DataExport/actions/runs/47295499340) compared the published v2.1.0 and candidate on one hosted runner per framework: median CSV/TSV allocations were about 4.1% lower, with median elapsed time within 2.4% and peak working set within 0.8% across six workload/framework combinations. No 25% review threshold was crossed. Reproduce on your own hardware before adopting budgets. New formats are not measured against old versions that did not support them.
