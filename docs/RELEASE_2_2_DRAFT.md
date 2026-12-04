# DataExport 2.2.0 — release notes

Published December 4, 2026: [NuGet](https://www.nuget.org/packages/DataExport/2.2.0) · [GitHub release](https://github.com/Shahriyor187/DataExport/releases/tag/v2.2.0). The release tag points to `efbdfd50cff0ae71bee3e6bdedba89a663bf8d47`. The existing 2.1.0 package is unchanged.

## What's new

- Safe-file export with staged publication, output-byte limits, per-operation statistics and bounded validation warnings.
- Ordered column mappings, aliases, formatting, value conversion, schema validation (strict, replace-invalid-cell, skip-invalid-row) and nested source paths.
- Forward-only JSON, NDJSON and XML for async records and database readers; staged multi-file rollover for CSV, TSV, JSON, NDJSON and XML.
- Dataset inspection and opt-in hierarchical JSON aliases.
- Trusted XLSX templates, sectioned Excel reports and standalone HTML reports.
- Explicit and source-generated export maps; the analyzer is included in the existing package without a Roslyn runtime dependency.
- Instance-scoped custom-format registry and projected writers, staged-file telemetry and ordered bounded parallel transforms.
- Optional Parquet support is a non-packable source extension, **not** a new distributed core format.

## Compatibility and migration

Targets net8.0 and net10.0; prefer a supported runtime. Existing APIs remain available and package compatibility against 2.1.0 is tested. New behavior is opt-in where practical. Prefer staged APIs for replacement, verify application quotas and preserve explicit formula protection. See [development guide](DEVELOPMENT_GUIDE.md). Generated mapping is not a full-library Native AOT guarantee. The minor version reflects the additive changes; validate application-specific behavior before deployment.

## Acceptance evidence

[Stress](https://github.com/Shahriyor187/DataExport/actions/runs/47295499246): four million records, bounded synthetic workloads. [Release comparison](https://github.com/Shahriyor187/DataExport/actions/runs/47295499340): five million measured records, roughly 4.1% lower CSV/TSV allocations, no 25% review flag. [Installed package/example](https://github.com/Shahriyor187/DataExport/actions/runs/47297021898): both target frameworks, API compatibility, dependency audit, generated mapping and diagnostics. These runs are historical development evidence.

## Final release evidence

- [Final master CI](https://github.com/Shahriyor187/DataExport/actions/runs/47315324360): 692 core test executions passed across .NET 8 and .NET 10, with no compiler warnings reported in core CI.
- [Final release performance comparison](https://github.com/Shahriyor187/DataExport/actions/runs/47315324386): passed configured review thresholds.
- [Public data interoperability validation](https://github.com/Shahriyor187/ExcelExportKit/actions/runs/47315033812): 959 CSV round-trip records and 756 original workbook numeric observations verified on each framework using the exact versioned candidates.
- [Publication workflow](https://github.com/Shahriyor187/DataExport/actions/runs/47316175093): NuGet accepted both package and symbol uploads.

Public and synthetic datasets do not replace deployment-specific validation. The original [Phase 6H checklist](PHASE_6H_RELEASE_READINESS.md) is historical planning evidence.
