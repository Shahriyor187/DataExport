# DataExport 2.2.0 — proposed release notes (unreleased)

Proposed minor release, subject to final API/behavior review and explicit approval. Source version remains 2.1.0; do not publish this candidate under the existing version. Published 2.1.0 remains unchanged.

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

Targets net8.0 and net10.0; prefer a supported runtime. Existing APIs remain available and package compatibility against 2.1.0 is tested. New behavior is opt-in where practical. Prefer staged APIs for replacement, verify application quotas and preserve explicit formula protection. See [development guide](DEVELOPMENT_GUIDE.md). Generated mapping is not a full-library Native AOT guarantee. A minor version is proposed because the changes are additive; validate actual behavior before approval.

## Acceptance evidence

[Stress](https://github.com/Shahriyor187/DataExport/actions/runs/47295499246): four million records, bounded synthetic workloads. [Release comparison](https://github.com/Shahriyor187/DataExport/actions/runs/47295499340): five million measured records, roughly 4.1% lower CSV/TSV allocations, no 25% review flag. [Installed package/example](https://github.com/Shahriyor187/DataExport/actions/runs/47297021898): both target frameworks, API compatibility, dependency audit, generated mapping and diagnostics. These runs are historical evidence, not approval of a future release commit.

## Release gates

See [final acceptance checklist](PHASE_6H_RELEASE_READINESS.md). No release date, tag or NuGet publication is authorized by this draft.
