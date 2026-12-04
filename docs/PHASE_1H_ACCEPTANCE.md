# Phase 1 acceptance checklist (development branch)

Scope: safe publication, bounded staging, mapped columns, formatting, schema policies, summaries and concurrent independent destinations.

New end-to-end tests cover a 20,000-row invalid async source with capped warnings, concurrent independent exports sharing a caller report, mutation of caller mapping lists from a progress callback, cancellation and progress exceptions before publication, and formula protection after conversion. Safe operations snapshot column lists and mapping cultures; custom delegates, sources, encoding and arbitrary dictionary implementations are still caller-owned. Do not mutate those during export.

Release gates:
- CI on .NET 8 and .NET 10, package build and compatibility checks; existing streaming XLSX performance workflow.
- Verify the new tests and review the diff against master. The existing package validation baseline is 2.0.0; compare against published 2.1.0 when choosing the next version.
- Do not merge or publish until the latest checks pass and release version is selected.
- No claim of fuzzing, mutation coverage, process-wide memory quota, filesystem crash durability, or multi-writer transaction isolation.
- Explicitly preserve legacy API behavior; no shared NuGet dependency. JSON/XML buffered paths and full streaming expansion remain Phase 2 work.

Additional gate: CI packs a temporary 2.2.0-preview.1 candidate against published 2.1.0 for API compatibility, without publishing or changing project version. Packed consumer exercises projection, schema filtering, masking, summaries and size-limit failure preservation on both frameworks.
