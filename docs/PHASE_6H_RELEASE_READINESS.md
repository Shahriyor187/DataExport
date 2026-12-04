# Phase 6H — final acceptance and release readiness

All feature implementation stages are present in the stacked development branches. This checklist separates implementation from final validation and publication.

| Gate | Evidence before Phase 6H | Final revision requirement |
| --- | --- | --- |
| Core tests, package install, API compatibility, NuGet advisory scan | [CI](https://github.com/Shahriyor187/DataExport/actions/runs/47297021898) | Pass again |
| Stress and endurance | [4M records](https://github.com/Shahriyor187/DataExport/actions/runs/47295499246) | Pass again |
| Seeded fuzz and security acceptance | Core CI | Pass again |
| Installed source generator and example | Core CI | Pass again |
| Cross-package pipeline | ExcelExportKit cross-package workflow | Verify exact paired final candidate commits |
| Published-release comparison | [5M records](https://github.com/Shahriyor187/DataExport/actions/runs/47295499340) | Review new raw measurements |
| Scoped AOT/trimming, Parquet, independent rendering, Phase 2 and 5 benchmarks | Earlier phase workflows | Re-run on final branch; now triggered on push |

## Release procedure (not authorized)

1. Review latest exact-SHA workflow runs, artifacts, advisory inventory, compatibility checks and any performance flags. Review independent rendering output; test representative workloads and target deployment limits.
2. Obtain explicit approval for integration. Review and merge stacked PRs in dependency order (#28–#33), ensuring changes are not dropped when branches are retargeted. Revalidate combined master.
3. Approve a version separately (proposed 2.2.0, subject to compatibility). Stage version, final release notes, README labels, actual package metadata and cross-package version pins together. Do not reuse published 2.1.0.
4. Re-run the full checks on the exact versioned merge commit and inspect nupkg/snupkg, analyzer, dependency graph and hashes. Confirm that no preview-only links or claims misrepresent the package.
5. Obtain explicit publication approval; only then manually dispatch the guarded master-only publish workflow with the correct version and confirmation. Confirm NuGet listing and create the matching tag/release after success.

## Known limitations

Synthetic test results do not guarantee production throughput, constant memory, full AOT support, complete security or crash durability. Custom providers and templates require trust. Staging cannot sandbox arbitrary filesystem access. Parquet is optional source-only. Representative workload/deployment review and final versioned CI remain pending. No merge, version bump or publication performed in Phase 6H.
