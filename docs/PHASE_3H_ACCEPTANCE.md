# Phase 3H — advanced data engineering acceptance (unreleased)

Core Phase 3G installed-package CI passed. The independent Parquet workflow failed before executing jobs; its pip command contained an unquoted YAML colon followed by a space. The command is now a block scalar; the pinned CI-only PyArrow version is unchanged.

Opt-in JSON hierarchy rejects malformed UTF-16 paths, preventing replacement-character ambiguity while allowing valid supplementary characters. Parquet rejects malformed UTF-16 field names and string values before successful publication; diagnostic text does not include the invalid value. Added combined nested path, required schema, masking, hierarchy and NDJSON rollover tests. Existing limits and staged publication remain in force.

Release gates: latest CI, independent reader results, compatibility against published v2.1.0, review stacked PRs and separately approve optional extension distribution. Inspection is observational, property getters and converters are trusted code, and arbitrary object graphs/leaf values may incur serializer allocations. No exhaustive fuzzing, sandbox, global memory quota or guarantee of independent timestamp annotation compatibility. The extension remains non-packable; no release version changes.
