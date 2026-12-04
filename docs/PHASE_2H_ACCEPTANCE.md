# Phase 2H — streaming acceptance (unreleased)

The rollover writer now bounds the logical encoded JSON/NDJSON/XML row buffer during serialization, reserves document framing, and checks CSV UTF-8 length before allocating its byte array. XML rollover uses XmlWriter with entitized carriage returns, matching streaming XML text semantics. A source object, CSV string, serializer internals and MemoryStream capacity can still consume more than the encoded byte limit. No hard process-memory guarantee.

Added acceptance scenarios for oversized multibyte records after an initial part, carriage-return/markup round trip, and final progress callback failure after all parts have been staged. Existing tests cover cancellation, source windows, output caps, warning limits and reader ownership.

Initial 100,000-record CI benchmark (run 46707171186, one trial): buffered JSON 455.67 ms / 115232768 peak RSS bytes, streaming JSON 510.36 ms / 64835584; buffered XML 945.93 ms / 144338944, streaming XML 656.54 ms / 69226496. These are observations on one runner, not guaranteed improvements. Repeat at multiple sizes for stronger evidence.

Release gates: latest CI including compatibility, benchmark report correctness, review stacked PRs, and decide a release version separately. No crash-durability guarantee, comprehensive fuzzing or million-row run claimed. XLSX multi-workbook rollover remains out of scope.
