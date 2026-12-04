# Phase 2B — forward-only XML (unreleased)

WriteXmlAsync and WriteXmlFileAsync accept async records and database readers. The new APIs use the same selection and source validation pipeline as streaming JSON/NDJSON, then an async XmlWriter rather than an XDocument. Output is UTF-8 without BOM, a data root with entry elements, encoded field names and escaped text. Null/DBNull values become empty elements. Empty input produces a valid empty document. Values are formatted using the existing invariant FormatValue convention (not an XSD type system). Invalid XML characters fail instead of being silently stripped. Carriage returns are entitized. Output is compact, with no claim of byte-for-byte equivalence to legacy XML. Field names use the existing EncodeLocalName convention, including the "_" fallback for empty keys.

The writer flushes after the first record and every 256 records, and on success; it does not buffer the full dataset. Individual rows, values, property getters and provider buffers still affect memory. No seeking is required. Reader and stream stay open. Cancellation is cooperative between operations; XmlWriter async methods do not accept cancellation tokens, so a blocked destination write may not be immediately interruptible. Caller streams may contain incomplete output on failure. Safe-file APIs preserve existing files before rename and bound staging-file growth. Source slicing precedes schema filtering; progress counts emitted entries. Legacy buffered XML methods are unchanged.

Example: await DataExporter.WriteXmlFileAsync(reader, "report.xml", maxOutputBytes: 100 * 1024 * 1024, cancellationToken: token);

No new dependencies. Pending CI and large-dataset benchmarking.
