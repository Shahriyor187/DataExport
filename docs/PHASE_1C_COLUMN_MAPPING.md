# Phase 1C: column mapping

Use ColumnMappings on DataExportOptions or StreamingExcelOptions to explicitly select, order and rename columns. It is mutually exclusive with legacy Columns (and streaming ColumnHeaders). Source names use existing lookup semantics; output names must be nonempty and case-insensitively unique. Missing object/dictionary fields yield blank cells/text or null JSON; database delimited exports reject unknown source fields, while streaming XLSX retains its existing missing-column behavior. JSON/XML only change projection when the new option is supplied; legacy Columns behavior remains unchanged. Native numeric and Boolean values remain native where supported. CSV/TSV aliases pass through the existing formula protection.

```csharp
var options = new DataExportOptions {
    ColumnMappings = [new("Score", "Points"), new("Name", "Student")]
};
await exporter.ExportFileAsync("report.csv", ExportFormat.Csv, options);
```

ExcelReportBuilder retains its existing independent column mapping API. Multi-level nested mapping is a later phase.
