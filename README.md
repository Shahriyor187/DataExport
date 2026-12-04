# DataExport

[![NuGet](https://img.shields.io/nuget/v/DataExport)](https://www.nuget.org/packages/DataExport)
[![Build](https://github.com/Shahriyor187/DataExport/actions/workflows/ci.yml/badge.svg)](https://github.com/Shahriyor187/DataExport/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

Export C# objects, dictionaries and DataTables to JSON, XML, CSV, TSV and XLSX; stream async records and database results without materializing the full dataset. Version 2.1.0 includes dedicated TSV exports, database-to-CSV/TSV streaming, row windows and progress reporting.


> **Release status:** [v2.1.0 is available on NuGet](https://www.nuget.org/packages/DataExport/2.1.0). The released features below are available in v2.1.0; all sections marked preview are unreleased. See the [release notes](docs/RELEASE_V2_1_NOTES.md) and [v2.0.0 source](https://github.com/Shahriyor187/DataExport/tree/v2.0.0) for earlier-version reference. The package targets .NET 8 and .NET 10; prefer a supported .NET 10 runtime in production. Upgrades from 1.x may require changes: `DataExporter` is sealed and JSON uses `System.Text.Json`.

## Development candidate guide (unreleased)

For the complete feature guide, migration notes, security boundaries and runnable examples, see [the development guide](docs/DEVELOPMENT_GUIDE.md). The candidate supports generated mappings, custom formats, bounded parallel transforms and telemetry. Installing the currently published v2.1.0 does **not** provide these preview APIs.

## Phase 1 production export pipeline (unreleased preview)

The following APIs are present in the development candidate and **are not yet available in the published v2.1.0 package**.

```csharp
using DataExportPackage;
using System.Globalization;

var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow, maxWarnings: 100);
var options = new DataExportOptions
{
    ColumnMappings = [
        new("Score", "Points") {
            Schema = new ColumnSchema { Required = true, AllowNull = false, ExpectedType = typeof(int), Minimum = 0, Maximum = 1600 }
        },
        new("Amount") { Format = "F2", Culture = CultureInfo.InvariantCulture },
        new("Email") { ValueConverter = _ => "[redacted]" }
    ],
    ValidationReport = report
};
var result = await DataExporter.FromObjects(records).ExportFileAsync(
    "report.csv", ExportFormat.Csv, options, maxOutputBytes: 10 * 1024 * 1024);
Console.WriteLine(result.Summary!.RowsWritten);
```

- Safe-file APIs stage output before publication; existing destinations survive failures before rename.
- Use `WriteDelimitedFileAsync` and `WriteExcelFileAsync` for async records or database readers.
- Mapping selects, orders and renames fields. Validation precedes each cell's transformation. Strict is default; replacement and row skipping are explicit opt-ins.
- A successful result contains output bytes, duration and operation-specific row counts and bounded warnings. A supplied report may also accumulate partial observations from failed operations.
- Explicit .NET formatting creates text; native types remain native when no formatting is applied. Callbacks must be trusted and side-effect-free; valid cells in discarded rows may still invoke converters.
- Use an application-controlled destination directory. Output budgets bound the staging file, not all process memory or renderer scratch storage. Rename is not a crash-durability guarantee. Concurrent writers to one destination are not coordinated.

See the [Phase 1 acceptance checklist](docs/PHASE_1H_ACCEPTANCE.md) and [operation summaries](docs/PHASE_1G_OPERATION_SUMMARIES.md).


## Requirements

- .NET 8 or .NET 10

## Installation

```bash
dotnet add package DataExport
```

## Choose an export API

| Source | API | Formats | Memory model |
| --- | --- | --- | --- |
| Objects, dictionaries, DataTable | `FromObjects`, `FromDataTable`, `Export`, `ExportAsync` | JSON, XML, CSV, TSV, XLSX | Buffered input |
| Async records | `WriteCsvAsync`, `WriteTsvAsync`, `WriteExcelStreamingAsync` | CSV, XLSX, TSV | Forward-only source |
| Database reader | `WriteExcelStreamingAsync`, `WriteCsvAsync`, `WriteTsvAsync` | XLSX, CSV, TSV | Forward-only source |
| Multiple styled sheets | `ExcelReportBuilder` | XLSX | In-memory workbook |

See the [production integration guide](https://github.com/Shahriyor187/DataExport/blob/master/docs/PRODUCTION_GUIDE.md) for authenticated ASP.NET Core downloads, database ownership and security guidance.

## Quick start

```csharp
using DataExportPackage;

var records = new List<Dictionary<string, object>>
{
    new()
    {
        ["Name"] = "Amina",
        ["Age"] = 21,
        ["Country"] = "Uzbekistan"
    },
    new()
    {
        ["Name"] = "Ali",
        ["Age"] = 24,
        ["Country"] = "Uzbekistan"
    }
};

var exporter = new DataExporter(records);

exporter.ToJson("people.json");
exporter.ToXml("people.xml");
exporter.ToCsv("people.csv");
exporter.ToExcel("people.xlsx");
```

## Supported formats

| Method | Output | Notes |
| --- | --- | --- |
| `ToJson(path)` | JSON | Indented JSON, serialized with `System.Text.Json`. |
| `ToXml(path)` | XML | Creates a `data` root with one `entry` element per record. Invalid XML key characters are encoded. |
| `ToCsv(path)` | CSV | UTF-8 without BOM, comma-delimited, with quoted fields escaped. |
| `ToTsv(path, options)` | TSV | UTF-8 without BOM, tab-delimited, with quoted fields escaped. |
| `ToExcel(path)` | XLSX | Creates a worksheet named `Data`; no header row by default, preserving the original API behavior. |

CSV and Excel use the union of all dictionary keys, in the order those keys are first encountered. CSV includes a header row by default. If a record does not contain a particular key, the corresponding cell is empty.

To include an Excel header row:

```csharp
exporter.ToExcel("people-with-headers.xlsx", includeHeaders: true);
```

## Additional v2 export APIs

### Export C# objects and DataTables

```csharp
var users = new[] { new { Name = "Amina", Score = 1450 } };
DataExporter.Export(users, "users.csv", ExportFormat.Csv);
var exporter = DataExporter.FromObjects(users);
var fromTable = DataExporter.FromDataTable(myDataTable);
```

### Export directly to streams

The stream remains open after export, so web applications can write straight to the response. The CSV encoding can be specified with `DataExportOptions.CsvEncoding` (UTF-8 without BOM by default).

```csharp
var exporter = DataExporter.FromObjects(users);
await exporter.ExportAsync(httpContext.Response.Body, ExportFormat.Json,
    cancellationToken: httpContext.RequestAborted);
```

For very large CSV exports, use `DataExporter.WriteCsvAsync(IAsyncEnumerable<T>, stream)`. It writes rows as they arrive without holding the entire dataset in memory. For sparse dictionaries, provide an explicit `Columns` list.

### Configure CSV and Excel output

```csharp
var options = new DataExportOptions
{
    Columns = ["Name", "Score"],
    CsvDelimiter = ';',
    CsvEncoding = System.Text.Encoding.UTF8,
    CsvProtectFormulas = true,
    WorksheetName = "Results",
    ExcelIncludeHeaders = true,
    ExcelFreezeHeader = true,
    ExcelAutoFilter = true,
    ExcelAutoFitColumns = false
};
exporter.ToCsv("users.csv", options);
exporter.ToExcel("users.xlsx", options);
```

Excel writes numeric, Boolean and date values using native cell types. The original `ToExcel(path)` still omits the header row for compatibility. The options-based CSV methods protect against formula-like values by default. The original `ToCsv(path)` preserves its previous unmodified output for compatibility. For untrusted data, prefer `ToCsv(path, new DataExportOptions())` or `ToCsvAsync`.

### ASP.NET Core download example

```csharp
app.MapGet("/export/users", async (HttpContext context) =>
{
    var users = new[] { new { Name = "Amina", Score = 1450 } };
    context.Response.ContentType = "text/csv; charset=utf-8";
    context.Response.Headers.ContentDisposition = "attachment; filename=users.csv";
    await DataExporter.FromObjects(users)
        .ExportAsync(context.Response.Body, ExportFormat.Csv,
            cancellationToken: context.RequestAborted);
});
```

This package doesn't provide an HTTP endpoint or require ASP.NET Core itself.

## Partial exports (v2.1)

Set `RowOffset` and `MaxRows` on `DataExportOptions` or `StreamingExcelOptions` to select a zero-based window of data records. Null MaxRows means unlimited; zero means no data records. Negative values throw ArgumentOutOfRangeException. Headers are excluded from the count. Buffered exports discover columns from the original dataset; streaming exports infer columns from encountered records unless Columns is supplied. For a zero-row streaming export, supply Columns to guarantee headers without enumerating the source. Streaming stops at the requested limit, including across multiple XLSX sheets; caller-owned readers and streams remain open. Skipping rows in a database reader still advances the reader; for large offsets, prefer pagination in the database query itself.

## TSV exports (v2.1)

Use `ToTsv(path, options)`, `ToTsvAsync(stream, options, cancellationToken)`, `WriteTsvAsync(records, stream, options, cancellationToken)`, or `ExportFormat.Tsv` with the generic export methods. TSV forces a tab delimiter without modifying the supplied options; CSV encoding, headers, column order, row windows and formula protection remain configurable. Fields containing tabs, double quotes or newlines use CSV-style double-quote escaping. Default encoding is UTF-8 without BOM. Formula protection is enabled by default, and caller-owned streams stay open. Consumers should use a parser supporting quoted TSV, rather than splitting on tabs and newlines.

## Database-to-CSV and TSV streaming (v2.1)

Pass a `DbDataReader` positioned before its first record to `DataExporter.WriteCsvAsync(reader, stream, options, cancellationToken)` or `WriteTsvAsync(reader, stream, options, cancellationToken)`. Only the current result set is exported; the reader and stream remain caller-owned. Columns are discovered from reader metadata, so headers can be written even for empty result sets. Explicit column names are matched using ordinal, case-sensitive comparison; alias duplicate or blank database column names in SQL. Selected fields are accessed in ascending source ordinal order and emitted in the requested column order. Database nulls become empty fields.

RowOffset advances the reader without retrieving skipped field values. MaxRows limits data rows without an extra read; zero writes only configured headers and does not advance the reader. For large offsets, prefer database-side pagination. Cancellation is cooperative and depends in part on provider behavior. The destination may contain partial output after cancellation or failure; discard it. Memory usage scales with column metadata and individual row/field sizes, not the complete result set. Large individual database values are not chunk-streamed, and providers may buffer internally. Non-seekable writable streams are supported. TSV uses tab separators and CSV-style quoting; formula protection is enabled by default.

## Low-memory Excel exports (v2)

For large database queries, use the **direct-ZIP, forward-only** Open XML writer instead of `FromObjects(...)` or the existing ClosedXML workbook methods. The API consumes rows incrementally, preserves numeric/Boolean/date values and supports automatic sheet rollover. Supply `Columns` for empty sources or records with inconsistent properties. Rows and worksheet XML are written incrementally into ZIP entries without an in-memory Open XML package graph. The output stream only needs to be writable, so write-only file streams and non-seekable HTTP response streams are supported. Benchmark the workload before making production memory guarantees.

```csharp
await using var output = File.Create("students.xlsx");
await DataExporter.WriteExcelStreamingAsync(
    studentRows, // IAsyncEnumerable<Student>
    output,
    new StreamingExcelOptions
    {
        Columns = ["Name", "Score"],
        IncludeHeaders = true,
        SplitLargeWorksheets = true
    });
```

An overload accepts a live `DbDataReader`. The writer does not dispose your reader or destination stream. On cancellation or failure the partly written XLSX must be discarded. The streaming route does not offer ClosedXML-only features such as automatic column sizing, charts, or Excel formulas. Test large exports before using it in production.

## Export progress (v2.1)

Set `Progress` to an `IProgress<ExportProgress>` and `ProgressIntervalRows` to a positive number (default 1000). Reports contain processed data rows, an optional total, and elapsed time since the row-processing tracker was created. Headers and skipped rows are excluded. Reports are emitted at row intervals and once for a remaining count (including zero); a final interval-aligned count is not duplicated. Reports describe processing, not successful finalization or publication. Await the conversion task to determine success. Cancellation is checked before and after synchronous Report calls. Exceptions thrown directly by Report propagate; asynchronously dispatched Progress<T> handlers execute independently and their exceptions cannot be caught by the export. Keep callbacks fast and do not mutate the input, output or options during export. Caller-owned streams can contain partial output on failure and must be discarded.

Buffered exports calculate the selected row count; streaming exports accept an optional `TotalRows` estimate of output rows after selection. An estimate exceeded by the processed count becomes unknown. Unknown totals stay null (a zero-row limit is known to be zero). Progress-enabled DataExport file exports are not transactional; use a separate destination and publish it only after success when preservation matters.

## Multi-sheet Excel report builder

Use `ExcelReportBuilder` to create styled workbooks from several datasets. It supports nested property mapping, custom display headers and number formats, frozen headers, filters, alternating row styles and formula-based total rows.

```csharp
using var report = new ExcelReportBuilder();
report.AddSheet("Students", students, new ExcelReportSheetOptions
{
    Columns =
    [
        new ExcelReportColumn("Name", "Student"),
        new ExcelReportColumn("Score", "SAT score", "#,##0"),
        new ExcelReportColumn("Address.City", "City")
    ]
});
report.AddTotals("Students", 2);
report.AddSheet("Overview", new[] { new { Metric = "Total students", Value = 100 } });
report.SaveAs("report.xlsx");
```

This report builder uses an **in-memory workbook**, so use `WriteExcelStreamingAsync` instead for very large exports.

## Cancellation and memory characteristics (v2.1)

Async exports accept cancellation tokens. Cancellation is cooperative: row construction and streaming enumeration check the token, and asynchronous I/O receives it where supported. ClosedXML workbook saving, auto-fit, XML serialization internals, and ZIP finalization may be synchronous and cannot always be interrupted immediately. A caller-owned stream remains open; discard its contents after cancellation or failure, since partial bytes may already have been written. CSV and direct-ZIP XLSX streaming APIs avoid buffering all source rows; `FromObjects`, JSON/XML exports, buffered XLSX and the report builder retain data in memory. Stream output alone is not a low-memory guarantee.

## Notes

- The library writes to the file path you provide. The destination directory must already exist.
- Values in CSV, XML, and Excel are formatted using invariant culture where applicable.
- Null values are exported as empty strings in CSV, XML, and Excel. JSON preserves null values.
- The package does not currently export Word or PDF files.

## Validate performance and large files

The repository includes a separate BenchmarkDotNet project and a forward-only
XLSX stress runner. The stress runner generates rows on demand, writes a real
workbook to a FileStream using a direct ZIP writer, then verifies **every worksheet's physical row count** using a
streaming XML reader—without opening the file in ClosedXML.

```bash
# Small reproduction / CI smoke test
dotnet run -c Release --project benchmarks/DataExport.Benchmarks -- --stress --rows 10000 --max-rows-per-sheet 500000

# 100k records
dotnet run -c Release --project benchmarks/DataExport.Benchmarks -- --stress --rows 100000 --results perf-100k.json

# 1M records, forced worksheet rollover; optional peak limit
dotnet run -c Release --project benchmarks/DataExport.Benchmarks -- --stress --rows 1000000 --max-rows-per-sheet 500000 --max-peak-mb 512 --results perf-1m.json

# Statistical benchmark of in-memory vs forward-only Excel
dotnet run -c Release --project benchmarks/DataExport.Benchmarks -- --filter '*ExcelExportBenchmarks*'
```

The separate **Streaming XLSX performance validation** GitHub Actions workflow
runs a 10k-row smoke check on relevant PRs and exposes manual 100k and 1M
stress options after the workflow is merged. It uploads JSON metrics
(elapsed time, allocations, process peak working set and file size).
A 1M-row run with a 500,000-row worksheet limit should produce three
sheets, each with its own header. The max-peak-mb flag makes a configured
memory budget enforceable; it is not a guarantee of the same peak on
different machines. Comparing runs requires the same runner hardware,
.NET runtime, data shape and workload. Peak *process* memory includes
runtime overhead and should not be confused with managed allocations.

### Measured XLSX stress results

GitHub Actions, Ubuntu runner, .NET 10.0.15, five fields per synthetic
record (ID, name, score, Boolean, date), using the forward-only exporter.
Each XLSX's worksheet row counts were checked with streaming XML parsing.
These figures include runtime and ZIP-package overhead, and should not be
generalized to all servers.

| Records | Time | Peak process RAM | Output size | Worksheet rows |
| ---: | ---: | ---: | ---: | --- |
| 100,000 | 3.385 s | 114.3 MB | 1.42 MB | 100,001 |
| 1,000,000 | 11.204 s | 486.68 MB | 14.37 MB | 500,000 + 500,000 + 3 |

**Baseline:** These measurements were taken using the previous Open XML SDK package implementation.

### Direct-ZIP writer results (November 22, 2026)

Same GitHub Actions performance harness, .NET 10.0.15, four reported
processors and five synthetic columns. XML worksheet row counts were
verified for each run.

| Records | Time | Peak process RAM | Output size |
| ---: | ---: | ---: | ---: |
| 100,000 | 1.527 s | 65.4 MB | 4.63 MB |
| 1,000,000 | 3.860 s | 134.09 MB | 46.47 MB |

Compared with the earlier Open XML package writer at one million rows,
peak working set fell from 486.68 MB to 134.09 MB (approximately 72% lower),
and elapsed export time fell from 11.204 s to 3.860 s. The trade-off:
the resulting XLSX grew from 14.37 MB to 46.47 MB because this
implementation favors faster ZIP compression. These are *observed*
results, not guaranteed limits across different input shapes or hosts.
The output was validated structurally and the small-file regression
tests opened it with ClosedXML.

**These numbers are controlled benchmark observations, not production guarantees.**
Re-run the benchmark with your own data shape, hosting environment, and throughput
constraints before advertising performance numbers. Generated XLSX files are
deleted automatically by the harness.

## Try Export Studio — live sample application

See DataExport and ExcelExportKit **working together** in the [Export Studio demo](https://github.com/Shahriyor187/ExcelExportKit/tree/master/examples/ExportStudio). It's a self-contained ASP.NET Core 10 application with synthetic sales data, an interactive table and one-click CSV/JSON/XML/XLSX/PDF/DOCX downloads.

```powershell
git clone https://github.com/Shahriyor187/ExcelExportKit.git
cd ExcelExportKit
dotnet run --project examples/ExportStudio/ExportStudio.csproj --urls http://localhost:5075
```

Open [http://localhost:5075](http://localhost:5075). No credentials, database or uploads required.

**Copyable DataExport example:**

```csharp
using DataExportPackage;

var orders = new[]
{
    new { Customer = "Amina", Region = "Tashkent", Revenue = 450m },
    new { Customer = "Jasur", Region = "Samarkand", Revenue = 320m }
};

var exporter = DataExporter.FromObjects(orders);
exporter.ToCsv("orders.csv", new DataExportOptions { CsvProtectFormulas = true });
exporter.ToExcel("orders.xlsx", new DataExportOptions
{
    WorksheetName = "Orders",
    ExcelIncludeHeaders = true,
    ExcelAutoFilter = true
});
```

For Excel-to-PDF/DOCX conversions, see [ExcelExportKit](https://github.com/Shahriyor187/ExcelExportKit).





## License

MIT. See [LICENSE](LICENSE).

## Additional v2.1 performance checks

Run `dotnet run -c Release --project benchmarks/DataExport.Benchmarks -- --delimited-stress csv 1000000` (or `tsv`) to generate and verify every record in a synthetic large export. Run the same project with `--progress` to compare enabled and disabled CSV progress. See [v2.1.0 release notes](https://github.com/Shahriyor187/DataExport/blob/master/docs/RELEASE_V2_1_NOTES.md). These are workload-specific measurements, not guarantees.

## Forward-only structured exports (Phase 2 preview, unreleased)

`WriteJsonAsync`, `WriteNdjsonAsync`, and `WriteXmlAsync` accept asynchronous records or a database reader. Use `WriteJsonFileAsync` or `WriteXmlFileAsync` for staged publication, byte limits and operation summaries. See [JSON/NDJSON streaming](docs/PHASE_2A_JSON_STREAMING.md) and [XML streaming](docs/PHASE_2B_XML_STREAMING.md). These APIs are not part of published v2.1.0.

## Multi-file streaming exports (Phase 2 preview, unreleased)

`WriteRolloverAsync` splits async or database records into a new directory of CSV, TSV, JSON, NDJSON or XML parts using row, byte, file-count and total-output limits. See [rollover](docs/PHASE_2F_ROLLOVER.md) and [benchmarks](docs/PHASE_2G_BENCHMARKS.md). These APIs are not in published v2.1.0.

## Optional Parquet export (Phase 3 preview, unreleased)

The development-only `extensions/DataExport.Parquet` project provides staged flat-column Parquet export. It is not part of the published DataExport package and does not add Parquet.Net to core dependencies. See [Phase 3A](docs/PHASE_3A_PARQUET.md).

## Dataset inspection and structured data (Phase 3 preview, unreleased)

Use `Inspect` or `InspectAsync` for bounded source profiling before export. Inspection consumes async sources and readers; recreate or requery them for export. Use `UseNestedPath` for explicit source paths and `JsonNestDottedNames` for hierarchical JSON output. The optional Parquet project supports explicit logical types and compression; it remains non-packable and does not change the core dependency graph. See [inspection](docs/PHASE_3F_INSPECTION.md), [nested mapping](docs/PHASE_3D_NESTED_MAPPING.md), [JSON shaping](docs/PHASE_3E_JSON_SHAPING.md), [Parquet schema](docs/PHASE_3B_PARQUET_SCHEMA.md), and [integration](docs/PHASE_3G_INTEGRATION.md).

## Professional reporting (Phase 4 preview, unreleased)

Populate trusted XLSX templates with `ExportExcelTemplateAsync`, create sectioned reports using `ExcelReportBuilder.AddSectionedSheet`, and publish builder workbooks with `SaveFileAsync`. HTML reports support buffered, async and database exports with encoded text and fixed print CSS. See [templates](docs/PHASE_4A_EXCEL_TEMPLATES.md), [sections](docs/PHASE_4B_SECTIONED_REPORTS.md), [HTML](docs/PHASE_4F_HTML.md), [rendering](docs/PHASE_4G_RENDERING.md), and [acceptance](docs/PHASE_4H_ACCEPTANCE.md).

## Extensibility (Phase 5 preview, unreleased)

Use `ExportRowMap<T>` for explicit mappings or annotate a partial model with `GenerateExportMap` and `ExportMapField` for compiler-generated selectors. The candidate NuGet package contains the analyzer; no extra runtime package is needed. `ExportFormatRegistry` dispatches trusted providers, including projected writers. `ExportParallel.SelectAsync` offers bounded, ordered asynchronous transforms. File publication exposes opt-in .NET activity and meter instrumentation without adding an exporter. See the [development guide](docs/DEVELOPMENT_GUIDE.md), [generated mappings](docs/PHASE_5B_GENERATED_MAPPING.md), [providers](docs/PHASE_5E_PROJECTED_PROVIDERS.md), [parallelism](docs/PHASE_5G_PARALLEL.md) and [telemetry](docs/PHASE_5F_TELEMETRY.md).

## Acceptance evidence (Phase 6 preview, unreleased)

[Stress](docs/PHASE_6A_STRESS.md), [fuzz tests](docs/PHASE_6B_FUZZ.md), [security](docs/PHASE_6C_SECURITY.md), [packaged analyzers](docs/PHASE_6E_ANALYZER.md) and [release performance comparison](docs/PHASE_6F_REGRESSION.md) document bounded synthetic workloads, not security certification or a universal performance guarantee. The current candidate remains unreleased.

For the proposed next release, see [draft release notes](docs/RELEASE_2_2_DRAFT.md) and [final acceptance checklist](docs/PHASE_6H_RELEASE_READINESS.md). The release remains unapproved and unpublished.
