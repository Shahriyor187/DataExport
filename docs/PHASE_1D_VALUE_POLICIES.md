# Phase 1D — value policies

Optional properties on ExportColumnMapping apply to data cells, not headers. Order: normalize DBNull, invoke trusted synchronous ValueConverter once (including null), substitute NullText, convert TimeZone, then apply Format/Culture. No policy retains prior behavior. Explicit Format or Culture produces text even in JSON/XLSX, not Excel number-format styles. Default formatting is invariant. TimeZone requires UTC DateTime or DateTimeOffset; use an explicit converter for other kinds. Excel has no timezone-aware cell type, so format with zzz to retain offset. Formula protection occurs after transformation. Converter exceptions propagate; use staged file APIs to preserve destinations. Do not mutate options, inputs or outputs inside callbacks. Masking covers only the selected output cell, not source files or logs. Independent ExcelReportBuilder remains unchanged.

Example: new ExportColumnMapping("Email") { ValueConverter = _ => "[redacted]" }.
