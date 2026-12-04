using ClosedXML.Excel;
using System.IO.Compression;

namespace DataExportPackage;

/// <summary>Explicit preformatted, empty data rectangle in a trusted XLSX template.
/// Header rows and surrounding content are authored in the template.</summary>
public sealed class ExcelTemplateOptions
{
    /// <summary>Name of the existing worksheet containing the data region.</summary>
    public string WorksheetName { get; init; } = "Data";
    /// <summary>One-based first data row.</summary>
    public int FirstRow { get; init; } = 2;
    /// <summary>One-based first data column.</summary>
    public int FirstColumn { get; init; } = 1;
    /// <summary>Maximum number of data rows that may be populated.</summary>
    public int RowCapacity { get; init; } = 1000;
    /// <summary>Maximum number of cells in the configured data rectangle.</summary>
    public long MaxRegionCells { get; init; } = 1_000_000;
    /// <summary>Maximum compressed template size in bytes.</summary>
    public long MaxTemplateBytes { get; init; } = 64L * 1024 * 1024;
    /// <summary>Maximum total expanded archive size in bytes.</summary>
    public long MaxExpandedTemplateBytes { get; init; } = 256L * 1024 * 1024;
    /// <summary>Maximum number of entries in the template archive.</summary>
    public int MaxArchiveEntries { get; init; } = 4096;
}

public sealed partial class DataExporter
{
    /// <summary>Populates an existing blank, unmerged template region and safely publishes a new XLSX.
    /// Explicit column mappings or columns are required. The template must be trusted and is never modified in place.</summary>
    public Task<ExportFileResult> ExportExcelTemplateAsync(string templateFile, string outputFile,
        ExcelTemplateOptions templateOptions, DataExportOptions options,
        long? maxOutputBytes = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templateFile);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        ArgumentNullException.ThrowIfNull(templateOptions);
        ArgumentNullException.ThrowIfNull(options);
        cancellationToken.ThrowIfCancellationRequested();
        string source = Path.GetFullPath(templateFile);
        string destination = Path.GetFullPath(outputFile);
        if (string.Equals(source, destination, OperatingSystem.IsWindows()
            ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
            throw new ArgumentException("Template and destination must be distinct.", nameof(outputFile));
        if (!string.Equals(Path.GetExtension(source), ".xlsx", StringComparison.OrdinalIgnoreCase) ||
            !string.Equals(Path.GetExtension(destination), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Template and destination must be XLSX files.");
        var capture = new OperationCapture(options.Progress, options.ValidationReport, ExportFormat.Excel);
        options = options.WithOperationCapture(capture);
        if (options.ColumnMappings is null && options.Columns is null)
            throw new ArgumentException("Explicit columns or mappings are required for a template.", nameof(options));
        var columns = SelectColumns(options, cancellationToken);
        if (columns.Count == 0) throw new ArgumentException("A template requires at least one column.", nameof(options));
        var maps = ResolveColumnMappings(options);
        ValidateTemplateRegion(templateOptions, columns.Count);
        var progress = BufferedProgress(options, cancellationToken);
        var (start, count) = RowWindow(options);

        return SafeFileOutput.WriteAsync(destination, maxOutputBytes, async (output, token) =>
        {
            using var input = File.OpenRead(source);
            ValidateTemplateArchive(input, templateOptions, token);
            using var workbook = new XLWorkbook(input);
            if (!workbook.TryGetWorksheet(templateOptions.WorksheetName, out var sheet))
                throw new ArgumentException("Template worksheet was not found.", nameof(templateOptions));
            int firstRow = templateOptions.FirstRow, firstColumn = templateOptions.FirstColumn;
            int lastRow = firstRow + templateOptions.RowCapacity - 1;
            int lastColumn = firstColumn + columns.Count - 1;

            foreach (var merged in sheet.MergedRanges)
            {
                var a = merged.RangeAddress;
                if (a.FirstAddress.RowNumber <= lastRow && a.LastAddress.RowNumber >= firstRow &&
                    a.FirstAddress.ColumnNumber <= lastColumn && a.LastAddress.ColumnNumber >= firstColumn)
                    throw new InvalidDataException("Template data region intersects merged cells.");
            }
            foreach (var table in sheet.Tables)
            {
                var a = table.RangeAddress;
                if (a.FirstAddress.RowNumber <= lastRow && a.LastAddress.RowNumber >= firstRow &&
                    a.FirstAddress.ColumnNumber <= lastColumn && a.LastAddress.ColumnNumber >= firstColumn)
                    throw new InvalidDataException("Template data region intersects an existing Excel table.");
            }
            for (int r = firstRow; r <= lastRow; r++)
            {
                token.ThrowIfCancellationRequested();
                for (int c = firstColumn; c <= lastColumn; c++)
                {
                    var cell = sheet.Cell(r, c);
                    if (cell.HasFormula || !cell.IsEmpty(XLCellsUsedOptions.Contents))
                        throw new InvalidDataException("Template data region must be empty.");
                }
            }

            int written = 0;
            for (int i = 0; i < count; i++)
            {
                token.ThrowIfCancellationRequested();
                var row = _data[start + i];
                bool invalid = false;
                var values = new object?[columns.Count];
                for (int c = 0; c < columns.Count; c++)
                {
                    token.ThrowIfCancellationRequested();
                    var exists = maps is not null ? maps[c].TryRead(row, out var value) : row.TryGetValue(columns[c], out value);
                    values[c] = maps is null ? value : maps[c].ValidateAndTransform(value, exists, (long)start + i + 1,
                        capture.Report, ref invalid);
                }
                if (capture.Report.ShouldSkip(invalid)) continue;
                if (written >= templateOptions.RowCapacity)
                    throw new IOException("Selected records exceed template row capacity.");
                for (int c = 0; c < columns.Count; c++)
                {
                    token.ThrowIfCancellationRequested();
                    if (values[c] is not (null or DBNull))
                        SetCellValue(sheet.Cell(firstRow + written, firstColumn + c), values[c]);
                }
                written++;
                progress?.RowWritten();
            }
            token.ThrowIfCancellationRequested();
            // ClosedXML save is synchronous; the staged stream enforces the logical output size.
            using var borrowed = new BoundedOutputStream(output, long.MaxValue);
            workbook.SaveAs(borrowed);
            token.ThrowIfCancellationRequested();
            await output.FlushAsync(token).ConfigureAwait(false);
            progress?.Finish();
        }, cancellationToken, capture.Snapshot);
    }

    private static void ValidateTemplateRegion(ExcelTemplateOptions options, int columns)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(options.WorksheetName);
        if (options.FirstRow < 1 || options.FirstColumn < 1 || options.RowCapacity < 1 ||
            (long)options.FirstRow + options.RowCapacity - 1 > 1_048_576 ||
            (long)options.FirstColumn + columns - 1 > 16_384 ||
            options.MaxRegionCells <= 0 || (long)options.RowCapacity * columns > options.MaxRegionCells ||
            options.MaxTemplateBytes <= 0 || options.MaxExpandedTemplateBytes <= 0 || options.MaxArchiveEntries <= 0)
            throw new ArgumentException("Invalid template region or resource limits.", nameof(options));
    }

    private static void ValidateTemplateArchive(Stream input, ExcelTemplateOptions options, CancellationToken token)
    {
        if (input.Length > options.MaxTemplateBytes)
            throw new InvalidDataException("Template exceeds compressed byte limit.");
        using (var archive = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true))
        {
            if (archive.Entries.Count > options.MaxArchiveEntries)
                throw new InvalidDataException("Template exceeds archive entry limit.");
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            long expanded = 0;
            var buffer = new byte[8192];
            foreach (var entry in archive.Entries)
            {
                token.ThrowIfCancellationRequested();
                if (!names.Add(entry.FullName))
                    throw new InvalidDataException("Template contains ambiguous duplicate entries.");
                if (entry.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Macro projects are not supported in XLSX templates.");
                if (entry.Length > options.MaxExpandedTemplateBytes - expanded)
                    throw new InvalidDataException("Template exceeds expanded byte limit.");
                using var content = entry.Open();
                int read;
                while ((read = content.Read(buffer, 0, buffer.Length)) != 0)
                {
                    token.ThrowIfCancellationRequested();
                    if (read > options.MaxExpandedTemplateBytes - expanded)
                        throw new InvalidDataException("Template exceeds expanded byte limit.");
                    expanded += read;
                }
            }
        }
        input.Position = 0;
    }
}
