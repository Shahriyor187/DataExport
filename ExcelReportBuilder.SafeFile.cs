namespace DataExportPackage;

public sealed partial class ExcelReportBuilder
{
    /// <summary>Safely publishes the current workbook to a staged XLSX file.
    /// Summary is null because the workbook may contain arbitrary report layouts.</summary>
    public Task<ExportFileResult> SaveFileAsync(string outputFile, long? maxOutputBytes = null,
        CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        ArgumentException.ThrowIfNullOrWhiteSpace(outputFile);
        if (!string.Equals(Path.GetExtension(outputFile), ".xlsx", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Report output must be an XLSX file.", nameof(outputFile));
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, (output, token) =>
        {
            token.ThrowIfCancellationRequested();
            using var borrowed = new BoundedOutputStream(output, long.MaxValue);
            _workbook.SaveAs(borrowed);
            token.ThrowIfCancellationRequested();
            return Task.CompletedTask;
        }, cancellationToken, () => null);
    }
}
