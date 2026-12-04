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
        return SafeFileOutput.WriteAsync(outputFile, maxOutputBytes, async (output, token) =>
        {
            token.ThrowIfCancellationRequested();
            var snapshot = RenderSaveSnapshot();
            token.ThrowIfCancellationRequested();
            if (maxOutputBytes is long limit && snapshot.Length > limit)
                throw new IOException("Report exceeds output byte limit.");
            await snapshot.CopyToAsync(output, 81920, token).ConfigureAwait(false);
        }, cancellationToken, () => null);
    }

    // ClosedXML keeps its last SaveAs stream as the workbook source. Never let
    // it keep a caller stream or a short-lived staging stream. Builder use is
    // single-threaded; the owned serialized workbook is retained until disposal.
    private MemoryStream RenderSaveSnapshot()
    {
        if (_ownedSaveIsCurrent)
        {
            _ownedSaveBuffer!.Position = 0;
            _workbook.Save();
        }
        else
        {
            var next = new MemoryStream();
            try { _workbook.SaveAs(next); }
            catch { next.Dispose(); throw; }
            _ownedSaveBuffer?.Dispose();
            _ownedSaveBuffer = next;
            _ownedSaveIsCurrent = true;
        }
        _ownedSaveBuffer!.Position = 0;
        return _ownedSaveBuffer;
    }
}
