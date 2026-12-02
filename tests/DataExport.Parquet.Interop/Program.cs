using DataExportPackage;
using DataExportPackage.ParquetExport;

if (args.Length != 1) throw new ArgumentException("Expected a new output directory.");
Directory.CreateDirectory(args[0]);
var columns = new ParquetExportColumn[]
{
    new(new("Id"), ParquetValueKind.Int32) { IsNullable = false },
    new(new("Large"), ParquetValueKind.Int64),
    new(new("Measure"), ParquetValueKind.Double),
    new(new("Active"), ParquetValueKind.Boolean),
    new(new("Contact.Name", "Name") { UseNestedPath = true }, ParquetValueKind.String),
    new(new("Amount"), ParquetValueKind.Decimal) { DecimalPrecision = 12, DecimalScale = 2 },
    new(new("Day"), ParquetValueKind.Date),
    new(new("Instant"), ParquetValueKind.UtcTimestamp)
};
foreach (var codec in new[] { ParquetCompression.Uncompressed, ParquetCompression.Snappy, ParquetCompression.Gzip })
{
    var result = await ParquetExporter.WriteFileAsync(Rows(), Path.Combine(args[0], codec + ".parquet"),
        columns, new ParquetExportOptions { Compression = codec, RowGroupSize = 2 });
    if (result.Summary?.RowsWritten != 3) throw new InvalidDataException("Unexpected row count.");
}
await ParquetExporter.WriteFileAsync(Rows(0), Path.Combine(args[0], "empty.parquet"), columns);

static async IAsyncEnumerable<object> Rows(int count = 3)
{
    var day = new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc);
    for (int i = 0; i < count; i++)
    {
        yield return new
        {
            Id = i + 1, Large = 5_000_000_000L + i, Measure = i + 0.25d, Active = i % 2 == 0,
            Contact = new { Name = i == 1 ? null : "café" },
            Amount = i == 1 ? (decimal?)null : 123.45m + i,
            Day = day.AddDays(i), Instant = day.AddDays(i).AddMilliseconds(123)
        };
    }
    await Task.CompletedTask;
}
