using System.Data;
using DataExportPackage;
using DataExportPackage.ParquetExport;
using Parquet;
using Xunit;

namespace DataExport.Parquet.Tests;

public sealed class ParquetExportTests : IDisposable
{
    private readonly string dir = Directory.CreateTempSubdirectory().FullName;
    private string Destination => Path.Combine(dir, "data.parquet");
    private static ParquetExportColumn[] Columns => [
        new(new("Id", "Key"), ParquetValueKind.Int32),
        new(new("Name"), ParquetValueKind.String),
        new(new("Active"), ParquetValueKind.Boolean)];
    private static async IAsyncEnumerable<object> Rows(int count = 5)
    {
        for (int i = 0; i < count; i++)
        {
            await Task.Yield();
            yield return new { Id = i, Name = i == 1 ? null : "café", Active = i % 2 == 0 };
        }
    }

    [Fact]
    public async Task RoundTripMultipleRowGroupsAndNulls()
    {
        var result = await ParquetExporter.WriteFileAsync(Rows(), Destination, Columns, new() { RowGroupSize = 2 });
        Assert.Equal(5, result.Summary!.RowsWritten);
        Assert.Equal(ExportFormat.Parquet, result.Summary.Format);
        Assert.Equal(new FileInfo(Destination).Length, result.OutputBytes);
        using var stream = File.OpenRead(Destination);
        using var reader = await ParquetReader.CreateAsync(stream);
        Assert.Equal(3, reader.RowGroupCount);
        var fields = reader.Schema.GetDataFields();
        Assert.Equal("Key", fields[0].Name);
        using var group = reader.OpenRowGroupReader(0);
        Assert.Equal(new int?[] { 0, 1 }, (int?[])(await group.ReadColumnAsync(fields[0])).Data);
        Assert.Equal(new string?[] { "café", null }, (string?[])(await group.ReadColumnAsync(fields[1])).Data);
        Assert.Equal(new bool?[] { true, false }, (bool?[])(await group.ReadColumnAsync(fields[2])).Data);
    }

    [Fact]
    public async Task EmptyFileRetainsSchema()
    {
        var result = await ParquetExporter.WriteFileAsync(Rows(0), Destination, Columns);
        using var stream = File.OpenRead(Destination);
        using var reader = await ParquetReader.CreateAsync(stream);
        Assert.Equal(0, result.Summary!.RowsWritten);
        Assert.Equal(3, reader.Schema.GetDataFields().Length);
    }

    [Fact]
    public async Task DatabaseWindowAndFiltering()
    {
        using var table = new DataTable();
        table.Columns.Add("Id", typeof(int));
        table.Rows.Add(0); table.Rows.Add(-1); table.Rows.Add(2); table.Rows.Add(3);
        using var reader = table.CreateDataReader();
        var report = new SchemaValidationReport(SchemaValidationMode.SkipInvalidRow);
        var result = await ParquetExporter.WriteFileAsync(reader, Destination,
            [new(new("Id") { Schema = new() { Minimum = 0 } }, ParquetValueKind.Int32)],
            options: new() { RowOffset = 1, MaxRows = 2, ValidationReport = report });
        Assert.Equal(2, result.Summary!.RowsSelected);
        Assert.Equal(1, result.Summary.RowsWritten);
        Assert.Equal(1, result.Summary.RowsSkippedBySchema);
        Assert.False(reader.IsClosed);
        Assert.True(await reader.ReadAsync());
        Assert.Equal(3, reader.GetInt32(0));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1)]
    [InlineData(2)]
    public async Task LimitsPreserveDestination(int kind)
    {
        File.WriteAllText(Destination, "original");
        var limits = kind == 0 ? new ParquetExportOptions { RowGroupSize = 1, MaxRowGroups = 1 }
            : kind == 1 ? new ParquetExportOptions { MaxRowGroupTextBytes = 1 } : new ParquetExportOptions();
        await Assert.ThrowsAnyAsync<IOException>(() => ParquetExporter.WriteFileAsync(Rows(), Destination, Columns,
            limits, maxOutputBytes: kind == 2 ? 1 : null));
        Assert.Equal("original", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task OutputTypeMismatchDoesNotPublish()
    {
        await Assert.ThrowsAsync<InvalidDataException>(() => ParquetExporter.WriteFileAsync(Rows(), Destination,
            [new(new("Id"), ParquetValueKind.String)]));
        Assert.False(File.Exists(Destination));
    }

    [Fact]
    public async Task CancellationPreservesDestination()
    {
        File.WriteAllText(Destination, "original");
        using var cts = new CancellationTokenSource();
        cts.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => ParquetExporter.WriteFileAsync(Rows(), Destination,
            Columns, cancellationToken: cts.Token));
        Assert.Equal("original", File.ReadAllText(Destination));
    }


    [Theory]
    [InlineData(ParquetCompression.Default)]
    [InlineData(ParquetCompression.Uncompressed)]
    [InlineData(ParquetCompression.Snappy)]
    [InlineData(ParquetCompression.Gzip)]
    public async Task LogicalTypesAndRequiredFieldsRoundTrip(ParquetCompression compression)
    {
        var date = new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc);
        var instant = date.AddHours(12).AddMilliseconds(123);
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Id = 7, Amount = 12345.67m, Day = date, Instant = instant };
            await Task.CompletedTask;
        }
        var result = await ParquetExporter.WriteFileAsync(Source(), Destination,
            [
                new(new("Id"), ParquetValueKind.Int32) { IsNullable = false },
                new(new("Amount"), ParquetValueKind.Decimal) { DecimalPrecision = 12, DecimalScale = 2 },
                new(new("Day"), ParquetValueKind.Date),
                new(new("Instant"), ParquetValueKind.UtcTimestamp)
            ], new() { Compression = compression });
        Assert.Equal(1, result.Summary!.RowsWritten);
        using var input = File.OpenRead(Destination);
        using var reader = await ParquetReader.CreateAsync(input);
        var fields = reader.Schema.GetDataFields();
        Assert.False(fields[0].IsNullable);
        var amount = Assert.IsType<global::Parquet.Schema.DecimalDataField>(fields[1]);
        Assert.Equal(12, amount.Precision);
        Assert.Equal(2, amount.Scale);
        using var group = reader.OpenRowGroupReader(0);
        Assert.Equal(7, Assert.IsType<int>((await group.ReadColumnAsync(fields[0])).Data.GetValue(0)));
        Assert.Equal(12345.67m, Assert.IsType<decimal>((await group.ReadColumnAsync(fields[1])).Data.GetValue(0)));
        Assert.Equal(date.Ticks, Assert.IsType<DateTime>((await group.ReadColumnAsync(fields[2])).Data.GetValue(0)).Ticks);
        Assert.Equal(instant.Ticks, Assert.IsType<DateTime>((await group.ReadColumnAsync(fields[3])).Data.GetValue(0)).Ticks);
    }

    [Theory]
    [InlineData("scale")]
    [InlineData("precision")]
    [InlineData("null")]
    [InlineData("timestamp-kind")]
    [InlineData("timestamp-resolution")]
    [InlineData("date-time")]
    public async Task InvalidOutputConstraintsPreserveDestination(string reason)
    {
        File.WriteAllText(Destination, "original");
        var utc = new DateTime(2026, 12, 1, 0, 0, 0, DateTimeKind.Utc);
        object? value = reason switch
        {
            "scale" => 1.234m, "precision" => 1000m, "null" => null,
            "timestamp-kind" => DateTime.SpecifyKind(utc, DateTimeKind.Unspecified),
            "timestamp-resolution" => utc.AddTicks(1), _ => utc.AddHours(1)
        };
        var kind = reason switch
        {
            "scale" or "precision" => ParquetValueKind.Decimal,
            "null" => ParquetValueKind.String,
            "date-time" => ParquetValueKind.Date,
            _ => ParquetValueKind.UtcTimestamp
        };
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Value = value };
            await Task.CompletedTask;
        }
        await Assert.ThrowsAsync<InvalidDataException>(() => ParquetExporter.WriteFileAsync(Source(), Destination,
            [new(new("Value"), kind) { IsNullable = false, DecimalPrecision = 5, DecimalScale = 2 }]));
        Assert.Equal("original", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Theory]
    [InlineData(0, 0)]
    [InlineData(29, 2)]
    [InlineData(4, 5)]
    public async Task InvalidDecimalDefinitionFailsEvenOnEmptySource(int precision, int scale)
    {
        await Assert.ThrowsAsync<ArgumentException>(async () => await ParquetExporter.WriteFileAsync(Rows(0), Destination,
            [new(new("Id"), ParquetValueKind.Decimal) { DecimalPrecision = precision, DecimalScale = scale }]));
        Assert.False(File.Exists(Destination));
    }

    [Fact]
    public async Task SourceReplacementCannotViolateRequiredOutput()
    {
        var report = new SchemaValidationReport(SchemaValidationMode.ReplaceInvalidCell);
        await Assert.ThrowsAsync<InvalidDataException>(() => ParquetExporter.WriteFileAsync(Rows(), Destination,
            [new(new("Id") { Schema = new() { Minimum = 1 } }, ParquetValueKind.Int32) { IsNullable = false }],
            options: new() { ValidationReport = report }));
        Assert.Equal(1, report.InvalidCells);
        Assert.False(File.Exists(Destination));
    }

    [Fact]
    public async Task InvalidUnicodeValuePreservesDestinationWithoutExposingValue()
    {
        File.WriteAllText(Destination, "original");
        async IAsyncEnumerable<object> Source()
        {
            yield return new { Name = "valid" };
            await Task.Yield();
            yield return new { Name = "sensitive\uD800" };
        }
        var error = await Assert.ThrowsAsync<InvalidDataException>(() =>
            ParquetExporter.WriteFileAsync(Source(), Destination,
                [new(new("Name"), ParquetValueKind.String)], new() { RowGroupSize = 1 }));
        Assert.DoesNotContain("sensitive", error.Message);
        Assert.Equal("original", File.ReadAllText(Destination));
        Assert.Empty(Directory.GetDirectories(dir));
    }

    [Fact]
    public async Task InvalidUnicodeFieldNameFailsEvenForEmptySource()
    {
        await Assert.ThrowsAsync<ArgumentException>(async () => await ParquetExporter.WriteFileAsync(Rows(0),
            Destination, [new(new("Id", "bad\uD800"), ParquetValueKind.Int32)]));
        Assert.False(File.Exists(Destination));
    }

    public void Dispose() => Directory.Delete(dir, true);
}
