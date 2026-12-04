using System.Data;
using DataExportPackage;
using Xunit;

namespace DataExport.Tests;

public sealed class SchemaTests
{
    [Theory]
    [InlineData(ExportFormat.Json)]
    [InlineData(ExportFormat.Xml)]
    [InlineData(ExportFormat.Csv)]
    [InlineData(ExportFormat.Tsv)]
    [InlineData(ExportFormat.Excel)]
    public async Task ValidationPrecedesConverter(ExportFormat format)
    {
        using var output = new MemoryStream();
        var exporter = DataExporter.FromObjects(new[] { new { Score = -1 } });
        int calls = 0;
        var options = new DataExportOptions
        {
            ColumnMappings = [new("Score") { Schema = new() { Minimum = 0 }, ValueConverter = _ => { calls++; return 1; } }]
        };
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => exporter.ExportAsync(output, format, options));
        Assert.Equal(SchemaErrorCode.NumericRange, error.Code);
        Assert.Equal(1, error.RowNumber);
        Assert.Equal("Score", error.Column);
        Assert.Equal(0, calls);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task MissingAndNullAreDistinct(bool present)
    {
        var row = new Dictionary<string, object>();
        if (present) row["Name"] = null!;
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() =>
            DataExporter.FromObjects(new[] { row }).ExportAsync(output, ExportFormat.Json,
                new DataExportOptions { ColumnMappings = [new("Name") { Schema = new() { Required = true, AllowNull = false } }] }));
        Assert.Equal(present ? SchemaErrorCode.NullNotAllowed : SchemaErrorCode.MissingField, error.Code);
    }

    [Fact]
    public async Task NativeTypeIsNotParsed()
    {
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() =>
            DataExporter.FromObjects(new[] { new { Score = "1450" } }).ExportAsync(output, ExportFormat.Json,
                new DataExportOptions { ColumnMappings = [new("Score") { Schema = new() { ExpectedType = typeof(int) } }] }));
        Assert.Equal(SchemaErrorCode.TypeMismatch, error.Code);
    }

    [Fact]
    public async Task InvalidRuleFailsOnEmptyInput()
    {
        using var output = new MemoryStream();
        await Assert.ThrowsAsync<ArgumentException>(() => DataExporter.FromObjects(Array.Empty<object>()).ExportAsync(output, ExportFormat.Json,
            new DataExportOptions { ColumnMappings = [new("Score") { Schema = new() { Minimum = 10, Maximum = 1 } }] }));
        Assert.Equal(0, output.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task StreamingReportsOriginalSourceRow(bool excel)
    {
        async IAsyncEnumerable<object> Rows()
        {
            await Task.Yield();
            yield return new { Score = 0 };
            yield return new { Score = 5 };
        }
        var mapping = new ExportColumnMapping("Score") { Schema = new() { Maximum = 4 } };
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => excel
            ? DataExporter.WriteExcelStreamingAsync(Rows(), output, new StreamingExcelOptions { RowOffset = 1, ColumnMappings = [mapping] })
            : DataExporter.WriteCsvAsync(Rows(), output, new DataExportOptions { RowOffset = 1, ColumnMappings = [mapping] }));
        Assert.Equal(2, error.RowNumber);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task RequiredDatabaseFieldCheckedEvenWithoutRows(bool excel)
    {
        using var table = new DataTable();
        table.Columns.Add("Other");
        using var reader = table.CreateDataReader();
        using var output = new MemoryStream();
        var mapping = new ExportColumnMapping("Missing") { Schema = new() { Required = true } };
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() => excel
            ? DataExporter.WriteExcelStreamingAsync(reader, output, new StreamingExcelOptions { ColumnMappings = [mapping] })
            : DataExporter.WriteCsvAsync(reader, output, new DataExportOptions { ColumnMappings = [mapping] }));
        Assert.Equal(SchemaErrorCode.MissingField, error.Code);
        Assert.Equal(0, error.RowNumber);
        Assert.Equal(0, output.Length);
        Assert.False(reader.IsClosed);
    }

    [Fact]
    public async Task CustomRuleAndLengthDoNotExposeRawValue()
    {
        using var output = new MemoryStream();
        var error = await Assert.ThrowsAsync<SchemaValidationException>(() =>
            DataExporter.FromObjects(new[] { new { Secret = "private-token" } }).ExportAsync(output, ExportFormat.Json,
                new DataExportOptions { ColumnMappings = [new("Secret") { Schema = new() { MaxLength = 50, Predicate = _ => false } }] }));
        Assert.Equal(SchemaErrorCode.CustomRule, error.Code);
        Assert.DoesNotContain("private-token", error.Message);
    }

    [Fact]
    public async Task SchemaFailurePreservesExistingFile()
    {
        var dir = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path = Path.Combine(dir, "output.csv");
            File.WriteAllText(path, "original");
            await Assert.ThrowsAsync<SchemaValidationException>(() =>
                DataExporter.FromObjects(new[] { new { Name = "long" } }).ExportFileAsync(path, ExportFormat.Csv,
                    new DataExportOptions { ColumnMappings = [new("Name") { Schema = new() { MaxLength = 1 } }] }));
            Assert.Equal("original", File.ReadAllText(path));
            Assert.Empty(Directory.GetDirectories(dir));
        }
        finally { Directory.Delete(dir, recursive: true); }
    }
}
