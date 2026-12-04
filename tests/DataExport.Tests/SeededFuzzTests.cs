using DataExportPackage;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Xunit;

namespace DataExport.Tests;

public sealed class SeededFuzzTests
{
    private sealed record Row(int Id, string? Text, bool Active);
    private static readonly string[] Tokens =
    [
        "a", "Z", " ", "  ", ",", ";", "\t", "\"", "\r", "\n", "\r\n",
        "<", ">", "&", "'", "=", "+", "-", "@", "\\", "é", "\u0301", "Ўзбекистон",
        "漢字", "😀", "\u00a0", "\u200d", "مرحبا"
    ];

    private static string Text(Random random)
    {
        var text = new StringBuilder();
        for (int n = random.Next(0, 24); n > 0; n--)
            text.Append(Tokens[random.Next(Tokens.Length)]);
        return text.ToString();
    }

    private static Row[] Fixture(int seed)
    {
        var random = new Random(seed);
        return Enumerable.Range(0, 512).Select(i =>
            new Row(i, i % 13 == 0 ? null : Text(random), random.Next(2) == 0)).ToArray();
    }

    private static async IAsyncEnumerable<Row> Source(IEnumerable<Row> rows)
    {
        foreach (var row in rows) yield return row;
        await Task.CompletedTask;
    }

    // Independent strict delimited parser: preserves quoted newlines, doubled quotes,
    // whitespace and empty fields. Does not use any exporter parsing or escaping code.
    private static List<string[]> ParseDelimited(string input, char delimiter)
    {
        var rows = new List<string[]>();
        var fields = new List<string>();
        var field = new StringBuilder();
        bool quoted = false, closed = false, started = false;
        for (int i = 0; i < input.Length; i++)
        {
            char c = input[i];
            if (quoted)
            {
                if (c == '"')
                {
                    if (i + 1 < input.Length && input[i + 1] == '"') { field.Append('"'); i++; }
                    else { quoted = false; closed = true; }
                }
                else field.Append(c);
                continue;
            }
            if (c == delimiter || c is '\r' or '\n')
            {
                fields.Add(field.ToString()); field.Clear(); closed = false; started = false;
                if (c != delimiter)
                {
                    if (c == '\r' && i + 1 < input.Length && input[i + 1] == '\n') i++;
                    rows.Add(fields.ToArray()); fields.Clear();
                }
                continue;
            }
            if (closed) throw new InvalidDataException("Characters after closing quote.");
            if (c == '"')
            {
                if (started) throw new InvalidDataException("Quote inside unquoted field.");
                quoted = true; started = true;
            }
            else { field.Append(c); started = true; }
        }
        if (quoted) throw new InvalidDataException("Unclosed quote.");
        if (started || closed || fields.Count != 0)
        {
            fields.Add(field.ToString());
            rows.Add(fields.ToArray());
        }
        return rows;
    }

    private static string Protected(string? text, bool enabled)
    {
        var value = text ?? "";
        if (!enabled) return value;
        var first = value.FirstOrDefault(c => !char.IsWhiteSpace(c));
        return first is '=' or '+' or '-' or '@' ? "'" + value : value;
    }

    [Theory]
    [InlineData(17)]
    [InlineData(813)]
    [InlineData(2026)]
    [InlineData(65537)]
    public async Task SeededDelimitedRoundTrips(int seed)
    {
        var rows = Fixture(seed);
        foreach (char delimiter in new[] { ',', ';', '\t', '|' })
        foreach (bool protect in new[] { false, true })
        {
            var options = new DataExportOptions
            {
                Columns = ["Id", "Text"], CsvDelimiter = delimiter, CsvProtectFormulas = protect
            };
            using var streamed = new MemoryStream();
            using var buffered = new MemoryStream();
            if (delimiter == '\t')
                await DataExporter.WriteTsvAsync(Source(rows), streamed, options);
            else await DataExporter.WriteCsvAsync(Source(rows), streamed, options);
            await DataExporter.FromObjects(rows).ExportAsync(buffered,
                delimiter == '\t' ? ExportFormat.Tsv : ExportFormat.Csv, options);
            foreach (var output in new[] { streamed, buffered })
            {
                var parsed = ParseDelimited(Encoding.UTF8.GetString(output.ToArray()), delimiter);
                Assert.Equal(rows.Length + 1, parsed.Count);
                Assert.Equal(new[] { "Id", "Text" }, parsed[0]);
                for (int i = 0; i < rows.Length; i++)
                {
                    Assert.True(parsed[i + 1].SequenceEqual(new[] { i.ToString(System.Globalization.CultureInfo.InvariantCulture), Protected(rows[i].Text, protect) }),
                        $"seed={seed}, delimiter={(int)delimiter}, protection={protect}, row={i}");
                }
                Assert.True(output.CanWrite);
            }
        }
    }

    [Theory]
    [InlineData(17)]
    [InlineData(813)]
    [InlineData(2026)]
    [InlineData(65537)]
    public async Task SeededStructuredRoundTrips(int seed)
    {
        var rows = Fixture(seed);
        var random = new Random(seed);
        int offset = random.Next(0, 40), take = random.Next(350, 470);
        var expected = rows.Skip(offset).Take(take).ToArray();
        var options = new DataExportOptions
        {
            RowOffset = offset, MaxRows = take, JsonNestDottedNames = true,
            ColumnMappings = [new("Id", "record.id"), new("Text", "record.text"), new("Active", "record.active")]
        };
        using var json = new MemoryStream();
        using var ndjson = new MemoryStream();
        using var xml = new MemoryStream();
        await DataExporter.WriteJsonAsync(Source(rows), json, options);
        await DataExporter.WriteNdjsonAsync(Source(rows), ndjson, options);
        await DataExporter.WriteXmlAsync(Source(rows), xml, options);
        using var document = JsonDocument.Parse(json.ToArray());
        Assert.Equal(expected.Length, document.RootElement.GetArrayLength());
        using var lines = new StringReader(Encoding.UTF8.GetString(ndjson.ToArray()));
        xml.Position = 0;
        var entries = XDocument.Load(xml, LoadOptions.PreserveWhitespace).Root!.Elements("entry").ToArray();
        Assert.Equal(expected.Length, entries.Length);
        for (int i = 0; i < expected.Length; i++)
        {
            var row = expected[i];
            using var line = JsonDocument.Parse(lines.ReadLine() ?? throw new InvalidDataException("Missing NDJSON row."));
            foreach (var element in new[] { document.RootElement[i], line.RootElement })
            {
                var value = element.GetProperty("record");
                Assert.Equal(row.Id, value.GetProperty("id").GetInt32());
                Assert.True(row.Text == value.GetProperty("text").GetString(), $"seed={seed}, row={row.Id}, JSON text");
                Assert.Equal(row.Active, value.GetProperty("active").GetBoolean());
            }
            Assert.Equal(row.Id.ToString(System.Globalization.CultureInfo.InvariantCulture), entries[i].Element("record.id")!.Value);
            Assert.True((row.Text ?? "") == entries[i].Element("record.text")!.Value, $"seed={seed}, row={row.Id}, XML text");
        }
        Assert.Null(lines.ReadLine());
        Assert.True(json.CanWrite && ndjson.CanWrite && xml.CanWrite);
    }

    [Fact]
    public async Task XmlOraclePreservesWhitespaceOnlyFieldsAndCarriageReturns()
    {
        string[] values = [" ", "\t", "\r", "\r\n", " \t\n ", "a\rb"];
        using var output = new MemoryStream();
        await DataExporter.WriteXmlAsync(Source(values.Select((value, i) => new Row(i, value, true))), output,
            new DataExportOptions { Columns = ["Text"] });
        output.Position = 0;
        var actual = XDocument.Load(output, LoadOptions.PreserveWhitespace).Root!
            .Elements("entry").Select(entry => entry.Element("Text")!.Value);
        Assert.Equal(values, actual);
    }

    [Theory]
    [InlineData(17)]
    [InlineData(813)]
    [InlineData(2026)]
    [InlineData(65537)]
    public async Task InvalidGeneratedPathsNeverReplaceDestination(int seed)
    {
        var random = new Random(seed);
        string dir = Directory.CreateTempSubdirectory().FullName;
        try
        {
            string path = Path.Combine(dir, "output.json");
            var original = Encoding.UTF8.GetBytes("previous");
            File.WriteAllBytes(path, original);
            for (int i = 0; i < 32; i++)
            {
                string prefix = "p" + random.Next(1_000_000);
                string[] names = (i % 4) switch
                {
                    0 => [prefix, prefix + ".child"],
                    1 => [prefix + ".child", prefix],
                    2 => [prefix + "..leaf", "valid"],
                    _ => [string.Join(".", Enumerable.Repeat(prefix, 17)), "valid"]
                };
                var options = new DataExportOptions
                {
                    JsonNestDottedNames = true,
                    ColumnMappings = [new("Id", names[0]), new("Text", names[1])]
                };
                await Assert.ThrowsAnyAsync<ArgumentException>(() => DataExporter.WriteJsonFileAsync(
                    Source(new[] { new Row(1, "test", true) }), path, options: options));
                Assert.Equal(original, File.ReadAllBytes(path));
                Assert.Empty(Directory.GetDirectories(dir));
            }
        }
        finally { Directory.Delete(dir, true); }
    }
}
