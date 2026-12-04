using DataExportPackage;
using System.Runtime.CompilerServices;
using System.Text;

if (args.Length != 1 || args[0] is not ("native" or "trimmed"))
    throw new ArgumentException("Expected native or trimmed execution mode.");
if ((args[0] == "native") == RuntimeFeature.IsDynamicCodeSupported)
    throw new InvalidOperationException("Unexpected runtime mode.");

var map = Customer.GeneratedExportMap;
if (!map.Columns.SequenceEqual(new[] { "Id", "Name" }))
    throw new InvalidDataException("Generated schema mismatch.");
using var output = new MemoryStream();
await DataExporter.WriteCsvAsync(map.ProjectAsync(Rows()), output,
    new DataExportOptions { Columns = map.Columns });
string csv = Encoding.UTF8.GetString(output.ToArray()).Replace("\r\n", "\n");
if (csv != "Id,Name\n7,\"A,B\"\n8,\n")
    throw new InvalidDataException("CSV output mismatch: " + csv);
if (!output.CanWrite) throw new InvalidOperationException("Output stream was closed.");
Console.WriteLine("PASS: " + args[0] + " generated mapping and streaming CSV");

static async IAsyncEnumerable<Customer> Rows()
{
    yield return new Customer(7, "A,B");
    await Task.Yield();
    yield return new Customer(8, null);
}

[GenerateExportMap]
internal partial record Customer(
    [property: ExportMapField(Order = 0)] int Id,
    [property: ExportMapField(Order = 1)] string? Name)
{
    public string Secret => throw new InvalidOperationException("Unmarked property accessed.");
}
