using System.Net;
using System.Text;

namespace DataExportPackage;

/// <summary>Standalone HTML report appearance. All user text is encoded, not interpreted as markup.</summary>
public sealed class HtmlReportOptions
{
    public string Title { get; init; } = "Data report";
    public string? Subtitle { get; init; }
    public string AccentColor { get; init; } = "#24466B";
    public bool AlternatingRows { get; init; } = true;
    public int MaxCellCharacters { get; init; } = 32767;
}

internal sealed class HtmlReportWriter(Stream output, HtmlReportOptions options, CancellationToken token)
{
    internal static void Validate(HtmlReportOptions options)
    {
        ArgumentNullException.ThrowIfNull(options.Title);
        if (options.Title.Length > 512 || options.Subtitle?.Length > 512 ||
            options.MaxCellCharacters is < 1 or > 1_000_000 ||
            options.AccentColor is not { Length: 7 } || options.AccentColor[0] != '#' ||
            !options.AccentColor.Skip(1).All(Uri.IsHexDigit))
            throw new ArgumentException("Invalid HTML report options.");
    }

    private async Task Write(string value)
    {
        token.ThrowIfCancellationRequested();
        await output.WriteAsync(Encoding.UTF8.GetBytes(value), token).ConfigureAwait(false);
    }

    internal async Task Start(IReadOnlyList<string> headers)
    {
        Validate(options);
        if (headers.Count is < 1 or > 16_384) throw new ArgumentException("Invalid HTML table width.");
        foreach (var header in headers) CheckText(header);
        string title = WebUtility.HtmlEncode(options.Title);
        await Write("<!doctype html><html lang=\"en\"><head><meta charset=\"utf-8\">" +
            "<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">" +
            "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none'; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'\">" +
            "<title>" + title + "</title><style>" +
            "body{font:14px system-ui,sans-serif;color:#172033;margin:24px}h1{font-size:24px;margin-bottom:8px}" +
            ".table-wrap{overflow-x:auto}table{width:100%;border-collapse:collapse}" +
            "th,td{padding:8px 12px;text-align:left;border:1px solid #d5dce5;white-space:pre-wrap;overflow-wrap:anywhere}" +
            "th{background:" + options.AccentColor + ";color:white}" +
            (options.AlternatingRows ? "tbody tr:nth-child(even){background:#f1f5f9}" : "") +
            "@media print{body{margin:0}.table-wrap{overflow:visible}thead{display:table-header-group}tr{break-inside:avoid}th{print-color-adjust:exact}}" +
            "</style></head><body><main><h1>" + title + "</h1>");
        if (options.Subtitle is string subtitle) await Write("<p>" + WebUtility.HtmlEncode(subtitle) + "</p>");
        await Write("<div class=\"table-wrap\"><table><thead><tr>");
        foreach (var header in headers) await Write("<th scope=\"col\">" + WebUtility.HtmlEncode(header) + "</th>");
        await Write("</tr></thead><tbody>");
    }

    private void CheckText(string text)
    {
        if (text.Length > options.MaxCellCharacters)
            throw new InvalidDataException("HTML cell exceeds character limit.");
    }

    internal async Task Row(IEnumerable<string> values)
    {
        await Write("<tr>");
        foreach (var value in values)
        {
            CheckText(value);
            await Write("<td>" + WebUtility.HtmlEncode(value) + "</td>");
        }
        await Write("</tr>");
    }

    internal async Task Finish()
    {
        await Write("</tbody></table></div></main></body></html>");
        await output.FlushAsync(token).ConfigureAwait(false);
    }
}
