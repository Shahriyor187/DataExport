using System.Net;
using System.Text;

namespace DataExportPackage;

/// <summary>Standalone HTML report appearance. All user text is encoded, not interpreted as markup.</summary>
public sealed class HtmlReportOptions
{
    /// <summary>Visible report title and browser page title.</summary>
    public string Title { get; init; } = "Data report";
    /// <summary>Optional explanatory text below the title.</summary>
    public string? Subtitle { get; init; }
    /// <summary>Six-digit hexadecimal header color including the hash prefix.</summary>
    public string AccentColor { get; init; } = "#24466B";
    /// <summary>Whether to apply alternating background colors to data rows.</summary>
    public bool AlternatingRows { get; init; } = true;
    /// <summary>Maximum UTF-16 length of a single cell before encoding.</summary>
    public int MaxCellCharacters { get; init; } = 32767;
}

internal sealed class HtmlReportWriter(Stream output, HtmlReportOptions options, CancellationToken token)
{
    internal static void Validate(HtmlReportOptions options)
    {
        ArgumentNullException.ThrowIfNull(options.Title);
        ValidateText(options.Title);
        if (options.Subtitle is string subtitle) ValidateText(subtitle);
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
            "@media screen and (max-width:600px){th{overflow-wrap:normal}}" +
            "@media print{body{margin:0}.table-wrap{overflow:visible}thead{display:table-header-group}tr{break-inside:avoid}th{print-color-adjust:exact}}" +
            "</style></head><body><main><h1>" + title + "</h1>");
        if (options.Subtitle is string subtitle) await Write("<p>" + WebUtility.HtmlEncode(subtitle) + "</p>");
        await Write("<div class=\"table-wrap\"><table><thead><tr>");
        foreach (var header in headers) await Write("<th scope=\"col\">" + WebUtility.HtmlEncode(header) + "</th>");
        await Write("</tr></thead><tbody>");
    }

    private void CheckText(string text)
    {
        ValidateText(text);
        if (text.Length > options.MaxCellCharacters)
            throw new InvalidDataException("HTML cell exceeds character limit.");
    }

    // Reject malformed scalar sequences and HTML-parser-discarded control characters.
    private static void ValidateText(string text)
    {
        for (int i = 0; i < text.Length; i++)
        {
            char c = text[i];
            if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
            { i++; continue; }
            if (char.IsSurrogate(c) || (c < ' ' && c is not ('\t' or '\n' or '\r')) ||
                c is >= '\u007F' and <= '\u009F' || c is '\uFFFE' or '\uFFFF')
                throw new InvalidDataException("HTML report text contains an unsupported character.");
        }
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
