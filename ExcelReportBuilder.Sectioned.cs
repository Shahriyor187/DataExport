using ClosedXML.Excel;

namespace DataExportPackage;

/// <summary>Built-in numeric summaries over the data rows of a single report section.</summary>
public enum ExcelReportAggregate
{
    /// <summary>Sum of numeric cells.</summary>
    Sum,
    /// <summary>Arithmetic mean of numeric cells.</summary>
    Average,
    /// <summary>Count of numeric cells.</summary>
    Count,
    /// <summary>Smallest numeric value.</summary>
    Minimum,
    /// <summary>Largest numeric value.</summary>
    Maximum
}

/// <summary>One summary formula, using a one-based section column number.</summary>
public sealed record ExcelReportSummary(int ColumnNumber, ExcelReportAggregate Aggregate);

/// <summary>One independently headed table in a sectioned worksheet.</summary>
public sealed class ExcelReportSection<T>
{
    /// <summary>Display title of this section or report.</summary>
    public required string Title { get; init; }
    /// <summary>Source records for this section.</summary>
    public required IEnumerable<T> Records { get; init; }
    /// <summary>Ordered display columns for this section.</summary>
    public required IReadOnlyList<ExcelReportColumn> Columns { get; init; }
    /// <summary>Optional summary formulas for the section.</summary>
    public IReadOnlyList<ExcelReportSummary> Summaries { get; init; } = [];
    /// <summary>One-based columns receiving a red-font conditional rule for negative numbers.</summary>
    public IReadOnlyList<int> HighlightNegativeColumns { get; init; } = [];
}

/// <summary>Workbook-independent layout for a sectioned report sheet.</summary>
public sealed class ExcelReportLayoutOptions
{
    /// <summary>Display title of this section or report.</summary>
    public string? Title { get; init; }
    /// <summary>Optional report subtitle.</summary>
    public string? Subtitle { get; init; }
    /// <summary>Hexadecimal color for heading accents.</summary>
    public string AccentColor { get; init; } = "#24466B";
    /// <summary>Hexadecimal fill color for alternating data rows.</summary>
    public string StripeColor { get; init; } = "#F1F5F9";
    /// <summary>Hexadecimal fill color for summary cells.</summary>
    public string SummaryColor { get; init; } = "#E1EDF8";
    /// <summary>Apply alternating fills to data rows.</summary>
    public bool AlternatingRowColors { get; init; } = true;
    /// <summary>Freeze the first section header.</summary>
    public bool FreezeFirstHeader { get; init; } = true;
    /// <summary>Number of empty rows separating adjacent sections.</summary>
    public int BlankRowsBetweenSections { get; init; } = 2;
    /// <summary>Maximum number of sections permitted.</summary>
    public int MaxSections { get; init; } = 100;
    /// <summary>Maximum total number of data rows.</summary>
    public long MaxDataRows { get; init; } = 100_000;
    /// <summary>Maximum total number of cells in the report layout.</summary>
    public long MaxLayoutCells { get; init; } = 1_000_000;
}

public sealed partial class ExcelReportBuilder
{
    /// <summary>Creates a sectioned worksheet with explicit columns, headings, summaries and formatting.
    /// The newly added sheet is removed if construction fails. Existing sheets remain unchanged.</summary>
    public ExcelReportBuilder AddSectionedSheet<T>(string sheetName, IReadOnlyList<ExcelReportSection<T>> sections,
        ExcelReportLayoutOptions? options = null, CancellationToken cancellationToken = default)
    {
        ThrowIfDisposed();
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(sections);
        cancellationToken.ThrowIfCancellationRequested();
        options ??= new ExcelReportLayoutOptions();
        if (options.MaxSections is < 1 or > 1000 || sections.Count == 0 || sections.Count > options.MaxSections ||
            options.MaxDataRows < 0 || options.MaxLayoutCells <= 0 ||
            options.BlankRowsBetweenSections is < 0 or > 100)
            throw new ArgumentException("Invalid report layout limits.", nameof(options));

        var accent = ParseColor(options.AccentColor);
        var stripe = ParseColor(options.StripeColor);
        var summaryColor = ParseColor(options.SummaryColor);
        ValidateReportText(options.Title);
        ValidateReportText(options.Subtitle);
        // Snapshot all definitions before creating a sheet or enumerating any source.
        var plans = sections.Select(section =>
        {
            cancellationToken.ThrowIfCancellationRequested();
            ArgumentNullException.ThrowIfNull(section);
            ArgumentException.ThrowIfNullOrWhiteSpace(section.Title);
            ValidateReportText(section.Title);
            ArgumentNullException.ThrowIfNull(section.Records);
            ArgumentNullException.ThrowIfNull(section.Columns);
            ArgumentNullException.ThrowIfNull(section.Summaries);
            ArgumentNullException.ThrowIfNull(section.HighlightNegativeColumns);
            var columns = section.Columns.ToArray();
            if (columns.Length is < 1 or > 16_384)
                throw new ArgumentException("Invalid section width.");
            var paths = new HashSet<string>(StringComparer.Ordinal);
            foreach (var col in columns)
            {
                ArgumentNullException.ThrowIfNull(col);
                ArgumentException.ThrowIfNullOrWhiteSpace(col.PropertyPath);
                ArgumentException.ThrowIfNullOrWhiteSpace(col.Header);
                ValidateReportText(col.Header);
                NestedSourcePath.Validate(col.PropertyPath);
                if (!paths.Add(col.PropertyPath) || col.Width is double w && (!double.IsFinite(w) || w <= 0 || w > 255))
                    throw new ArgumentException("Invalid or duplicate report column.");
            }
            var summaries = section.Summaries.ToArray();
            if (summaries.Any(s => s is null || s.ColumnNumber < 2 || s.ColumnNumber > columns.Length ||
                !Enum.IsDefined(s.Aggregate)) || summaries.Select(s => s.ColumnNumber).Distinct().Count() != summaries.Length)
                throw new ArgumentException("Invalid summary column; column one is reserved for the label.");
            var negatives = section.HighlightNegativeColumns.Distinct().ToArray();
            if (negatives.Any(c => c < 1 || c > columns.Length))
                throw new ArgumentException("Invalid conditional formatting column.");
            return (section.Title, section.Records, Columns: columns, Summaries: summaries, Negatives: negatives);
        }).ToArray();
        int width = plans.Max(p => p.Columns.Length);
        // Width is a worksheet-wide property. Conflicting explicit widths use the largest requested width.
        var widths = new double?[width];
        foreach (var plan in plans)
            for (int c = 0; c < plan.Columns.Length; c++)
                if (plan.Columns[c].Width is double w) widths[c] = Math.Max(widths[c] ?? 0, w);

        var sheet = _workbook.Worksheets.Add(sheetName);
        try
        {
            long cells = 0, dataRows = 0;
            int row = 1;
            int Reserve(int columns)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (row > 1_048_576 || columns > options.MaxLayoutCells - cells)
                    throw new IOException("Report layout exceeds configured cell or worksheet row limit.");
                cells += columns;
                return row++;
            }

            void Heading(string text, int columns, bool large, bool subtitle = false)
            {
                int r = Reserve(columns);
                var range = sheet.Range(r, 1, r, columns);
                if (columns > 1) range.Merge();
                sheet.Cell(r, 1).Value = text;
                range.Style.Font.Bold = !subtitle;
                range.Style.Font.FontSize = large ? 18 : 11;
                if (!subtitle)
                {
                    range.Style.Fill.BackgroundColor = accent;
                    range.Style.Font.FontColor = XLColor.White;
                }
                sheet.Row(r).Height = large ? 30 : 21;
            }

            if (!string.IsNullOrEmpty(options.Title)) Heading(options.Title, width, true);
            if (!string.IsNullOrEmpty(options.Subtitle)) Heading(options.Subtitle, width, false, true);
            int firstHeader = 0;
            for (int sectionIndex = 0; sectionIndex < plans.Length; sectionIndex++)
            {
                var plan = plans[sectionIndex];
                int n = plan.Columns.Length;
                if (sectionIndex > 0)
                    for (int gap = 0; gap < options.BlankRowsBetweenSections; gap++) Reserve(width);
                Heading(plan.Title, n, false);
                int header = Reserve(n);
                if (firstHeader == 0) firstHeader = header;
                for (int c = 0; c < n; c++) sheet.Cell(header, c + 1).Value = plan.Columns[c].Header;
                var heading = sheet.Range(header, 1, header, n);
                heading.Style.Font.Bold = true;
                heading.Style.Fill.BackgroundColor = summaryColor;
                int firstData = row;
                long sectionRows = 0;
                foreach (var record in plan.Records)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (dataRows >= options.MaxDataRows) throw new IOException("Report data row limit exceeded.");
                    int r = Reserve(n);
                    var source = ToDictionary(record);
                    for (int c = 0; c < n; c++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var column = plan.Columns[c];
                        var cell = sheet.Cell(r, c + 1);
                        if (NestedSourcePath.TryRead(source, column.PropertyPath, out var value)) WriteTypedCell(cell, value);
                        if (column.NumberFormat is not null) cell.Style.NumberFormat.Format = column.NumberFormat;
                    }
                    if (options.AlternatingRowColors && sectionRows % 2 == 1)
                        sheet.Range(r, 1, r, n).Style.Fill.BackgroundColor = stripe;
                    sectionRows++;
                    dataRows++;
                }
                int lastData = row - 1;
                if (sectionRows != 0)
                    foreach (int c in plan.Negatives)
                        sheet.Range(firstData, c, lastData, c).AddConditionalFormat().WhenLessThan(0).Font.SetFontColor(XLColor.DarkRed);
                if (plan.Summaries.Length != 0)
                {
                    int r = Reserve(n);
                    sheet.Cell(r, 1).Value = "Summary";
                    foreach (var spec in plan.Summaries)
                    {
                        var cell = sheet.Cell(r, spec.ColumnNumber);
                        string function = spec.Aggregate switch
                        {
                            ExcelReportAggregate.Sum => "SUM",
                            ExcelReportAggregate.Average => "AVERAGE",
                            ExcelReportAggregate.Count => "COUNT",
                            ExcelReportAggregate.Minimum => "MIN",
                            ExcelReportAggregate.Maximum => "MAX",
                            _ => throw new InvalidOperationException()
                        };
                        if (sectionRows != 0)
                        {
                            string letter = XLHelper.GetColumnLetterFromNumber(spec.ColumnNumber);
                            string range = $"{letter}{firstData}:{letter}{lastData}";
                            cell.FormulaA1 = spec.Aggregate is ExcelReportAggregate.Average or ExcelReportAggregate.Minimum or ExcelReportAggregate.Maximum
                                ? $"IF(COUNT({range})=0,\"\",{function}({range}))" : $"{function}({range})";
                        }
                        else if (spec.Aggregate is ExcelReportAggregate.Sum or ExcelReportAggregate.Count) cell.Value = 0;
                        if (spec.Aggregate != ExcelReportAggregate.Count && plan.Columns[spec.ColumnNumber - 1].NumberFormat is string fmt)
                            cell.Style.NumberFormat.Format = fmt;
                    }
                    var summary = sheet.Range(r, 1, r, n);
                    summary.Style.Font.Bold = true;
                    summary.Style.Fill.BackgroundColor = summaryColor;
                }
            }
            for (int c = 0; c < width; c++)
                sheet.Column(c + 1).Width = widths[c] ?? 18;
            if (options.FreezeFirstHeader) sheet.SheetView.FreezeRows(firstHeader);
            cancellationToken.ThrowIfCancellationRequested();
            return this;
        }
        catch
        {
            sheet.Delete();
            throw;
        }
    }

    private static XLColor ParseColor(string color)
    {
        if (color is null || color.Length != 7 || color[0] != '#' || !color.Skip(1).All(Uri.IsHexDigit))
            throw new ArgumentException("Report colors must be #RRGGBB.");
        return XLColor.FromHtml(color);
    }

    private static void ValidateReportText(string? value)
    {
        if (value?.Length > 32_767) throw new ArgumentException("Report text exceeds the Excel cell length limit.");
    }
}
