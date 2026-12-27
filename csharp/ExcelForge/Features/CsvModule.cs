// Corresponds to src/features/CsvModule.ts
using static ExcelForge.Conversions;
using static ExcelForge.CsvModule;

namespace ExcelForge;

public record CsvOptions
{
    /* Field delimiter (default: ',') */
    public string Delimiter { get; set; }
    /* Row separator (default: '\r\n') */
    public string LineEnding { get; set; }
    /* Quote character (default: '"') */
    public string Quote { get; set; }
    /* Sheet name when reading CSV to Workbook (default: 'Sheet1') */
    public string SheetName { get; set; }
    /* Whether to include header row (default: true for write) */
    public bool? IncludeHeaders { get; set; }
}

public static partial class CsvModule
{
    /*
     * Write a worksheet to CSV string.
     */
    public static string WorksheetToCsv(Worksheet ws, CsvOptions options = null)
    {
        options ??= new CsvOptions();
        var delim = options.Delimiter ?? ",";
        var eol = options.LineEnding ?? "\r\n";
        var q = options.Quote ?? "\"";
        List<string> rows = [];
        var allCells = ws.ReadAllCells();
        var maxRow = 0;
        var maxCol = 0;
        foreach (var item1 in allCells)
        {
            var row = item1.Row;
            var col = item1.Col;
            if (row > maxRow)
                maxRow = row;
            if (col > maxCol)
                maxCol = col;
        }

        var cellMap = new Dictionary<string, CellValue>();
        foreach (var item3 in allCells)
        {
            var row = item3.Row;
            var col = item3.Col;
            var cell = item3.Cell;
            cellMap[$"{Str(row)},{Str(col)}"] = cell.Value ?? null;
        }

        for (int r = 1; r <= maxRow; r++)
        {
            List<string> fields = [];
            for (int c = 1; c <= maxCol; c++)
            {
                var v = cellMap.GetValueOrDefault($"{Str(r)},{Str(c)}");
                var s = FormatCsvValue(v);
                // Quote if contains delimiter, quote char, or newlines
                if (s.Contains(delim) || s.Contains(q) || s.Contains("\n") || s.Contains("\r"))
                {
                    fields.Add(q + s.ReplaceMatch(Rx(q.ReplaceMatch(Rx("[.*+?^${}()|[\\]\\\\]", "g"), "\\$&"), "g"), q + q) + q);
                }
                else
                {
                    fields.Add(s);
                }
            }

            rows.Add(fields.JoinText(delim));
        }

        return rows.JoinText(eol);
    }

    internal static string FormatCsvValue(CellValue v)
    {
        if (v == null)
            return "";
        if (v is CellValue.Error(var error))
            return error.Error;
        if (v is CellValue.Date(var date))
            return IsoDateString(date);
        return Str(v);
    }

    /*
     * Parse CSV string into a Workbook.
     */
    public static Workbook CsvToWorkbook(string csv, CsvOptions options = null)
    {
        options ??= new CsvOptions();
        var delim = options.Delimiter ?? ",";
        var q = options.Quote ?? "\"";
        var sheetName = options.SheetName ?? "Sheet1";
        var rows = ParseCsv(csv, delim, q);
        var wb = new Workbook();
        var ws = wb.AddSheet(sheetName);
        for (int r = 0; r < rows.Count; r++)
        {
            for (int c = 0; c < rows.At(r).Count; c++)
            {
                var raw = rows.At(r).At(c);
                if (raw == "")
                    continue;
                // Try number
                var num = ToNumber(raw);
                if (!double.IsNaN(num) && raw.Trim() != "")
                {
                    ws.SetValue(r + 1, c + 1, num);
                }
                else if (raw.ToLowerInvariant() == "true")
                {
                    ws.SetValue(r + 1, c + 1, true);
                }
                else if (raw.ToLowerInvariant() == "false")
                {
                    ws.SetValue(r + 1, c + 1, false);
                }
                else
                {
                    ws.SetValue(r + 1, c + 1, raw);
                }
            }
        }

        return wb;
    }

    /*
     * Parse CSV string into 2D string array following RFC 4180.
     */
    internal static List<List<string>> ParseCsv(string csv, string delim, string quote)
    {
        List<List<string>> rows = [];
        List<string> row = [];
        var field = "";
        var inQuotes = false;
        var i = 0;
        var len = csv.Length;
        while (i < len)
        {
            var ch = csv.CharAt(i);
            if (inQuotes)
            {
                if (ch == quote)
                {
                    if (i + 1 < len && csv.CharAt(i + 1) == quote)
                    {
                        field += quote;
                        i += 2;
                    }
                    else
                    {
                        inQuotes = false;
                        i++;
                    }
                }
                else
                {
                    field += ch;
                    i++;
                }
            }
            else
            {
                if (ch == quote)
                {
                    inQuotes = true;
                    i++;
                }
                else if (ch == delim)
                {
                    row.Add(field);
                    field = "";
                    i++;
                }
                else if (ch == "\r")
                {
                    row.Add(field);
                    field = "";
                    rows.Add(row);
                    row = new List<string>();
                    i++;
                    if (i < len && csv.CharAt(i) == "\n")
                        i++;
                }
                else if (ch == "\n")
                {
                    row.Add(field);
                    field = "";
                    rows.Add(row);
                    row = new List<string>();
                    i++;
                }
                else
                {
                    field += ch;
                    i++;
                }
            }
        }

        // Last field
        if ((!string.IsNullOrEmpty(field)) || row.Count != 0)
        {
            row.Add(field);
            rows.Add(row);
        }

        return rows;
    }
}
