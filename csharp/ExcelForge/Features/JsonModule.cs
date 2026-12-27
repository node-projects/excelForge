// Corresponds to src/features/JsonModule.ts
using static ExcelForge.Conversions;
using System.Text.Json.Nodes;

namespace ExcelForge;

public record JsonExportOptions
{
    /* Use first row as property names (default: true) */
    public bool? Header { get; set; }
    /* Include empty cells as null (default: false) */
    public bool? IncludeEmpty { get; set; }
    /* Custom date format: 'iso' (default), 'epoch', 'serial' */
    public string DateFormat { get; set; }
    /* Range to export (e.g. "A1:D10"), or whole sheet if omitted */
    public string Range { get; set; }
}

public static partial class JsonModule
{
    /*
     * Export a worksheet as an array of JSON objects (header=true)
     * or array of arrays (header=false).
     */
    public static JsonArray WorksheetToJson(Worksheet ws, JsonExportOptions options = null)
    {
        options ??= new JsonExportOptions();
        var header = options.Header != false;
        var includeEmpty = options.IncludeEmpty ?? false;
        List<List<CellValue>> range = !string.IsNullOrEmpty(options.Range) ? ws.ReadRange(options.Range) : ReadAllAsArray(ws);
        if (range.Count == 0)
            return new JsonArray();
        if (header)
        {
            var headers = range.At(0).Select((v) => Str(v ?? "")).ToList();
            return new JsonArray(range.SliceRange(1).Select((row) =>
            {
                var obj = new JsonObject();
                for (int c = 0; c < headers.Count; c++)
                {
                    CellValue val = c < row.Count ? row.At(c) : null;
                    if (!includeEmpty && val == null)
                        continue;
                    obj[headers.At(c)] = ConvertValue(val, options);
                }

                return obj;
            }).ToArray());
        }
        else
        {
            return new JsonArray(range.Select(row => new JsonArray(row.Select(v => ConvertValue(v, options)).ToArray())).ToArray());
        }
    }

    /*
     * Export all sheets in a workbook as a JSON object keyed by sheet name.
     */
    public static Dictionary<string, JsonArray> WorkbookToJson(Workbook wb, JsonExportOptions options = null)
    {
        options ??= new JsonExportOptions();
        Dictionary<string, JsonArray> result = [];
        foreach (var ws in wb.GetSheets())
        {
            result[ws.Name] = WorksheetToJson(ws, options);
        }

        return result;
    }

    internal static JsonNode ConvertValue(CellValue value, JsonExportOptions options) => value switch
    {
        null => null,
        CellValue.Text text => text.Value,
        CellValue.Number number => double.IsFinite(number.Value) ? JsonValue.Create(number.Value) : null,
        CellValue.Boolean boolean => boolean.Value,
        CellValue.Error error => error.Value.Error,
        CellValue.Date date => options.DateFormat switch
        {
            "epoch" => Milliseconds(date.Value),
            "serial" => (Milliseconds(date.Value) - UtcMilliseconds(1899, 11, 30)) / 86400000d,
            _ => IsoDateString(date.Value)
        },
        _ => throw new ArgumentOutOfRangeException(nameof(value))
    };

    internal static List<List<CellValue>> ReadAllAsArray(Worksheet ws)
    {
        var cells = ws.ReadAllCells();
        if (cells.Count == 0)
            return new List<List<CellValue>>();
        var maxRow = 0;
        var maxCol = 0;
        foreach (var item1 in cells)
        {
            var row = item1.Row;
            var col = item1.Col;
            if (row > maxRow)
                maxRow = row;
            if (col > maxCol)
                maxCol = col;
        }

        List<List<CellValue>> grid = [];
        var cellMap = new Dictionary<int, Dictionary<int, CellValue>>();
        foreach (var item3 in cells)
        {
            var row = item3.Row;
            var col = item3.Col;
            var cell = item3.Cell;
            if (!cellMap.ContainsKey(row))
                cellMap[row] = new Dictionary<int, CellValue>();
            cellMap.GetValueOrDefault(row)[col] = cell.Value ?? null;
        }

        for (int r = 1; r <= maxRow; r++)
        {
            List<CellValue> row = [];
            var rm = cellMap.GetValueOrDefault(r);
            for (int c = 1; c <= maxCol; c++)
            {
                row.Add(rm?.GetValueOrDefault(c) ?? null);
            }

            grid.Add(row);
        }

        return grid;
    }
}
