// Corresponds to src/features/TableBuilder.ts
using static ExcelForge.Conversions;
using static ExcelForge.TableBuilder;

namespace ExcelForge;

public static partial class TableBuilder
{
    public static string BuildTableXml(Table table, int tableId)
    {
        var parts1 = Helpers.ParseRange(table.Ref);
        var startRow = parts1.StartRow;
        var startCol = parts1.StartCol;
        var endRow = parts1.EndRow;
        var endCol = parts1.EndCol;
        var displayName = table.DisplayName ?? table.Name;
        var colsXml = table.Columns.Select((col, i) =>
        {
            var colIdx = startCol + i;
            var id = i + 1;
            var totFn = col.TotalsRowFunction ?? "none";
            string totAttrs = table.TotalsRow == true ? $" totalsRowFunction=\"{Str(totFn)}\"{Str(totFn != "none" && (!string.IsNullOrEmpty(col.TotalsRowFormula)) ? $" totalsRowFormula=\"{Helpers.EscapeXml(col.TotalsRowFormula)}\"" : "")}" : "";
            string totLabel = table.TotalsRow == true && (!string.IsNullOrEmpty(col.TotalsRowLabel)) ? $" totalsRowLabel=\"{Helpers.EscapeXml(col.TotalsRowLabel)}\"" : "";
            return $"<tableColumn id=\"{Str(id)}\" name=\"{Helpers.EscapeXml(col.Name)}\"{Str(totAttrs)}{Str(totLabel)}/>";
        }).JoinText("");
        var styleAttrs = new List<string>
        {
            $"name=\"{Helpers.EscapeXml(table.Style ?? "TableStyleMedium2")}\"",
            table.ShowFirstColumn == true ? "showFirstColumn=\"1\"" : "",
            table.ShowLastColumn == true ? "showLastColumn=\"1\"" : "",
            table.ShowRowStripes != false ? "showRowStripes=\"1\"" : "",
            table.ShowColumnStripes == true ? "showColumnStripes=\"1\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        int totalsRow = table.TotalsRow == true ? 1 : 0;
        // autoFilter must exclude the totals row
        var startColLetter = Helpers.ColIndexToLetter(startCol);
        var endColLetter = Helpers.ColIndexToLetter(endCol);
        var autoFilterRef = $"{Str(startColLetter)}{Str(startRow)}:{Str(endColLetter)}{Str(endRow - totalsRow)}";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"\n  id=\"{Str(tableId)}\" name=\"{Helpers.EscapeXml(table.Name)}\" displayName=\"{Helpers.EscapeXml(displayName)}\"\n  ref=\"{Str(table.Ref)}\" totalsRowCount=\"{Str(totalsRow)}\">\n  <autoFilter ref=\"{Str(autoFilterRef)}\"/>\n  <tableColumns count=\"{Str(table.Columns.Count)}\">{Str(colsXml)}</tableColumns>\n  <tableStyleInfo {Str(styleAttrs)}/>\n</table>";
    }
}
