// Corresponds to src/test/html_extended.ts
using static ExcelForge.Conversions;
using static ExcelForge.HtmlExtended;

namespace ExcelForge;

internal static partial class HtmlExtended
{
    internal static void Check(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException($"HTML extended export: {Str(message)}");
    }

    public static async Task Run()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Warnings");
        ws.WriteRow(1, 1, new List<CellValue> { "Time", "Type", "Message" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "00:07:01", "Warning", "First" }, new List<CellValue> { "00:08:02", "Error", "Second" }, new List<CellValue> { "00:09:03", "Info", "Third" } });
        ws.SetStyle(2, 1, Builders.Style().NumFmt("[$-F400]h:mm:ss\\ AM/PM").Build());
        ws.SetStyle(1000, 1, Builders.Style().Bg("FFFFFFFF").Build());
        ws.SetStyle(1, 50, Builders.Style().Bg("FFFFFFFF").Build());
        ws.AddTable(new Table { Name = "WarningsTable", Ref = "A1:C1000", Style = "TableStyleMedium2", ShowRowStripes = true, Columns = new List<TableColumn> { new TableColumn { Name = "Time" }, new TableColumn { Name = "Type" }, new TableColumn { Name = "Message" } } });
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "A2:C1000", Type = "expression", Formula = "$B2=\"Warning\"", Priority = 1, Style = Builders.Style().Bg("FFFFD966").Build() });
        var html = HtmlModule.WorkbookToHtml(wb, new WorkbookHtmlExportOptions { Title = "Interactive HTML test", IncludeTabs = true, Mode = "interactive" });
        Check(html.Contains("class=\"xl-filter-button\""), "missing filter buttons");
        Check(html.Contains(".xl-filter-menu"), "missing filter menu styles");
        Check(html.Contains("Filter values"), "missing interactive filter script");
        Check(html.Contains("tr.xl-sticky-header { position: sticky"), "sticky positioning is not applied to the header row");
        Check(!html.Contains("tr.xl-sticky-header td { position: sticky"), "sticky positioning still displaces individual header cells");
        Check(!html.Contains("--xl-sticky-top: 40px"), "sticky header is offset over the first data row");
        Check(html.Contains("white-space: nowrap !important"), "filter headers can wrap");
        Check(html.Contains(".xl-filter-button { position: absolute"), "filter buttons are not anchored within header cells");
        Check(!html.Contains(".xl-filter-button { float: right"), "filter buttons can still fall onto a second line");
        Check(html.Contains("background-color:#4472C4"), "missing Excel table header style");
        Check(html.Contains("background-color:#FFD966"), "missing expression conditional formatting");
        Check(html.Contains(">00:07:01</td>"), "time text was reformatted incorrectly");
        Check((html.MatchGroups(Rx("data-xl-row=", "g")) ?? []).Length == 4, "trailing formatted rows were not trimmed");
        Check(!html.Contains("data-xl-row=\"1000\""), "pre-sized empty table tail was exported");
        Check(!html.Contains("data-xl-col=\"50\""), "trailing formatted columns were not trimmed");
        var rotationWb = new Workbook();
        var rotationWs = rotationWb.AddSheet("Rotation");
        rotationWs.SetCell(1, 1, new Cell { Value = "Vertical label", Style = Builders.Style().Bg("FF95AEC2").Align("center", "center").Rotate(90).Build() });
        rotationWs.SetCell(2, 1, new Cell { Value = "Sized row" });
        rotationWs.SetRow(2, new RowDef { Height = 30 });
        var rotationHtml = HtmlModule.WorkbookToHtml(rotationWb, new WorkbookHtmlExportOptions { IncludeTabs = false, IncludeStyles = true });
        var rotatedCellTag = rotationHtml.MatchGroups(Rx("<td[^>]*data-cell=\"A1\"[^>]*>", ""))?.At(0) ?? "";
        Check(rotatedCellTag.Contains("background-color:#95AEC2"), "rotated cell lost its background fill");
        Check(!rotatedCellTag.Contains("transform:"), "rotation is still applied to the table cell");
        Check(rotationHtml.Contains("class=\"xl-cell-content xl-text-rotation-90\""), "rotated text content wrapper is missing");
        Check(rotationHtml.Contains("writing-mode:vertical-rl"), "90-degree text does not participate in row auto-height");
        Check(rotationHtml.Contains("data-xl-row=\"2\" style=\"height:40px\""), "Excel row height points were not converted to CSS pixels");
        var basicRotationHtml = HtmlModule.WorkbookToHtml(rotationWb, new WorkbookHtmlExportOptions { IncludeTabs = false, Mode = "basic" });
        Check(!basicRotationHtml.Contains("xl-text-rotation-90"), "basic mode unexpectedly rendered cell rotation styling");
        var formulaWb = new Workbook();
        var formulaSource = formulaWb.AddSheet("Inputs - Outputs");
        formulaSource.SetValue(5, 1, "Input");
        formulaSource.SetValue(5, 2, "Description");
        var formulaTarget = formulaWb.AddSheet("Outputs - Inputs");
        formulaTarget.SetCell(1, 5, new Cell { Formula = "='Inputs - Outputs'!A5", Style = Builders.Style().Bg("FFEEC18F").Align("center", "center").Rotate(90).Build() });
        formulaTarget.SetCell(2, 5, new Cell { Formula = "='Inputs - Outputs'!B5", Style = Builders.Style().Bg("FFEEC18F").Align("center", "center").Rotate(90).Build() });
        var evaluatedHtml = HtmlModule.WorkbookToHtml(formulaWb, new WorkbookHtmlExportOptions { IncludeTabs = true, IncludeStyles = true, EvaluateFormulas = true });
        Check(Equals(formulaTarget.GetCell(1, 5).Value, (CellValue)"Input"), "leading-equals cross-sheet formula was not evaluated");
        Check(Equals(formulaTarget.GetCell(2, 5).Value, (CellValue)"Description"), "quoted sheet reference was not evaluated");
        Check(evaluatedHtml.Contains(">Input</span>"), "evaluated formula text is missing from HTML");
        Check(evaluatedHtml.Contains(">Description</span>"), "second evaluated formula text is missing from HTML");
        Log("Extended HTML export checks passed.");
    }
}
