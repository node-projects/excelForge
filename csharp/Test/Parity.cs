using ExcelForge;
using static ExcelForge.Builders;

internal static class Parity
{
    internal static async Task Run()
    {
        const string dir = "output/parity/";
        var timestamp = new DateTime(2024, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        var wb = new Workbook
        {
            OutputTimestamp = timestamp
        };
        wb.Properties.Title = "Umsatz & Kosten";
        var ws = wb.AddSheet("Sales");
        ws.WriteArray(1, 1, [["Produkt", "Preis"], [" ÄÖÜ & <🍏> ", 12.75], ["B", 0], ["C", -42]]);
        ws.SetStyle(1, 1, Style().Bold().Bg(Colors.ExcelBlue).FontColor(Colors.White).Build());
        ws.SetColumnWidth(1, 24).Freeze(1, 0).SetFormula(5, 2, "SUM(B2:B4)");
        ws.AddTable(new Table { Name = "SalesData", Ref = "A1:B4", Columns = [new() { Name = "Produkt" }, new() { Name = "Preis" }] });
        ws.AddDataValidation("B2:B4", new DataValidation { Type = "decimal", Operator = "greaterThan", Formula1 = "0" });
        ws.AddChart(new Chart { Type = "column", Title = "Preise", Series = [new() { Values = "Sales!$B$2:$B$4", Categories = "Sales!$A$2:$A$4" }], From = new() { Row = 1, Col = 4 }, To = new() { Row = 16, Col = 12 } });
        wb.AddSheet("Details").WriteRow(1, 1, [true, false, timestamp, 1e-7]).MergeByRef("A2:C2");
        File.WriteAllBytes(dir + "cs-formula-roundtrip.xlsx", await FormulaCachedValues.Run());
        var data = Enumerable.Range(0, 140000).Select(i => (byte)(i * 13 + (i >> 5))).ToArray();
        foreach (var level in new[] { 0, 1, 6, 9 })
        {
            wb.CompressionLevel = level;
            await wb.WriteFile(dir + $"cs-level{level}.xlsx");
            File.WriteAllBytes(dir + $"cs-deflate{level}.bin", Zip.DeflateRaw(data, level));
        }

        var typed = new Workbook { OutputTimestamp = timestamp };
        typed.SetCustomProperty("Checked", new CustomPropValue.Boolean(true));
        typed.SetCustomProperty("Published", new CustomPropValue.Date(timestamp));
        var values = typed.AddSheet("Values");
        values.WriteArray(1, 1, [
            ["Amount", "Label", "Active", "Date", "Error", "Calculated"],
            [12.5, "Apples", true, timestamp, CellError.DIV0, null],
            [0, "", false, null, CellError.NA, null]
        ]);
        values.SetFormula(2, 6, "IF(A2>5,\"big\",\"small\")");
        values.SetFormula(3, 6, "IF(A3>5,\"big\",\"small\")");
        new FormulaEngine().CalculateSheet(values);
        if (values.GetCell(2, 6).Value is not CellValue.Text("big") ||
            values.GetCell(3, 6).Value is not CellValue.Text("small"))
            throw new Exception("IF returned an incorrect typed value");
        await typed.WriteFile(dir + "cs-values.xlsx");
        File.WriteAllText(dir + "cs-values.json", JsonModule.WorksheetToJson(values).ToJsonString());

        values.AddPivotTable(new PivotTable
        {
            Name = "AmountByLabel",
            SourceSheet = "Values",
            SourceRef = "A1:B3",
            TargetCell = "H1",
            RowFields = ["Label"],
            ColFields = [],
            DataFields = [new() { Field = "Amount" }]
        });
        await typed.WriteFile(dir + "cs-pivot.xlsx");

        var macros = new Workbook
        {
            OutputTimestamp = timestamp
        };
        macros.AddSheet("Test").SetValue(1, 1, "VBA");
        macros.VbaProject = new VbaProject().AddModule(new VbaModule { Name = "Module1", Type = "standard", Code = "Sub Demo()\nEnd Sub" });
        await macros.WriteFile(dir + "cs-macros.xlsm");
        var loaded = await Workbook.FromFile(dir + "cs-macros.xlsm");
        if (loaded.VbaProject?.GetModule("Module1") == null)
            throw new Exception("VBA module lost");
        var fixture = await Workbook.FromFile("src/test/Book 2.xlsx");
        fixture.OutputTimestamp = timestamp;
        fixture.GetSheetByIndex(0).SetValue(999, 1, "changed").MarkDirty();
        await fixture.WriteFile(dir + "cs-fixture.xlsx");
        var formulas = await Workbook.FromFile("src/test/Book 3.xlsx");
        formulas.OutputTimestamp = timestamp;
        formulas.GetSheetByIndex(0).MarkDirty();
        await formulas.WriteFile(dir + "cs-formulas.xlsx");
        var original = File.ReadAllBytes(dir + "cs-level6.xlsx");
        var copy = await Workbook.FromBytes(original);
        copy.OutputTimestamp = timestamp;
        copy.GetSheet("Sales").SetValue(2, 2, 99).MarkDirty();
        await copy.WriteFile(dir + "cs-patched.xlsx");
        File.WriteAllText(dir + "cs-sales.csv", CsvModule.WorksheetToCsv(ws));
        File.WriteAllText(dir + "cs-sales.html", HtmlModule.WorkbookToHtml(wb));
        File.WriteAllBytes(dir + "cs-sales.pdf", PdfModule.WorkbookToPdf(wb));
        if (copy.GetSheet("Sales").GetDataValidations().Count != 1) throw new Exception("Validation lost");
        if (!(await ZipReader.ReadZip(original)).ContainsKey("xl/workbook.xml")) throw new Exception("Workbook part missing");
        var decrypted = await Encryption.DecryptWorkbook(File.ReadAllBytes(dir + "ts-encrypted.xlsx"), "parity");
        if (!decrypted.SequenceEqual(original))
            throw new Exception("TS to C# encryption mismatch");
        File.WriteAllBytes(dir + "cs-encrypted.xlsx", await Encryption.EncryptWorkbook(original, "parity"));
    }
}
