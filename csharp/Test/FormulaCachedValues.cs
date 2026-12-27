// Corresponds to src/test/formula_cached_values.ts
using static ExcelForge.Conversions;
using static ExcelForge.FormulaCachedValues;

namespace ExcelForge;

internal static partial class FormulaCachedValues
{
    internal static void Check(bool condition, string message)
    {
        if (!condition)
            throw new InvalidOperationException($"Formula cached values: {Str(message)}");
    }

    public static async Task Run()
    {
        // Use worksheet XML directly so the fixture does not depend on formula evaluation
        // or on the writer's handling of cached results.
        Dictionary<string, string> parts = new Dictionary<string, string>
        {
            ["xl/workbook.xml"] = "<workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Cached\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
            ["xl/_rels/workbook.xml.rels"] = "<Relationships><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>",
            ["xl/worksheets/sheet1.xml"] = "<worksheet><sheetData><row r=\"2\">\n    <c r=\"E2\"><f ca=\"1\">RANDBETWEEN(250, 500)</f><v>422</v></c>\n    <c r=\"F2\"><f>1-1</f><v>0</v></c>\n    <c r=\"G2\" t=\"str\"><f>\"hello\"</f><v>hello</v></c>\n    <c r=\"H2\" t=\"b\"><f>1=1</f><v>1</v></c>\n    <c r=\"I2\" t=\"b\"><f>1=2</f><v>0</v></c>\n    <c r=\"J2\" t=\"e\"><f>1/0</f><v>#DIV/0!</v></c>\n    <c r=\"K2\"><f t=\"array\" ref=\"K2:K3\">ROW(K2:K3)</f><v>2</v></c>\n    <c r=\"L2\"><f>SUM(A1:A2)</f></c>\n    <c r=\"M2\" t=\"str\"><f>\"\"</f><v/></c>\n    <c r=\"N2\"><v>123</v></c>\n  </row></sheetData></worksheet>"
        };
        var encoder = Encoding.UTF8;
        var bytes = Zip.BuildZip(Entries(parts).Select((item1) =>
        {
            var (name, xml) = item1;
            return new ZipEntry
            {
                Name = name,
                Data = encoder.GetBytes(xml)
            };
        }).ToList());
        var wb = await Workbook.FromBytes(bytes);
        var ws = wb.GetSheet("Cached");
        List<(int, string, CellValue)> expected = new List<(int, string, CellValue)>
        {
            (5, "RANDBETWEEN(250, 500)", 422),
            (6, "1-1", 0),
            (7, "\"hello\"", "hello"),
            (8, "1=1", true),
            (9, "1=2", false),
            (12, "SUM(A1:A2)", null),
            (13, "\"\"", "")
        };
        foreach (var item3 in expected)
        {
            var (col, formula, value) = item3;
            var cell = ws.GetCell(2, col);
            Check(cell.Formula == formula, $"column {Str(col)} lost its formula");
            Check(cell.Value == value, $"column {Str(col)}: expected {Str(value)}, got {Str(cell.Value)}");
        }

        var errorCell = ws.GetCell(2, 10);
        Check(errorCell.Formula == "1/0", "error cell lost its formula");
        Check(errorCell.Value is CellValue.Error { Value.Error: "#DIV/0!" }, "cached error was not parsed");
        var arrayCell = ws.GetCell(2, 11);
        Check(arrayCell.ArrayFormula == "ROW(K2:K3)" && arrayCell.Value is CellValue.Number(2), "array formula lost its cached value");
        Check(ws.GetCell(2, 14).Value is CellValue.Number(123), "ordinary numeric cell changed");
        Log("Formula cached value regression tests passed.");
    }
}
