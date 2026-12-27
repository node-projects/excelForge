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

    public static async Task<byte[]> Run()
    {
        // Use worksheet XML directly so the fixture does not depend on formula evaluation
        // or on the writer's handling of cached results.
        Dictionary<string, string> parts = new Dictionary<string, string>
        {
            ["xl/workbook.xml"] = "<workbook xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><sheets><sheet name=\"Cached\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>",
            ["xl/_rels/workbook.xml.rels"] = "<Relationships><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/></Relationships>",
            ["xl/worksheets/sheet1.xml"] = """
            <worksheet><sheetData><row r="2">
                <c r="E2"><f ca="1">RANDBETWEEN(250, 500)</f><v>422</v></c>
                <c r="F2"><f>1-1</f><v>0</v></c>
                <c r="G2" t="str"><f>"hello"</f><v>hello</v></c>
                <c r="H2" t="b"><f>1=1</f><v>1</v></c>
                <c r="I2" t="b"><f>1=2</f><v>0</v></c>
                <c r="J2" t="e"><f>1/0</f><v>#DIV/0!</v></c>
                <c r="K2"><f t="array" ref="K2:K3" aca="1">ROW(K2:K3)</f><v>2</v></c>
                <c r="L2"><f>SUM(A1:A2)</f></c>
                <c r="M2" t="str"><f>""</f><v/></c>
                <c r="N2"><v>123</v></c>
                <c r="O2"><f t="shared" ref="O2:O4" si="0">N2+1</f><v>124</v></c>
                <c r="P2" t="inlineStr"><is><t> A &amp; B </t></is></c>
                <c r="Q2" t="inlineStr"><is><r><rPr><b/></rPr><t>Hello</t></r><r><t xml:space="preserve"> </t></r><r><t>world</t></r></is></c>
                <c r="R2" t="str"><f>"&amp;"</f><v>&amp;</v></c>
              </row><row r="3"><c r="O3"><f t="shared" si="0"/><v>1</v></c></row>
              <row r="4"><c r="O4"><f t="shared" si="0"/><v/></c>  </row></sheetData></worksheet>
            """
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
        Check(ws.GetCell(2, 16).Value is CellValue.Text(" A & B "), "inline string lost");
        Check(ws.GetCell(2, 17).RichText?[0].Font?.Bold == true, "formatted inline string lost");
        wb.OutputTimestamp = new DateTime(2024, 1, 2, 3, 4, 5, DateTimeKind.Utc);
        ws.SetSharedFormula(5, 15, "N5+2", "O5:O6").MarkDirty();
        var rebuilt = await wb.Build();
        var saved = (await Workbook.FromBytes(rebuilt)).GetSheet("Cached");
        foreach (var (col, formula, value) in expected)
        {
            var cell = saved.GetCell(2, col);
            Check(cell.Formula == formula && cell.Value == value, $"column {col} changed after saving");
        }
        Check(saved.GetCell(2, 5).CalculateCell && saved.GetCell(2, 11).AlwaysCalculateArray, "calculation flags lost");
        Check(saved.GetCell(4, 15).Value == null, "empty numeric cache became text");
        Check(saved.GetCell(2, 10).Value is CellValue.Error { Value.Error: "#DIV/0!" }, "cached error lost");
        Check(saved.GetCell(2, 11).ArrayFormulaRef == "K2:K3" && saved.GetCell(2, 11).Value is CellValue.Number(2), "array changed");
        Check(saved.GetCell(2, 15)._sharedRef == "O2:O4" && saved.GetCell(2, 15).Formula == "N2+1", "shared master lost");
        Check(saved.GetCell(3, 15)._sharedIdx == 0 && saved.GetCell(3, 15).Value is CellValue.Number(1), "shared result lost");
        Check(saved.GetCell(4, 15)._sharedIdx == 0 && saved.GetCell(5, 15)._sharedIdx == 1, "shared indices changed");
        Check(saved.GetCell(2, 16).Value is CellValue.Text(" A & B ") && saved.GetCell(2, 17).Value is CellValue.Text("Hello world")
            && saved.GetCell(2, 17).RichText?[0].Font?.Bold == true, "inline text changed");
        Check(saved.GetCell(2, 18).Value is CellValue.Text("&"), "escaped result changed");
        saved.SetFormula(2, 11, "1+1");
        Check(saved.GetCell(2, 11).Value == null && saved.GetCell(2, 11).ArrayFormulaRef == null, "stale array result");
        Log("Formula cached value regression tests passed.");
        return rebuilt;
    }
}
