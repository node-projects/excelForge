// Corresponds to src/test/roundtrip.ts
using static ExcelForge.Conversions;
using static ExcelForge.Roundtrip;

namespace ExcelForge;

public record SheetFeatures
{
    public int Cells { get; set; }
    public int Cfs { get; set; }
    public int Dvs { get; set; }
    public int RowBreaks { get; set; }
    public int ColBreaks { get; set; }
    public int Tables { get; set; }
}

// ── Test runner ──────────────────────────────────────────────────────────────
public record TestFile
{
    public string Path { get; set; }
    public string Name { get; set; }
    /* Expected OpenXML errors in the ORIGINAL file (pre-existing) */
    public int ExpectedOriginalErrors { get; set; }
}

internal static partial class Roundtrip
{
    // ── Helpers ──────────────────────────────────────────────────────────────────
    internal static string TMP_DIR = "./output";
    internal static int CountOpenXmlErrors(string file)
    {
        try
        {
            var json = ExecSync($"dotnet run validator.cs -- \"{Str(file)}\"", new RoundtripItemInfo { Encoding = "utf8", Timeout = 60000 });
            return ParseJson<object[]>(json[json.IndexOf('[')..]).Length;
        }
        catch (Exception e)
        {
            // validator exits with code 1 when there are errors — parse stdout
            var stdout = e.Message ?? "";
            try
            {
                return ParseJson<object[]>(stdout).Length;
            }
            catch
            {
                return -1;
            }
        }
    }

    internal static bool EpplusOk(string file)
    {
        try
        {
            var @out = ExecSync($"dotnet run validatorEpplus.cs -- \"{Str(file)}\"", new RoundtripItemInfo { Encoding = "utf8", Timeout = 30000 }).Trim();
            return @out.Contains("success");
        }
        catch
        {
            return false;
        }
    }

    internal static Dictionary<string, SheetFeatures> InspectWorkbook(Workbook wb)
    {
        var map = new Dictionary<string, SheetFeatures>();
        foreach (var name in wb.GetSheetNames())
        {
            var ws = wb.GetSheet(name);
            // Count cells in a sample area
            var cells = 0;
            for (int r = 1; r <= 100; r++)
            {
                for (int c = 1; c <= 30; c++)
                {
                    if (ws.GetCell(r, c).Value != null)
                        cells++;
                }
            }

            map[name] = new SheetFeatures
            {
                Cells = cells,
                Cfs = ws.GetConditionalFormats().Count,
                Dvs = ws.GetDataValidations().Count,
                RowBreaks = ws.GetRowBreaks().Count,
                ColBreaks = ws.GetColBreaks().Count,
                Tables = ws.GetTables().Count
            };
        }

        return map;
    }

    internal static List<TestFile> TEST_FILES = new List<TestFile>
    {
        new TestFile
        {
            Path = "src/test/Book 1.xlsx",
            Name = "Book 1",
            ExpectedOriginalErrors = 0
        },
        new TestFile
        {
            Path = "src/test/Book 2.xlsx",
            Name = "Book 2",
            ExpectedOriginalErrors = 0
        },
        new TestFile
        {
            Path = "src/test/Book 3.xlsx",
            Name = "Book 3",
            ExpectedOriginalErrors = 0
        },
        new TestFile
        {
            Path = "src/test/IC-Gantt-Chart-Template.xlsx",
            Name = "Gantt Chart",
            ExpectedOriginalErrors = 0
        },
        new TestFile
        {
            Path = "src/test/IC-Invoice-Tracking-Template.xlsx",
            Name = "Invoice Tracking",
            ExpectedOriginalErrors = 0
        },
        new TestFile
        {
            Path = "src/test/IC-School-Assignments-Tracking-Template.xlsx",
            Name = "School Tracking",
            ExpectedOriginalErrors = 7
        }
    };
    internal static async Task RunRoundtripTest(TestFile tf)
    {
        var data = await File.ReadAllBytesAsync(tf.Path);
        var wb = await Workbook.FromBytes(Bytes(data));
        var sheetNames = wb.GetSheetNames();
        var features = InspectWorkbook(wb);
        // Print what we found
        List<string> featureSummary = [];
        foreach (var item1 in features)
        {
            var (name, f) = item1;
            List<string> parts = [];
            if (f.Cfs != 0)
                parts.Add($"CF={Str(f.Cfs)}");
            if (f.Dvs != 0)
                parts.Add($"DV={Str(f.Dvs)}");
            if (f.Tables != 0)
                parts.Add($"Tables={Str(f.Tables)}");
            if (f.RowBreaks != 0)
                parts.Add($"RowBrk={Str(f.RowBreaks)}");
            if (f.ColBreaks != 0)
                parts.Add($"ColBrk={Str(f.ColBreaks)}");
            if (parts.Count != 0)
                featureSummary.Add($"{Str(name)}({parts.JoinText(",")})");
        }

        Log($"  Sheets: {Str(sheetNames.Count)}, Features: {Str(!string.IsNullOrEmpty(featureSummary.JoinText("; ")) ? featureSummary.JoinText("; ") : "none")}");
        // ── Clean round-trip ──────────────────────────────────────────────────────
        var cleanBytes = await wb.Build();
        var cleanPath = Join(TMP_DIR, $"rt_clean_{Str(tf.Name)}.xlsx");
        await File.WriteAllBytesAsync(cleanPath, cleanBytes);
        var cleanErrors = CountOpenXmlErrors(cleanPath);
        if (cleanErrors < 0)
            throw new InvalidOperationException("OpenXML validation failed to run");
        if (cleanErrors > tf.ExpectedOriginalErrors)
        {
            throw new InvalidOperationException($"Clean round-trip introduced errors: {Str(cleanErrors)} (original had {Str(tf.ExpectedOriginalErrors)})");
        }

        if (!EpplusOk(cleanPath))
        {
            throw new InvalidOperationException("Clean round-trip: EPPlus failed to open");
        }

        // ── Dirty round-trip (modify first sheet → forces all sheets to re-serialise) ─
        wb.MarkDirty(sheetNames.At(0));
        wb.GetSheet(sheetNames.At(0)).SetValue(999, 1, "__roundtrip_test__");
        var dirtyBytes = await wb.Build();
        var dirtyPath = Join(TMP_DIR, $"rt_dirty_{Str(tf.Name)}.xlsx");
        await File.WriteAllBytesAsync(dirtyPath, dirtyBytes);
        var dirtyErrors = CountOpenXmlErrors(dirtyPath);
        if (dirtyErrors < 0)
            throw new InvalidOperationException("OpenXML validation failed to run");
        if (dirtyErrors > tf.ExpectedOriginalErrors)
        {
            throw new InvalidOperationException($"Dirty round-trip introduced errors: {Str(dirtyErrors)} (original had {Str(tf.ExpectedOriginalErrors)})");
        }

        if (!EpplusOk(dirtyPath))
        {
            throw new InvalidOperationException("Dirty round-trip: EPPlus failed to open");
        }

        // ── Verify features survived the dirty round-trip ─────────────────────────
        var wb2 = await Workbook.FromBytes(dirtyBytes);
        var features2 = InspectWorkbook(wb2);
        foreach (var item3 in features)
        {
            var (name, orig) = item3;
            var rt = features2.GetValueOrDefault(name);
            if (rt == null)
                throw new InvalidOperationException($"Sheet \"{Str(name)}\" missing after round-trip");
            if (rt.Cfs != orig.Cfs)
                throw new InvalidOperationException($"\"{Str(name)}\" CF: {Str(orig.Cfs)} → {Str(rt.Cfs)}");
            if (rt.Dvs != orig.Dvs)
                throw new InvalidOperationException($"\"{Str(name)}\" DV: {Str(orig.Dvs)} → {Str(rt.Dvs)}");
            if (rt.Tables != orig.Tables)
                throw new InvalidOperationException($"\"{Str(name)}\" Tables: {Str(orig.Tables)} → {Str(rt.Tables)}");
            if (rt.RowBreaks != orig.RowBreaks)
                throw new InvalidOperationException($"\"{Str(name)}\" RowBreaks: {Str(orig.RowBreaks)} → {Str(rt.RowBreaks)}");
            if (rt.ColBreaks != orig.ColBreaks)
                throw new InvalidOperationException($"\"{Str(name)}\" ColBreaks: {Str(orig.ColBreaks)} → {Str(rt.ColBreaks)}");
        }

        // Verify the test value survived
        var testCell = wb2.GetSheet(sheetNames.At(0)).GetCell(999, 1);
        if (!(testCell.Value is CellValue.Text("__roundtrip_test__")))
        {
            throw new InvalidOperationException($"Test cell value lost: {Str(testCell.Value)}");
        }

        Log($"  Clean: {Str(cleanErrors)} errors, Dirty: {Str(dirtyErrors)} errors, EPPlus: OK, Features: preserved");
    }

    // ── Main ─────────────────────────────────────────────────────────────────────
    internal static async Task RunTests()
    {
        try
        {
            Directory.CreateDirectory(TMP_DIR);
        }
        catch
        {
        }

        var pass = 0;
        var fail = 0;
        foreach (var tf in TEST_FILES)
        {
            try
            {
                await RunRoundtripTest(tf);
                Log($"✅ {Str(tf.Name)}");
                pass++;
            }
            catch (Exception e)
            {
                Log($"❌ {Str(tf.Name)}: {Str(e.Message)}");
                fail++;
            }
        }

        Log($"\n{Str(pass)} passed, {Str(fail)} failed out of {Str(TEST_FILES.Count)} files");
        if (fail > 0)
            Environment.ExitCode = 1;
    }

    public static async Task Run()
    {
        await RunTests();
    }
}

public record RoundtripItemInfo
{
    public string Encoding { get; set; }
    public int Timeout { get; set; }
}
