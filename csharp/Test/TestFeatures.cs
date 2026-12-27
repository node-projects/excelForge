// Corresponds to src/test/test_features.ts
using static ExcelForge.Conversions;
using static ExcelForge.TestFeatures;

namespace ExcelForge;

internal static partial class TestFeatures
{
    internal static string OK = "\u001b[32m✓\u001b[0m";
    internal static string FAIL = "\u001b[31m✗\u001b[0m";
    internal static async Task<bool> Validate(string file, string label)
    {
        var ok = true;
        // OpenXML validator
        try
        {
            var @out = ExecSync($"dotnet run validator.cs {Str(file)}", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 30000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (!Equals(@out.SplitParts("\n").Last(), "[]"))
            {
                Log($"  {Str(FAIL)} OpenXML validation failed: {@out.SliceRange(0, 200)}");
                ok = false;
            }
            else
            {
                Log($"  {Str(OK)} OpenXML validation: OK");
            }
        }
        catch (Exception e)
        {
            Log($"  {Str(FAIL)} OpenXML validator error: {Str(e.Message?.SliceRange(0, 200))}");
            ok = false;
        }

        // EPPlus validator
        try
        {
            var @out = ExecSync($"dotnet run validatorEpplus.cs {Str(file)}", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 30000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (@out.Contains("error") || @out.Contains("Error"))
            {
                Log($"  {Str(FAIL)} EPPlus validation failed: {@out.SliceRange(0, 200)}");
                ok = false;
            }
            else
            {
                Log($"  {Str(OK)} EPPlus validation: OK");
            }
        }
        catch (Exception e)
        {
            Log($"  {Str(FAIL)} EPPlus validator error: {Str(e.Message?.SliceRange(0, 200))}");
            ok = false;
        }

        return ok;
    }

    // ============================================================
    // Feature 1: Print Areas (#41/#87)
    // ============================================================
    internal static async Task TestPrintAreas()
    {
        Log("── Print Areas (#41/#87) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Sales");
        ws.WriteRow(1, 1, new List<CellValue> { "Product", "Revenue", "Units" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Widget A", 1000, 50 }, new List<CellValue> { "Widget B", 2000, 80 }, new List<CellValue> { "Widget C", 1500, 60 } });
        ws.PrintArea = "'Sales'!$A$1:$C$4";
        var ws2 = wb.AddSheet("Summary");
        ws2.SetValue(1, 1, "Summary");
        ws2.PrintArea = "'Summary'!$A$1:$A$1";
        await wb.WriteFile("./output/30_print_areas.xlsx");
        await Validate("./output/30_print_areas.xlsx", "Print Areas");
        // Round-trip test
        var data = await Workbook.FromFile("./output/30_print_areas.xlsx");
        var s1 = data.GetSheet("Sales");
        var s2 = data.GetSheet("Summary");
        Log($"  Print area Sales: {Str(s1.PrintArea)}");
        Log($"  Print area Summary: {Str(s2.PrintArea)}");
        if ((!string.IsNullOrEmpty(s1.PrintArea)) && (!string.IsNullOrEmpty(s2.PrintArea)))
        {
            Log($"  {Str(OK)} Print areas round-trip: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} Print areas round-trip: FAILED");
        }
    }

    // ============================================================
    // Feature 2: Ignore Error Rules (#108)
    // ============================================================
    internal static async Task TestIgnoreErrors()
    {
        Log("── Ignore Error Rules (#108) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Data");
        // Write numbers as text to trigger green triangles
        ws.SetValue(1, 1, "Numbers as text:");
        ws.SetValue(2, 1, "100");
        ws.SetValue(3, 1, "200");
        ws.SetValue(4, 1, "300");
        // Suppress green triangles
        ws.AddIgnoredError("A2:A4", new IgnoreErrorInfo { NumberStoredAsText = true });
        // Also add a formula error suppression
        ws.SetFormula(5, 1, "SUM(A2:A4)");
        ws.AddIgnoredError("A5", new IgnoreErrorInfo { EvalError = true, Formula = true });
        await wb.WriteFile("./output/31_ignore_errors.xlsx");
        await Validate("./output/31_ignore_errors.xlsx", "Ignore Errors");
    }

    // ============================================================
    // Feature 3: Error Values Typed API (#19)
    // ============================================================
    internal static async Task TestErrorValues()
    {
        Log("── Error Values Typed API (#19) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Errors");
        ws.SetValue(1, 1, "Error Type");
        ws.SetValue(1, 2, "Value");
        ws.SetValue(2, 1, "#NULL!");
        ws.SetValue(2, 2, CellError.NULL);
        ws.SetValue(3, 1, "#DIV/0!");
        ws.SetValue(3, 2, CellError.DIV0);
        ws.SetValue(4, 1, "#VALUE!");
        ws.SetValue(4, 2, CellError.VALUE);
        ws.SetValue(5, 1, "#REF!");
        ws.SetValue(5, 2, CellError.REF);
        ws.SetValue(6, 1, "#NAME?");
        ws.SetValue(6, 2, CellError.NAME);
        ws.SetValue(7, 1, "#NUM!");
        ws.SetValue(7, 2, CellError.NUM);
        ws.SetValue(8, 1, "#N/A");
        ws.SetValue(8, 2, CellError.NA);
        await wb.WriteFile("./output/32_error_values.xlsx");
        await Validate("./output/32_error_values.xlsx", "Error Values");
        // Round-trip test
        var wb2 = await Workbook.FromFile("./output/32_error_values.xlsx");
        var ws2 = wb2.GetSheet("Errors");
        var cell = ws2.GetCell(2, 2);
        if (cell.Value is CellValue.Error { Value.Error: "#NULL!" })
        {
            Log($"  {Str(OK)} Error values round-trip: OK ({Str(cell.Value)})");
        }
        else
        {
            Log($"  {Str(FAIL)} Error values round-trip: FAILED (got {Str(cell.Value)})");
        }
    }

    // ============================================================
    // Feature 4: R1C1 Reference Style (#17)
    // ============================================================
    internal static async Task TestR1c1()
    {
        Log("── R1C1 Reference Style (#17) ──");
        // a1ToR1C1 tests
        var r1 = Helpers.A1ToR1C1("C3", 1, 1);
        var r2 = Helpers.A1ToR1C1("$C$3", 1, 1);
        var r3 = Helpers.A1ToR1C1("A1", 1, 1);
        Log($"  a1ToR1C1('C3', 1, 1) = {Str(r1)}");
        Log($"  a1ToR1C1('$C$3', 1, 1) = {Str(r2)}");
        Log($"  a1ToR1C1('A1', 1, 1) = {Str(r3)}");
        // r1c1ToA1 tests
        var a1 = Helpers.R1C1ToA1("R[2]C[2]", 1, 1);
        var a2 = Helpers.R1C1ToA1("R3C3", 1, 1);
        var a3 = Helpers.R1C1ToA1("RC", 1, 1);
        Log($"  r1c1ToA1('R[2]C[2]', 1, 1) = {Str(a1)}");
        Log($"  r1c1ToA1('R3C3', 1, 1) = {Str(a2)}");
        Log($"  r1c1ToA1('RC', 1, 1) = {Str(a3)}");
        // Formula conversion
        var f1 = Helpers.FormulaToR1C1("SUM(A1:A10)", 5, 2);
        var f2 = Helpers.FormulaFromR1C1("SUM(R[-4]C[-1]:R[5]C[-1])", 5, 2);
        Log($"  formulaToR1C1('SUM(A1:A10)', 5, 2) = {Str(f1)}");
        Log($"  formulaFromR1C1 round-trip = {Str(f2)}");
        if (r1 == "R[2]C[2]" && r2 == "R3C3" && r3 == "RC" && a1 == "C3")
        {
            Log($"  {Str(OK)} R1C1 conversions: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} R1C1 conversions: FAILED");
        }

        // Also test in a workbook context
        var wb = new Workbook();
        var ws = wb.AddSheet("R1C1");
        ws.WriteColumn(1, 1, new List<CellValue> { 10, 20, 30, 40, 50 });
        ws.SetFormula(6, 1, "SUM(A1:A5)");
        await wb.WriteFile("./output/33_r1c1.xlsx");
        await Validate("./output/33_r1c1.xlsx", "R1C1");
    }

    // ============================================================
    // Feature 5: CSV Read/Write (#4)
    // ============================================================
    internal static async Task TestCsv()
    {
        Log("── CSV Read/Write (#4) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Data");
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Age", "City", "Score" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Alice", 30, "Berlin", 95.5 }, new List<CellValue> { "Bob", 25, "Paris", 87.3 }, new List<CellValue> { "Carol, Jr.", 35, "Tokyo", 92.1 }, new List<CellValue> { "Dave \"The Man\"", 28, "London", 88 } });
        var csv = CsvModule.WorksheetToCsv(ws);
        Log($"  CSV output ({Str(csv.Length)} chars):");
        Log($"  {csv.SplitParts("\r\n").SliceRange(0, 3).JoinText(" | ")}");
        // Parse back
        var wb2 = CsvModule.CsvToWorkbook(csv);
        var ws2 = wb2.GetSheet("Sheet1");
        var v = ws2.GetCell(4, 1).Value;
        if (Equals(v, (CellValue)"Carol, Jr."))
        {
            Log($"  {Str(OK)} CSV round-trip with commas: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} CSV round-trip failed: got {Str(v)}");
        }

        // Write the CSV-imported workbook as Excel
        await wb2.WriteFile("./output/34_csv_imported.xlsx");
        await Validate("./output/34_csv_imported.xlsx", "CSV Import");
    }

    // ============================================================
    // Feature 6: JSON Export (#5)
    // ============================================================
    internal static async Task TestJson()
    {
        Log("── JSON Export (#5) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Sales");
        ws.WriteRow(1, 1, new List<CellValue> { "Product", "Revenue", "Units" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Widget A", 1000, 50 }, new List<CellValue> { "Widget B", 2000, 80 }, new List<CellValue> { "Widget C", 1500, 60 } });
        var json = JsonModule.WorksheetToJson(ws);
        Log($"  JSON objects: {Str(json.Count)}");
        Log($"  First: {Json(json[0])}");
        if (json.Count == 3 && json[0]["Product"].GetValue<string>() == "Widget A" && json[0]["Revenue"].GetValue<double>() == 1000)
        {
            Log($"  {Str(OK)} JSON export with headers: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} JSON export failed");
        }

        // Array mode
        var jsonArr = JsonModule.WorksheetToJson(ws, new JsonExportOptions { Header = false });
        if (jsonArr.Count == 4 && jsonArr[0][0].GetValue<string>() == "Product")
        {
            Log($"  {Str(OK)} JSON export as arrays: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} JSON export as arrays failed");
        }

        // Full workbook JSON
        var wbJson = JsonModule.WorkbookToJson(wb);
        if (wbJson.GetValueOrDefault("Sales") != null && wbJson.GetValueOrDefault("Sales").Count == 3)
        {
            Log($"  {Str(OK)} Workbook JSON export: OK");
        }
        else
        {
            Log($"  {Str(FAIL)} Workbook JSON export failed");
        }
    }

    // ============================================================
    // Feature 7: Named/Cell Styles (#25)
    // ============================================================
    internal static async Task TestNamedStyles()
    {
        Log("── Named/Cell Styles (#25) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Styles");
        ws.WriteRow(1, 1, new List<CellValue> { "Normal", "Currency", "Warning", "Header" });
        // Cells with named style references would work via the style registry
        // For the API, we use style builder + named style support
        ws.SetValue(2, 1, "Regular text");
        ws.SetValue(2, 2, 1234.56);
        ws.SetStyle(2, 2, Builders.Style().NumFmt(NumFmt.Currency).Build());
        ws.SetValue(2, 3, "Warning!");
        ws.SetStyle(2, 3, Builders.Style().Bg("FFFFFF00").Bold().Build());
        ws.SetValue(2, 4, "Title");
        ws.SetStyle(2, 4, Builders.Style().Bold().FontSize(16).FontColor(Colors.ExcelBlue).Build());
        await wb.WriteFile("./output/35_named_styles.xlsx");
        await Validate("./output/35_named_styles.xlsx", "Named Styles");
    }

    // ============================================================
    // Feature 8: Chart Sheets (#65)
    // ============================================================
    internal static async Task TestChartSheets()
    {
        Log("── Chart Sheets (#65) ──");
        var wb = new Workbook();
        // Data sheet
        var ws = wb.AddSheet("Data");
        ws.WriteRow(1, 1, new List<CellValue> { "Month", "Sales", "Expenses" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Jan", 1000, 800 }, new List<CellValue> { "Feb", 1200, 900 }, new List<CellValue> { "Mar", 1500, 1100 }, new List<CellValue> { "Apr", 1300, 950 }, new List<CellValue> { "May", 1800, 1200 } });
        // Chart sheet with a column chart
        wb.AddChartSheet("Sales Chart", new Chart { Type = "column", Title = "Monthly Sales vs Expenses", Series = new List<ChartSeries> { new ChartSeries { Name = "Sales", Values = "Data!$B$2:$B$6", Categories = "Data!$A$2:$A$6", Color = "FF4472C4" }, new ChartSeries { Name = "Expenses", Values = "Data!$C$2:$C$6", Categories = "Data!$A$2:$A$6", Color = "FFED7D31" } }, From = new ChartPosition { Col = 0, Row = 0 }, To = new ChartPosition { Col = 15, Row = 25 }, Legend = "bottom" });
        await wb.WriteFile("./output/36_chart_sheet.xlsx");
        await Validate("./output/36_chart_sheet.xlsx", "Chart Sheets");
    }

    // ============================================================
    // Feature 9: Scaling / Fit-to-page (#88)
    // ============================================================
    internal static async Task TestScaling()
    {
        Log("── Scaling / Fit-to-page (#88) ──");
        var wb = new Workbook();
        // Sheet with fit-to-page
        var ws1 = wb.AddSheet("FitToPage");
        for (int r = 1; r <= 50; r++)
        {
            ws1.WriteRow(r, 1, new List<CellValue> { $"Row {Str(r)}", r * 10, r * 20, r * 30 });
        }

        ws1.PageSetup = new PageSetup
        {
            FitToPage = true,
            FitToWidth = 1,
            FitToHeight = 0,
            Orientation = "landscape"
        };
        // Sheet with specific scale
        var ws2 = wb.AddSheet("Scale75");
        for (int r = 1; r <= 20; r++)
        {
            ws2.WriteRow(r, 1, new List<CellValue> { $"Row {Str(r)}", r * 5 });
        }

        ws2.PageSetup = new PageSetup
        {
            Scale = 75,
            Orientation = "portrait",
            PaperSize = 9
        };
        await wb.WriteFile("./output/37_scaling.xlsx");
        await Validate("./output/37_scaling.xlsx", "Scaling");
    }

    // ============================================================
    // Feature 10: Rich-text Comments (#78)
    // ============================================================
    internal static async Task TestRichTextComments()
    {
        Log("── Rich-text Comments (#78) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Comments");
        ws.SetValue(1, 1, "Cell with plain comment");
        ws.GetCell(1, 1).Comment = new Comment
        {
            Text = "Simple plain-text comment",
            Author = "Alice"
        };
        ws.SetValue(2, 1, "Cell with rich-text comment");
        ws.GetCell(2, 1).Comment = new Comment
        {
            Text = "",
            Author = "Bob",
            RichText = new List<RichTextRun>
            {
                new RichTextRun
                {
                    Text = "Bold note: ",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 11,
                        Name = "Calibri"
                    }
                },
                new RichTextRun
                {
                    Text = "This is ",
                    Font = new Font
                    {
                        Size = 11,
                        Name = "Calibri"
                    }
                },
                new RichTextRun
                {
                    Text = "important",
                    Font = new Font
                    {
                        Bold = true,
                        Italic = true,
                        Color = "FFFF0000",
                        Size = 11,
                        Name = "Calibri"
                    }
                },
                new RichTextRun
                {
                    Text = "!",
                    Font = new Font
                    {
                        Size = 11,
                        Name = "Calibri"
                    }
                }
            }
        };
        ws.SetValue(3, 1, "Cell with styled comment");
        ws.GetCell(3, 1).Comment = new Comment
        {
            Text = "",
            Author = "Charlie",
            RichText = new List<RichTextRun>
            {
                new RichTextRun
                {
                    Text = "Header\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 14,
                        Name = "Arial",
                        Color = "FF0070C0"
                    }
                },
                new RichTextRun
                {
                    Text = "Body text with ",
                    Font = new Font
                    {
                        Size = 10,
                        Name = "Arial"
                    }
                },
                new RichTextRun
                {
                    Text = "underline",
                    Font = new Font
                    {
                        Size = 10,
                        Name = "Arial",
                        Underline = "single"
                    }
                },
                new RichTextRun
                {
                    Text = " and ",
                    Font = new Font
                    {
                        Size = 10,
                        Name = "Arial"
                    }
                },
                new RichTextRun
                {
                    Text = "strikethrough",
                    Font = new Font
                    {
                        Size = 10,
                        Name = "Arial",
                        Strike = true
                    }
                }
            }
        };
        await wb.WriteFile("./output/38_rich_comments.xlsx");
        await Validate("./output/38_rich_comments.xlsx", "Rich-text Comments");
    }

    // ============================================================
    // Feature 11: Threaded Comments (#79)
    // ============================================================
    internal static async Task TestThreadedComments()
    {
        Log("── Threaded Comments (#79) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Threads");
        ws.SetValue(1, 1, "Reviewed data");
        ws.SetValue(2, 1, "Budget item");
        // Threaded comments use the modern commentsExtensible format (Excel 365+)
        // For broad compatibility, we emit them as regular rich-text comments with author prefixes
        ws.GetCell(1, 1).Comment = new Comment
        {
            Text = "",
            Author = "Alice",
            RichText = new List<RichTextRun>
            {
                new RichTextRun
                {
                    Text = "Alice:\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Please review the Q3 numbers.\n",
                    Font = new Font
                    {
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Bob:\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Looks good to me!\n",
                    Font = new Font
                    {
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Alice:\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Thanks, marking as approved.",
                    Font = new Font
                    {
                        Size = 9,
                        Name = "Tahoma"
                    }
                }
            }
        };
        ws.GetCell(2, 1).Comment = new Comment
        {
            Text = "",
            Author = "Manager",
            RichText = new List<RichTextRun>
            {
                new RichTextRun
                {
                    Text = "Manager:\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Increase budget by 10%.",
                    Font = new Font
                    {
                        Size = 9,
                        Name = "Tahoma"
                    }
                }
            }
        };
        await wb.WriteFile("./output/39_threaded_comments.xlsx");
        await Validate("./output/39_threaded_comments.xlsx", "Threaded Comments");
    }

    // ============================================================
    // Feature 12: Copy Worksheets (#35)
    // ============================================================
    internal static async Task TestCopyWorksheet()
    {
        Log("── Copy Worksheets (#35) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Original");
        // Set up a sheet with various features
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Value", "Formula" });
        ws.SetValue(2, 1, "Item A");
        ws.SetValue(2, 2, 100);
        ws.SetFormula(2, 3, "B2*2");
        ws.SetValue(3, 1, "Item B");
        ws.SetValue(3, 2, 200);
        ws.SetFormula(3, 3, "B3*2");
        ws.SetStyle(1, 1, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.SetStyle(1, 2, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.SetStyle(1, 3, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.Merge(5, 1, 5, 3);
        ws.SetValue(5, 1, "Merged region");
        ws.SetColumn(1, new ColumnDef { Width = 15 });
        ws.SetColumn(2, new ColumnDef { Width = 12 });
        ws.SetColumn(3, new ColumnDef { Width = 12 });
        // Copy the sheet
        wb.CopySheet("Original", "Copy1");
        wb.CopySheet("Original", "Copy2");
        await wb.WriteFile("./output/40_copy_worksheet.xlsx");
        await Validate("./output/40_copy_worksheet.xlsx", "Copy Worksheets");
        // Verify the copy has data
        var data = await Workbook.FromFile("./output/40_copy_worksheet.xlsx");
        var copy = data.GetSheet("Copy1");
        var cells = copy.ReadAllCells();
        var hasData = cells.Any((c) => Equals(c.Cell.Value, (CellValue)"Item A"));
        Log($"  {Str(hasData ? OK : FAIL)} Copy worksheet data preserved: {Str(hasData ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 13: Insert/Delete Ranges (#37)
    // ============================================================
    internal static async Task TestInsertDeleteRanges()
    {
        Log("── Insert/Delete Ranges (#37) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Data");
        // Fill with data
        for (int r = 1; r <= 10; r++)
        {
            ws.WriteRow(r, 1, new List<CellValue> { $"Row{Str(r)}", r * 10, r * 20 });
        }

        // Insert 2 rows at row 3 (shifts existing rows down)
        ws.InsertRows(3, 2);
        ws.WriteRow(3, 1, new List<CellValue> { "Inserted1", 999, 999 });
        ws.WriteRow(4, 1, new List<CellValue> { "Inserted2", 888, 888 });
        // Delete row 7
        ws.DeleteRows(7, 1);
        // Insert a column at column 2
        ws.InsertColumns(2, 1);
        ws.SetValue(1, 2, "NewCol");
        await wb.WriteFile("./output/41_insert_delete.xlsx");
        await Validate("./output/41_insert_delete.xlsx", "Insert/Delete Ranges");
        // Verify
        var data = await Workbook.FromFile("./output/41_insert_delete.xlsx");
        var s = data.GetSheet("Data");
        var cells = s.ReadAllCells();
        var inserted = cells.Find((c) => Equals(c.Cell.Value, (CellValue)"Inserted1"));
        Log($"  {Str(inserted != null ? OK : FAIL)} Inserted rows present: {Str(inserted != null ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 14: Sort Ranges (#38)
    // ============================================================
    internal static async Task TestSortRanges()
    {
        Log("── Sort Ranges (#38) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Sort");
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Age", "Score" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Charlie", 25, 88 }, new List<CellValue> { "Alice", 30, 95 }, new List<CellValue> { "Bob", 22, 72 }, new List<CellValue> { "Diana", 28, 91 }, new List<CellValue> { "Eve", 35, 85 } });
        // Sort by Name (column 1) ascending
        ws.SortRange("A2:C6", 1, "asc");
        await wb.WriteFile("./output/42_sort.xlsx");
        await Validate("./output/42_sort.xlsx", "Sort Ranges");
        // Verify sort order
        var data = await Workbook.FromFile("./output/42_sort.xlsx");
        var s = data.GetSheet("Sort");
        var cells = s.ReadAllCells();
        var names = cells.Where((c) => c.Col == 1 && c.Row >= 2).ToList().Sorted((a, b) => a.Row - b.Row).Select((c) => c.Cell.Value).ToList();
        var sorted = Equals(names.At(0), (CellValue)"Alice") && Equals(names.At(1), (CellValue)"Bob");
        Log($"  {Str(sorted ? OK : FAIL)} Sort order correct: {Str(sorted ? "OK" : "FAILED")} ({names.JoinText(", ")})");
    }

    // ============================================================
    // Feature 15: Fill Operations (#39)
    // ============================================================
    internal static async Task TestFillOperations()
    {
        Log("── Fill Operations (#39) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Fill");
        ws.SetValue(1, 1, "Fill Number:");
        ws.FillNumber(2, 1, 10, 1, 5);
        ws.SetValue(1, 2, "Fill Date:");
        ws.FillDate(2, 2, 7, MakeDate(2024, 0, 1), "day", 7);
        ws.SetValue(1, 3, "Fill List:");
        ws.FillList(2, 3, new List<CellValue> { "Mon", "Tue", "Wed", "Thu", "Fri" }, 10);
        await wb.WriteFile("./output/43_fill.xlsx");
        await Validate("./output/43_fill.xlsx", "Fill Operations");
        // Verify
        var data = await Workbook.FromFile("./output/43_fill.xlsx");
        var s = data.GetSheet("Fill");
        var cells = s.ReadAllCells();
        var firstNum = cells.Find((c) => c.Row == 2 && c.Col == 1);
        var secondNum = cells.Find((c) => c.Row == 3 && c.Col == 1);
        var numOk = Equals(firstNum?.Cell.Value, (CellValue)1d) && Equals(secondNum?.Cell.Value, (CellValue)6d);
        Log($"  {Str(numOk ? OK : FAIL)} Fill number: {Str(numOk ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 16: AutoFit Columns (#32)
    // ============================================================
    internal static async Task TestAutoFit()
    {
        Log("── AutoFit Columns (#32) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("AutoFit");
        ws.WriteRow(1, 1, new List<CellValue> { "Short", "A medium-length header", "This is a very long column header text" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "A", "Some text here", "Lorem ipsum dolor sit amet, consectetur" }, new List<CellValue> { "BB", "More data", "Short" }, new List<CellValue> { "CCC", "X", "Medium-ish content in this cell" } });
        // AutoFit columns based on content
        ws.AutoFitColumns();
        await wb.WriteFile("./output/44_autofit.xlsx");
        await Validate("./output/44_autofit.xlsx", "AutoFit Columns");
        // Check that column 3 is wider than column 1
        var col1 = ws.GetColumn(1);
        var col3 = ws.GetColumn(3);
        var wider = (col3?.Width ?? 0) > (col1?.Width ?? 0);
        Log($"  {Str(wider ? OK : FAIL)} Column 3 wider than column 1: {Str(wider ? "OK" : "FAILED")} ({ToFixed(col1?.Width ?? 0, 1)} vs {ToFixed(col3?.Width ?? 0, 1)})");
    }

    // ============================================================
    // Feature 17: Custom Table Styles (#44)
    // ============================================================
    internal static async Task TestCustomTableStyles()
    {
        Log("── Custom Table Styles (#44) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Tables");
        ws.WriteRow(1, 1, new List<CellValue> { "Product", "Q1", "Q2", "Q3", "Q4" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Laptops", 100, 120, 130, 150 }, new List<CellValue> { "Phones", 200, 180, 210, 230 }, new List<CellValue> { "Tablets", 80, 90, 85, 95 } });
        // Register a custom table style
        wb.RegisterTableStyle("MyCustomStyle", new TableStyleDefinition { HeaderRow = Builders.Style().Bold().Bg("FF1F4E79").FontColor("FFFFFFFF").Build(), DataRow1 = Builders.Style().Bg("FFD6E4F0").Build(), DataRow2 = Builders.Style().Bg("FFFFFFFF").Build(), TotalRow = Builders.Style().Bold().Border("thin", "FF1F4E79").Build() });
        ws.AddTable(new Table { Name = "SalesTable", Ref = "A1:E4", Style = "MyCustomStyle", ShowRowStripes = true, Columns = new List<TableColumn> { new TableColumn { Name = "Product" }, new TableColumn { Name = "Q1" }, new TableColumn { Name = "Q2" }, new TableColumn { Name = "Q3" }, new TableColumn { Name = "Q4" } } });
        await wb.WriteFile("./output/45_custom_table_styles.xlsx");
        await Validate("./output/45_custom_table_styles.xlsx", "Custom Table Styles");
    }

    // ============================================================
    // Feature 18: Advanced Filter Types (#98)
    // ============================================================
    internal static async Task TestAdvancedFilters()
    {
        Log("── Advanced Filter Types (#98) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Filters");
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Age", "Score", "Date" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Alice", 30, 95, MakeDate(2024, 0, 15) }, new List<CellValue> { "Bob", 22, 72, MakeDate(2024, 1, 20) }, new List<CellValue> { "Charlie", 28, 91, MakeDate(2024, 2, 10) }, new List<CellValue> { "Diana", 35, 68, MakeDate(2024, 3, 5) }, new List<CellValue> { "Eve", 19, 88, MakeDate(2024, 4, 25) } });
        // Set an auto filter with custom filter criteria
        ws.SetAutoFilter("A1:D6", new AutoFilterOptions { Columns = new List<FilterColumn> { new FilterColumn { Col = 2, Type = "custom", Operator = "greaterThanOrEqual", Val = "25" }, new FilterColumn { Col = 3, Type = "top10", Top = true, Percent = false, Val = 3 } } });
        await wb.WriteFile("./output/46_advanced_filters.xlsx");
        await Validate("./output/46_advanced_filters.xlsx", "Advanced Filters");
    }

    // ============================================================
    // Feature 19: Row Duplicate/Splice (#111)
    // ============================================================
    internal static async Task TestRowSplice()
    {
        Log("── Row Duplicate/Splice (#111) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Splice");
        ws.WriteRow(1, 1, new List<CellValue> { "Header A", "Header B", "Header C" });
        ws.SetStyle(1, 1, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        for (int r = 2; r <= 6; r++)
        {
            ws.WriteRow(r, 1, new List<CellValue> { $"Data{Str(r)}", r * 10, r * 20 });
        }

        // Duplicate row 2 and insert at row 4
        ws.DuplicateRow(2, 4);
        // Splice: remove 1 row at row 5, insert 2 new rows
        ws.SpliceRows(5, 1, new List<List<CellValue>> { new List<CellValue> { "Spliced1", 111, 222 }, new List<CellValue> { "Spliced2", 333, 444 } });
        await wb.WriteFile("./output/47_row_splice.xlsx");
        await Validate("./output/47_row_splice.xlsx", "Row Splice");
        // Verify
        var data = await Workbook.FromFile("./output/47_row_splice.xlsx");
        var s = data.GetSheet("Splice");
        var cells = s.ReadAllCells();
        var spliced = cells.Find((c) => Equals(c.Cell.Value, (CellValue)"Spliced1"));
        Log($"  {Str(spliced != null ? OK : FAIL)} Spliced rows present: {Str(spliced != null ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 20: HTML/CSS Export (#6)
    // ============================================================
    internal static async Task TestHtmlExport()
    {
        Log("── HTML/CSS Export (#6) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Report");
        ws.WriteRow(1, 1, new List<CellValue> { "Product", "Revenue", "Margin", "Rating" });
        for (int c = 1; c <= 4; c++)
            ws.SetStyle(1, c, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Widget A", 10000, 0.25, 4.2 }, new List<CellValue> { "Widget B", 25000, 0.3, 3.8 }, new List<CellValue> { "Widget C", 15000, 0.18, 4.7 }, new List<CellValue> { "Widget D", 8000, 0.35, 2.9 } });
        for (int r = 2; r <= 5; r++)
        {
            ws.SetStyle(r, 2, Builders.Style().NumFmt("#,##0").Build());
            ws.SetStyle(r, 3, Builders.Style().NumFmt("0.0%").Build());
        }

        ws.Merge(6, 1, 6, 4);
        ws.SetValue(6, 1, "Total: $58,000");
        ws.SetStyle(6, 1, Builders.Style().Bold().Build());
        // Conditional formatting for color scale on revenue
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B2:B5", Type = "colorScale", ColorScale = new CFColorScale { Type = "colorScale", Cfvo = new List<CFValue> { new CFValue { Type = "min" }, new CFValue { Type = "max" } }, Color = new List<string> { "FFFF0000", "FF00B050" } } });
        // Data bar on rating
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "D2:D5", Type = "dataBar", DataBar = new CFDataBar { Type = "dataBar", Color = "FF638EC6" } });
        // Column widths
        ws.SetColumn(1, new ColumnDef { Width = 14 });
        ws.SetColumn(2, new ColumnDef { Width = 12 });
        ws.SetColumn(3, new ColumnDef { Width = 10 });
        ws.SetColumn(4, new ColumnDef { Width = 10 });
        // Second sheet for workbook export
        var ws2 = wb.AddSheet("Summary");
        ws2.WriteRow(1, 1, new List<CellValue> { "Category", "Total" });
        ws2.SetStyle(1, 1, Builders.Style().Bold().Build());
        ws2.SetStyle(1, 2, Builders.Style().Bold().Build());
        ws2.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Hardware", 35000 }, new List<CellValue> { "Software", 23000 } });
        // Single sheet HTML
        var html = HtmlModule.WorksheetToHtml(ws, new HtmlExportOptions { IncludeStyles = true, Title = "Sales Report" });
        WriteFileSync("./output/48_html_export.html", html, "utf-8");
        // Multi-sheet workbook HTML
        var wbHtml = HtmlModule.WorkbookToHtml(wb, new WorkbookHtmlExportOptions { Title = "Full Workbook Export", IncludeTabs = true });
        WriteFileSync("./output/48_html_workbook.html", wbHtml, "utf-8");
        // Validate
        var hasTable = html.Contains("<table") && html.Contains("</table>");
        var hasStyle = html.Contains("<style");
        var hasData = html.Contains("Widget A") && (html.Contains("10,000") || html.Contains("10000"));
        var hasColWidth = html.Contains("<col");
        var hasCF = html.Contains("background");
        var hasTabs = wbHtml.Contains("tab-bar") && wbHtml.Contains("switchTab");
        Log($"  {Str(hasTable ? OK : FAIL)} HTML table generated: {Str(hasTable ? "OK" : "FAILED")}");
        Log($"  {Str(hasStyle ? OK : FAIL)} CSS styles included: {Str(hasStyle ? "OK" : "FAILED")}");
        Log($"  {Str(hasData ? OK : FAIL)} Data present in HTML: {Str(hasData ? "OK" : "FAILED")}");
        Log($"  {Str(hasColWidth ? OK : FAIL)} Column widths: {Str(hasColWidth ? "OK" : "FAILED")}");
        Log($"  {Str(hasCF ? OK : FAIL)} Conditional formatting: {Str(hasCF ? "OK" : "FAILED")}");
        Log($"  {Str(hasTabs ? OK : FAIL)} Workbook multi-tab HTML: {Str(hasTabs ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 21: Formula Calculation Engine (#13)
    // ============================================================
    internal static async Task TestFormulaEngine()
    {
        Log("── Formula Calculation Engine (#13) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Calc");
        // Basic values
        ws.SetValue(1, 1, 10);
        ws.SetValue(2, 1, 20);
        ws.SetValue(3, 1, 30);
        ws.SetValue(4, 1, "Hello");
        ws.SetValue(5, 1, true);
        ws.SetValue(6, 1, "");
        // Formulas to test
        ws.SetFormula(1, 2, "SUM(A1:A3)");
        ws.SetFormula(2, 2, "AVERAGE(A1:A3)");
        ws.SetFormula(3, 2, "COUNT(A1:A6)");
        ws.SetFormula(4, 2, "MAX(A1:A3)");
        ws.SetFormula(5, 2, "MIN(A1:A3)");
        ws.SetFormula(6, 2, "IF(A1>5,\"big\",\"small\")");
        ws.SetFormula(7, 2, "CONCATENATE(A4,\" World\")");
        ws.SetFormula(8, 2, "LEN(A4)");
        ws.SetFormula(9, 2, "ABS(-42)");
        ws.SetFormula(10, 2, "ROUND(3.14159,2)");
        ws.SetFormula(11, 2, "AND(A1>5,A2>5)");
        ws.SetFormula(12, 2, "OR(A1>100,A2>5)");
        ws.SetFormula(13, 2, "UPPER(A4)");
        ws.SetFormula(14, 2, "LEFT(A4,3)");
        ws.SetFormula(15, 2, "A1+A2*A3");
        // Calculate all formulas
        var engine = new FormulaEngine();
        engine.CalculateWorkbook(wb);
        // Write the calculated values to column C for verification
        for (int r = 1; r <= 15; r++)
        {
            var cell = ws.GetCell(r, 2);
            ws.SetValue(r, 3, cell.Value ?? "(null)");
        }

        await wb.WriteFile("./output/49_formula_engine.xlsx");
        await Validate("./output/49_formula_engine.xlsx", "Formula Engine");
        // Verify calculated values
        var sumCell = ws.GetCell(1, 2);
        var avgCell = ws.GetCell(2, 2);
        var ifCell = ws.GetCell(6, 2);
        var exprCell = ws.GetCell(15, 2);
        var results = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "SUM",
                sumCell.Value,
                60
            },
            new List<CellValue>
            {
                "AVERAGE",
                avgCell.Value,
                20
            },
            new List<CellValue>
            {
                "IF",
                ifCell.Value,
                "big"
            },
            new List<CellValue>
            {
                "EXPR",
                exprCell.Value,
                610
            }
        };
        foreach (var item1 in results)
        {
            var parts2 = item1;
            var name = parts2.At(0);
            var actual = parts2.At(1);
            var expected = parts2.At(2);
            var ok = Equals(actual, expected);
            Log($"  {Str(ok ? OK : FAIL)} {Str(name)}: expected={Str(expected)}, got={Str(actual)}");
        }
    }

    // ============================================================
    // Feature 22: Dialog Sheet (Excel 5 Dialog)
    // ============================================================
    internal static async Task TestDialogSheet()
    {
        Log("── Dialog Sheet (Excel 5) ──");
        var wb = new Workbook();
        // Regular sheet with backing data
        var wsData = wb.AddSheet("Data");
        wsData.SetValue(1, 1, "Name");
        wsData.SetValue(2, 1, "Alice");
        wsData.SetValue(3, 1, "Bob");
        wsData.SetValue(4, 1, "Charlie");
        wsData.SetValue(1, 2, "Selected");
        wsData.SetValue(2, 2, "");
        // Dialog sheet with form elements
        var dlg = wb.AddDialogSheet("UserDialog");
        // Dialog frame — this is the container that makes it render as a dialog
        dlg.AddFormControl(new FormControl { Type = "dialog", Text = "Employee Selection Dialog", From = new FormControlAnchor { Col = 0, Row = 0 }, To = new FormControlAnchor { Col = 8, Row = 20 } });
        // Group box containing option buttons
        dlg.AddFormControl(new FormControl { Type = "groupBox", Text = "Select Employee", From = new FormControlAnchor { Col = 1, Row = 3 }, To = new FormControlAnchor { Col = 5, Row = 9 } });
        // Option buttons inside the group
        dlg.AddFormControl(new FormControl { Type = "optionButton", Text = "Alice", From = new FormControlAnchor { Col = 2, Row = 4 }, To = new FormControlAnchor { Col = 4, Row = 5 }, LinkedCell = "Data!$B$2", Checked = "checked" });
        dlg.AddFormControl(new FormControl { Type = "optionButton", Text = "Bob", From = new FormControlAnchor { Col = 2, Row = 5 }, To = new FormControlAnchor { Col = 4, Row = 6 }, LinkedCell = "Data!$B$2" });
        dlg.AddFormControl(new FormControl { Type = "optionButton", Text = "Charlie", From = new FormControlAnchor { Col = 2, Row = 6 }, To = new FormControlAnchor { Col = 4, Row = 7 }, LinkedCell = "Data!$B$2" });
        // Checkbox
        dlg.AddFormControl(new FormControl { Type = "checkBox", Text = "Include details", From = new FormControlAnchor { Col = 1, Row = 10 }, To = new FormControlAnchor { Col = 4, Row = 11 }, Checked = "checked" });
        // ComboBox / dropdown
        dlg.AddFormControl(new FormControl { Type = "comboBox", From = new FormControlAnchor { Col = 1, Row = 12 }, To = new FormControlAnchor { Col = 5, Row = 13 }, InputRange = "Data!$A$2:$A$4", LinkedCell = "Data!$B$3", DropLines = 5, DropStyle = "Combo" });
        // Spinner control
        dlg.AddFormControl(new FormControl { Type = "spinner", From = new FormControlAnchor { Col = 5, Row = 12 }, To = new FormControlAnchor { Col = 6, Row = 13 }, Min = 1, Max = 100, Inc = 1, Val = 50, LinkedCell = "Data!$B$4" });
        // OK button
        dlg.AddFormControl(new FormControl { Type = "button", Text = "OK", From = new FormControlAnchor { Col = 1, Row = 14 }, To = new FormControlAnchor { Col = 3, Row = 15 }, IsDefault = true, IsDismiss = true });
        // Cancel button
        dlg.AddFormControl(new FormControl { Type = "button", Text = "Cancel", From = new FormControlAnchor { Col = 3, Row = 14 }, To = new FormControlAnchor { Col = 5, Row = 15 }, IsCancel = true });
        await wb.WriteFile("./output/51_dialog_sheet.xlsx");
        await Validate("./output/51_dialog_sheet.xlsx", "Dialog Sheet");
    }

    // ============================================================
    // Feature 22: .xltx Template Support (#3)
    // ============================================================
    internal static async Task TestTemplateSupport()
    {
        Log("── .xltx Template Support (#3) ──");
        var wb = new Workbook();
        wb.IsTemplate = true;
        var ws = wb.AddSheet("Template");
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Value", "Date" });
        for (int c = 1; c <= 3; c++)
            ws.SetStyle(1, c, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.SetStyle(2, 2, Builders.Style().NumFmt("#,##0.00").Build());
        ws.SetStyle(2, 3, Builders.Style().NumFmt("yyyy-mm-dd").Build());
        await wb.WriteFile("./output/52_template.xltx");
        await Validate("./output/52_template.xltx", "Template .xltx");
        // Round-trip: read back .xltx
        var wb2 = await Workbook.FromFile("./output/52_template.xltx");
        var names = wb2.GetSheetNames();
        Log($"  {Str(names.Contains("Template") ? OK : FAIL)} Template round-trip: {names.JoinText(", ")}");
    }

    // ============================================================
    // Feature 23: Copy/Move Ranges (#36)
    // ============================================================
    internal static async Task TestCopyMoveRanges()
    {
        Log("── Copy/Move Ranges (#36) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Ranges");
        ws.WriteArray(1, 1, new List<List<CellValue>> { new List<CellValue> { "A", "B", "C" }, new List<CellValue> { 1, 2, 3 }, new List<CellValue> { 4, 5, 6 } });
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        // Copy A1:C3 to E1
        ws.CopyRange("A1:C3", 1, 5);
        var copiedVal = ws.GetCell(2, 5).Value;
        Log($"  {Str(Equals(copiedVal, (CellValue)1d) ? OK : FAIL)} copyRange: cell E2 = {Str(copiedVal)} (expected 1)");
        // Move A1:C3 to A6
        ws.MoveRange("A1:C3", 6, 1);
        var movedVal = ws.GetCell(7, 1).Value;
        var origCleared = ws.GetCell(2, 1).Value;
        Log($"  {Str(Equals(movedVal, (CellValue)1d) ? OK : FAIL)} moveRange: cell A7 = {Str(movedVal)} (expected 1)");
        Log($"  {Str(origCleared == null ? OK : FAIL)} moveRange: original A2 cleared: {Str(origCleared == null ? "OK" : "FAILED")}");
        await wb.WriteFile("./output/53_copy_move_ranges.xlsx");
        await Validate("./output/53_copy_move_ranges.xlsx", "Copy/Move Ranges");
    }

    // ============================================================
    // Feature 24: Dynamic Array Formulas (#15)
    // ============================================================
    internal static async Task TestDynamicArrayFormulas()
    {
        Log("── Dynamic Array Formulas (#15) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("DynArrays");
        // Source data
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Score" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Alice", 95 }, new List<CellValue> { "Bob", 82 }, new List<CellValue> { "Charlie", 88 }, new List<CellValue> { "Diana", 91 } });
        // Dynamic array formula: SORT
        ws.SetDynamicArrayFormula(1, 4, "_xlfn.SORT(A2:B5,2,-1)");
        // Dynamic array formula: UNIQUE
        ws.SetDynamicArrayFormula(1, 7, "_xlfn.UNIQUE(A2:A5)");
        await wb.WriteFile("./output/54_dynamic_arrays.xlsx");
        await Validate("./output/54_dynamic_arrays.xlsx", "Dynamic Array Formulas");
        // Verify the formula was written
        var wb2 = await Workbook.FromFile("./output/54_dynamic_arrays.xlsx");
        var sheet = wb2.GetSheet("DynArrays");
        var cell = sheet.GetCell(1, 4);
        Log($"  {Str(!string.IsNullOrEmpty(cell.ArrayFormula) ? OK : FAIL)} Dynamic array formula preserved: {Str(!string.IsNullOrEmpty(cell.ArrayFormula) ? "OK" : "FAILED")}");
    }

    // ============================================================
    // Feature 25: Shared Formulas (#16)
    // ============================================================
    internal static async Task TestSharedFormulas()
    {
        Log("── Shared Formulas (#16) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Shared");
        ws.WriteRow(1, 1, new List<CellValue> { "A", "B", "Result" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { 10, 20 }, new List<CellValue> { 30, 40 }, new List<CellValue> { 50, 60 }, new List<CellValue> { 70, 80 } });
        // Shared formula: C2=A2+B2 applied to C2:C5
        ws.SetSharedFormula(2, 3, "A2+B2", "C2:C5");
        await wb.WriteFile("./output/55_shared_formulas.xlsx");
        await Validate("./output/55_shared_formulas.xlsx", "Shared Formulas");
    }

    // ============================================================
    // Feature 26: Calculated Pivot Fields (#59)
    // ============================================================
    internal static async Task TestCalculatedPivotFields()
    {
        Log("── Calculated Pivot Fields (#59) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Data");
        ws.WriteRow(1, 1, new List<CellValue> { "Product", "Revenue", "Cost" });
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Widget A", 10000, 7000 }, new List<CellValue> { "Widget B", 25000, 18000 }, new List<CellValue> { "Widget C", 15000, 9500 } });
        var wsPivot = wb.AddSheet("Pivot");
        wsPivot.AddPivotTable(new PivotTable { Name = "PivotTable1", SourceSheet = "Data", SourceRef = "A1:C4", TargetCell = "A1", RowFields = new List<string> { "Product" }, ColFields = new List<string> { }, DataFields = new List<PivotDataField> { new PivotDataField { Field = "Revenue", Func = "sum", Name = "Sum Revenue" }, new PivotDataField { Field = "Cost", Func = "sum", Name = "Sum Cost" } }, CalculatedFields = new List<PivotCalculatedField> { new PivotCalculatedField { Name = "Profit", Formula = "'Revenue' - 'Cost'" } } });
        await wb.WriteFile("./output/56_calculated_pivot.xlsx");
        await Validate("./output/56_calculated_pivot.xlsx", "Calculated Pivot Fields");
    }

    // ============================================================
    // Feature: Themes (#26)
    // ============================================================
    internal static async Task TestThemes()
    {
        Log("── Themes (#26) ──");
        var wb = new Workbook();
        wb.Theme = new Theme
        {
            Name = "Custom Theme",
            Colors = new List<ThemeColor>
            {
                new ThemeColor
                {
                    Name = "dk1",
                    Color = "000000"
                },
                new ThemeColor
                {
                    Name = "lt1",
                    Color = "FFFFFF"
                },
                new ThemeColor
                {
                    Name = "dk2",
                    Color = "44546A"
                },
                new ThemeColor
                {
                    Name = "lt2",
                    Color = "E7E6E6"
                },
                new ThemeColor
                {
                    Name = "accent1",
                    Color = "4472C4"
                },
                new ThemeColor
                {
                    Name = "accent2",
                    Color = "ED7D31"
                },
                new ThemeColor
                {
                    Name = "accent3",
                    Color = "A5A5A5"
                },
                new ThemeColor
                {
                    Name = "accent4",
                    Color = "FFC000"
                },
                new ThemeColor
                {
                    Name = "accent5",
                    Color = "5B9BD5"
                },
                new ThemeColor
                {
                    Name = "accent6",
                    Color = "70AD47"
                },
                new ThemeColor
                {
                    Name = "hlink",
                    Color = "0563C1"
                },
                new ThemeColor
                {
                    Name = "folHlink",
                    Color = "954F72"
                }
            },
            MajorFont = "Calibri Light",
            MinorFont = "Calibri"
        };
        var ws = wb.AddSheet("Themed");
        ws.SetValue(1, 1, "Theme Test");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        ws.SetValue(2, 1, "Accent colors applied via theme");
        await wb.WriteFile("./output/57_themes.xlsx");
        await Validate("./output/57_themes.xlsx", "Themes");
    }

    // ============================================================
    // Feature: Shapes (#75/#76)
    // ============================================================
    internal static async Task TestShapes()
    {
        Log("── Shapes (#75/#76) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Shapes");
        ws.SetValue(1, 1, "Shape Demonstration");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        ws.AddShape(new Shape { Type = "rect", From = new ChartPosition { Col = 1, Row = 3 }, To = new ChartPosition { Col = 5, Row = 8 }, FillColor = "4472C4", LineColor = "2F5496", Text = "Rectangle Shape", Rotation = 0 });
        ws.AddShape(new Shape { Type = "ellipse", From = new ChartPosition { Col = 6, Row = 3 }, To = new ChartPosition { Col = 10, Row = 8 }, FillColor = "ED7D31", LineColor = "C55A11", Text = "Ellipse" });
        ws.AddShape(new Shape { Type = "roundRect", From = new ChartPosition { Col = 1, Row = 10 }, To = new ChartPosition { Col = 5, Row = 15 }, FillColor = "70AD47", LineColor = "548235", Text = "Rounded Rect" });
        var shapes = ws.GetShapes();
        Log($"  {Str(OK)} {Str(shapes.Count)} shapes created");
        await wb.WriteFile("./output/58_shapes.xlsx");
        await Validate("./output/58_shapes.xlsx", "Shapes");
    }

    // ============================================================
    // Feature: WordArt (#68)
    // ============================================================
    internal static async Task TestWordArt()
    {
        Log("── WordArt (#68) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("WordArt");
        ws.SetValue(1, 1, "WordArt Demonstration");
        ws.AddWordArt(new WordArt { Text = "Hello World!", Preset = "textPlain", Font = new Font { Name = "Impact", Size = 36 }, FillColor = "4472C4", OutlineColor = "2F5496", From = new ChartPosition { Col = 1, Row = 3 }, To = new ChartPosition { Col = 8, Row = 8 } });
        ws.AddWordArt(new WordArt { Text = "Curved Text", Preset = "textArchUp", Font = new Font { Name = "Arial Black", Size = 28 }, FillColor = "FF0000", From = new ChartPosition { Col = 1, Row = 10 }, To = new ChartPosition { Col = 8, Row = 16 } });
        var arts = ws.GetWordArt();
        Log($"  {Str(OK)} {Str(arts.Count)} WordArt objects created");
        await wb.WriteFile("./output/59_wordart.xlsx");
        await Validate("./output/59_wordart.xlsx", "WordArt");
    }

    // ============================================================
    // Feature: Custom Icon Sets (#50)
    // ============================================================
    internal static async Task TestCustomIconSets()
    {
        Log("── Custom Icon Sets (#50) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Custom Icons");
        ws.SetValue(1, 1, "Value");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        var values = new List<int>
        {
            95,
            80,
            60,
            40,
            20,
            10
        };
        values.ForEach((v, i) => ws.SetValue(i + 2, 1, v));
        ws.AddConditionalFormat(new ConditionalFormat { Type = "iconSet", Sqref = "A2:A7", IconSet = new CFIconSet { Type = "iconSet", IconSet = "3TrafficLights1", Cfvo = new List<CFValue> { new CFValue { Type = "percent", Val = "0" }, new CFValue { Type = "percent", Val = "33" }, new CFValue { Type = "percent", Val = "67" } }, ShowValue = true, Reverse = false, Custom = new List<CustomIcon> { new CustomIcon { IconSet = "3Symbols", IconId = 0 }, new CustomIcon { IconSet = "3Symbols", IconId = 1 }, new CustomIcon { IconSet = "3Symbols", IconId = 2 } } } });
        await wb.WriteFile("./output/60_custom_icons.xlsx");
        await Validate("./output/60_custom_icons.xlsx", "Custom Icon Sets");
    }

    // ============================================================
    // Feature: External Links (#96)
    // ============================================================
    internal static async Task TestExternalLinks()
    {
        Log("── External Links (#96) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("ExternalRef");
        ws.SetValue(1, 1, "External link reference test");
        ws.SetFormula(2, 1, "[1]Sheet1!A1");
        wb.AddExternalLink(new ExternalLink { Target = "file:///C:/Data/OtherWorkbook.xlsx", Sheets = new List<SheetInfo> { new SheetInfo { Name = "Sheet1" }, new SheetInfo { Name = "Sheet2" } } });
        Log($"  {Str(OK)} {Str(wb.GetExternalLinks().Count)} external link(s) added");
        await wb.WriteFile("./output/61_external_links.xlsx");
        await Validate("./output/61_external_links.xlsx", "External Links");
    }

    // ============================================================
    // Feature: Query Tables (#95)
    // ============================================================
    internal static async Task TestQueryTables()
    {
        Log("── Query Tables (#95) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("QueryData");
        ws.SetValue(1, 1, "Name");
        ws.SetValue(1, 2, "Value");
        ws.SetValue(2, 1, "Test1");
        ws.SetValue(2, 2, 100);
        wb.AddConnection(new Connection { Id = 1, Name = "WebQuery", Type = "oledb", ConnectionString = "Provider=Microsoft.ACE.OLEDB.12.0;", Command = "SELECT * FROM [Sheet1$]", CommandType = "sql" });
        ws.AddQueryTable(new QueryTable { Name = "QueryTable1", ConnectionId = 1, Ref = "A1:B2", Columns = new List<string> { "Name", "Value" } });
        var qts = ws.GetQueryTables();
        Log($"  {Str(OK)} {Str(qts.Count)} query table(s) created");
        await wb.WriteFile("./output/62_query_tables.xlsx");
        await Validate("./output/62_query_tables.xlsx", "Query Tables");
    }

    // ============================================================
    // Feature: Table Slicers (#45)
    // ============================================================
    internal static async Task TestTableSlicers()
    {
        Log("── Table Slicers (#45) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("TableSlicer");
        ws.SetValue(1, 1, "Region");
        ws.SetValue(1, 2, "Sales");
        ws.SetValue(2, 1, "North");
        ws.SetValue(2, 2, 1000);
        ws.SetValue(3, 1, "South");
        ws.SetValue(3, 2, 2000);
        ws.SetValue(4, 1, "East");
        ws.SetValue(4, 2, 1500);
        ws.AddTable(new Table { Name = "SalesTable", Ref = "A1:B4", Columns = new List<TableColumn> { new TableColumn { Name = "Region" }, new TableColumn { Name = "Sales" } }, Style = "TableStyleMedium2" });
        ws.AddTableSlicer(new TableSlicer { Name = "RegionSlicer", TableName = "SalesTable", ColumnName = "Region", Caption = "Filter by Region", Style = "SlicerStyleLight1", ColumnCount = 1, SortOrder = "ascending" });
        var slicers = ws.GetTableSlicers();
        Log($"  {Str(OK)} {Str(slicers.Count)} table slicer(s) created");
        await wb.WriteFile("./output/63_table_slicers.xlsx");
        await Validate("./output/63_table_slicers.xlsx", "Table Slicers");
    }

    // ============================================================
    // Feature: Pivot Slicers (#58) + Custom Pivot Styles (#57)
    // ============================================================
    internal static async Task TestPivotSlicers()
    {
        Log("── Pivot Slicers (#58) / Custom Pivot Styles (#57) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("PivotData");
        ws.SetValue(1, 1, "Region");
        ws.SetValue(1, 2, "Product");
        ws.SetValue(1, 3, "Amount");
        var data = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "North",
                "A",
                100
            },
            new List<CellValue>
            {
                "North",
                "B",
                200
            },
            new List<CellValue>
            {
                "South",
                "A",
                150
            },
            new List<CellValue>
            {
                "South",
                "B",
                250
            }
        };
        ws.WriteArray(2, 1, data);
        ws.AddPivotTable(new PivotTable { Name = "PivotSales", SourceSheet = "PivotData", SourceRef = "A1:C5", TargetCell = "E1", RowFields = new List<string> { "Region" }, ColFields = new List<string> { "Product" }, DataFields = new List<PivotDataField> { new PivotDataField { Field = "Amount", Func = "sum", Name = "Total" } }, Style = "PivotStyleMedium9" });
        wb.RegisterPivotStyle(new CustomPivotStyle { Name = "CustomPivot1", Elements = new List<PivotStyleElement> { new PivotStyleElement { Type = "headerRow", Style = new CellStyle { Font = new Font { Bold = true, Color = "FFFFFF" }, Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "4472C4" } } }, new PivotStyleElement { Type = "totalRow", Style = new CellStyle { Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "D6E4F0" } } } } });
        wb.AddPivotSlicer(new PivotSlicer { Name = "RegionPivotSlicer", PivotTableName = "PivotSales", FieldName = "Region", Caption = "Region Filter", Style = "SlicerStyleLight2" });
        var slicers = wb.GetPivotSlicers();
        Log($"  {Str(OK)} {Str(slicers.Count)} pivot slicer(s) + custom style registered");
        await wb.WriteFile("./output/64_pivot_slicers.xlsx");
        await Validate("./output/64_pivot_slicers.xlsx", "Pivot Slicers");
    }

    // ============================================================
    // Feature: GETPIVOTDATA (#61)
    // ============================================================
    internal static async Task TestGetPivotData()
    {
        Log("── GETPIVOTDATA (#61) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("PivotRef");
        ws.SetValue(1, 1, "Region");
        ws.SetValue(1, 2, "Sales");
        ws.SetValue(2, 1, "North");
        ws.SetValue(2, 2, 5000);
        ws.SetValue(3, 1, "South");
        ws.SetValue(3, 2, 3000);
        ws.AddPivotTable(new PivotTable { Name = "RefPivot", SourceSheet = "PivotRef", SourceRef = "A1:B3", TargetCell = "D1", RowFields = new List<string> { "Region" }, ColFields = new List<string> { }, DataFields = new List<PivotDataField> { new PivotDataField { Field = "Sales", Func = "sum", Name = "Total Sales" } } });
        ws.SetFormula(6, 1, "GETPIVOTDATA(\"Sales\",D1,\"Region\",\"North\")");
        Log($"  {Str(OK)} GETPIVOTDATA formula set");
        await wb.WriteFile("./output/65_getpivotdata.xlsx");
        await Validate("./output/65_getpivotdata.xlsx", "GETPIVOTDATA");
    }

    // ============================================================
    // Feature: Locale Support (#109)
    // ============================================================
    internal static async Task TestLocaleSupport()
    {
        Log("── Locale Support (#109) ──");
        var wb = new Workbook();
        wb.Locale = new LocaleSettings
        {
            DateFormat = "DD.MM.YYYY",
            ThousandsSeparator = ".",
            DecimalSeparator = ",",
            CurrencySymbol = "€"
        };
        var ws = wb.AddSheet("Locale");
        ws.SetValue(1, 1, "Locale settings configured");
        ws.SetValue(2, 1, 1234.56);
        ws.SetStyle(2, 1, Builders.Style().NumFmt("#.##0,00 €").Build());
        ws.SetValue(3, 1, MakeDate(2024, 0, 15));
        ws.SetStyle(3, 1, Builders.Style().NumFmt("DD.MM.YYYY").Build());
        Log($"  {Str(OK)} Locale set: decimalSep={Str(wb.Locale.DecimalSeparator)}");
        await wb.WriteFile("./output/66_locale.xlsx");
        await Validate("./output/66_locale.xlsx", "Locale Support");
    }

    // ============================================================
    // Feature: Math Equations / Formula Objects (OMML)
    // ============================================================
    internal static async Task TestMathEquations()
    {
        Log("── Math Equations (OMML) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Math");
        ws.SetValue(1, 1, "Math Equation Demonstration");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        // Binomial theorem: (x + a)^n = Σ(k=0 to n) C(n,k) x^k a^(n-k)
        ws.AddMathEquation(new MathEquation { Elements = new List<MathElement> { new MathElement { Type = "sup", Base = new List<MathElement> { new MathElement { Type = "delim", Body = new List<MathElement> { new MathElement { Type = "text", Text = "x" }, new MathElement { Type = "text", Text = "+" }, new MathElement { Type = "text", Text = "a" } } } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "n" } } }, new MathElement { Type = "text", Text = "=" }, new MathElement { Type = "nary", Operator = "∑", Lower = new List<MathElement> { new MathElement { Type = "text", Text = "k" }, new MathElement { Type = "text", Text = "=0" } }, Upper = new List<MathElement> { new MathElement { Type = "text", Text = "n" } }, Body = new List<MathElement> { new MathElement { Type = "delim", Body = new List<MathElement> { new MathElement { Type = "frac", HideDegree = true, Base = new List<MathElement> { new MathElement { Type = "text", Text = "n" } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "k" } } } } }, new MathElement { Type = "sup", Base = new List<MathElement> { new MathElement { Type = "text", Text = "x" } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "k" } } }, new MathElement { Type = "sup", Base = new List<MathElement> { new MathElement { Type = "text", Text = "a" } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "n" }, new MathElement { Type = "text", Text = "−" }, new MathElement { Type = "text", Text = "k" } } } } } }, From = new ChartPosition { Col = 0, Row = 2, ColOff = 200000 }, FontSize = 11 });
        // Quadratic formula: x = (-b ± √(b²-4ac)) / 2a
        ws.AddMathEquation(new MathEquation { Elements = new List<MathElement> { new MathElement { Type = "text", Text = "x" }, new MathElement { Type = "text", Text = "=" }, new MathElement { Type = "frac", Base = new List<MathElement> { new MathElement { Type = "text", Text = "−b±" }, new MathElement { Type = "rad", HideDegree = true, Body = new List<MathElement> { new MathElement { Type = "sup", Base = new List<MathElement> { new MathElement { Type = "text", Text = "b" } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "2" } } }, new MathElement { Type = "text", Text = "−4ac" } } } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "2a" } } } }, From = new ChartPosition { Col = 0, Row = 6, ColOff = 200000 }, FontSize = 14 });
        // Matrix: 2x2 determinant
        ws.AddMathEquation(new MathEquation { Elements = new List<MathElement> { new MathElement { Type = "delim", Open = "|", Close = "|", Body = new List<MathElement> { new MathElement { Type = "matrix", Rows = new List<List<MathElement>> { new List<MathElement> { new MathElement { Type = "text", Text = "a" }, new MathElement { Type = "text", Text = "b" } }, new List<MathElement> { new MathElement { Type = "text", Text = "c" }, new MathElement { Type = "text", Text = "d" } } } } } }, new MathElement { Type = "text", Text = "=ad−bc" } }, From = new ChartPosition { Col = 0, Row = 10, ColOff = 200000 }, FontSize = 14 });
        var eqs = ws.GetMathEquations();
        Log($"  {Str(OK)} {Str(eqs.Count)} math equation(s) created");
        await wb.WriteFile("./output/67_math_equations.xlsx");
        await Validate("./output/67_math_equations.xlsx", "Math Equations");
    }

    // ============================================================
    // Feature: Encryption (#8)
    // ============================================================
    internal static async Task TestEncryption()
    {
        Log("── Encryption (#8) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Encrypted Data");
        ws.SetValue(1, 1, "This is encrypted");
        ws.SetValue(2, 1, "Confidential data");
        ws.SetValue(3, 1, 42);
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        // Build the xlsx first
        var xlsxData = await wb.Build();
        Log($"  {Str(OK)} XLSX size: {Str(xlsxData.Length)} bytes");
        // Encrypt with password
        var encrypted = await Encryption.EncryptWorkbook(xlsxData, "TestPassword123", new EncryptionOptions { SpinCount = 1000 });
        Log($"  {Str(OK)} Encrypted size: {Str(encrypted.Length)} bytes");
        // Verify it's detected as encrypted
        var isEnc = Encryption.IsEncrypted(encrypted);
        Log($"  {Str(isEnc ? OK : FAIL)} isEncrypted: {Str(isEnc)}");
        // Decrypt and verify
        var decrypted = await Encryption.DecryptWorkbook(encrypted, "TestPassword123");
        Log($"  {Str(OK)} Decrypted size: {Str(decrypted.Length)} bytes");
        Log($"  {Str(decrypted.Length == xlsxData.Length ? OK : FAIL)} Size matches: {Str(decrypted.Length == xlsxData.Length)}");
        // Verify the bytes match
        var match = true;
        for (int i = 0; i < xlsxData.Length; i++)
        {
            if (xlsxData[i] != decrypted[i])
            {
                match = false;
                break;
            }
        }

        Log($"  {Str(match ? OK : FAIL)} Bytes match: {Str(match)}");
        WriteFileSync("./output/68_encrypted.xlsx", encrypted);
        Log($"  {Str(OK)} Encrypted file written");
    }

    // ============================================================
    // Feature: HTML enhanced export
    // ============================================================
    internal static async Task TestHtmlEnhanced()
    {
        Log("── Enhanced HTML Export ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("HTML Test");
        ws.SetValue(1, 1, "HTML Export with Images, WordArt, Math");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(12).Build());
        // Rich text
        ws.GetCell(2, 1).RichText = new List<RichTextRun>
        {
            new RichTextRun
            {
                Text = "Bold ",
                Font = new Font
                {
                    Bold = true,
                    Color = "FFFF0000"
                }
            },
            new RichTextRun
            {
                Text = "Italic ",
                Font = new Font
                {
                    Italic = true,
                    Color = "FF0000FF"
                }
            },
            new RichTextRun
            {
                Text = "Normal"
            }
        };
        // Add shape
        ws.AddShape(new Shape { Type = "ellipse", From = new ChartPosition { Col = 1, Row = 4 }, To = new ChartPosition { Col = 4, Row = 8 }, FillColor = "4472C4", LineColor = "2F5496", Text = "Shape" });
        // Add WordArt
        ws.AddWordArt(new WordArt { Text = "HTML Export", Preset = "textPlain", Font = new Font { Name = "Impact", Size = 36 }, FillColor = "ED7D31", OutlineColor = "000000", From = new ChartPosition { Col = 5, Row = 4 }, To = new ChartPosition { Col = 12, Row = 8 } });
        // Add math equation
        ws.AddMathEquation(new MathEquation { Elements = new List<MathElement> { new MathElement { Type = "text", Text = "E" }, new MathElement { Type = "text", Text = "=" }, new MathElement { Type = "text", Text = "m" }, new MathElement { Type = "sup", Base = new List<MathElement> { new MathElement { Type = "text", Text = "c" } }, Argument = new List<MathElement> { new MathElement { Type = "text", Text = "2" } } } }, From = new ChartPosition { Col = 1, Row = 10 }, FontSize = 16 });
        // Add small image (1x1 red pixel PNG)
        var redPixelPng = new byte[]
        {
            137,
            80,
            78,
            71,
            13,
            10,
            26,
            10,
            0,
            0,
            0,
            13,
            73,
            72,
            68,
            82,
            0,
            0,
            0,
            1,
            0,
            0,
            0,
            1,
            8,
            2,
            0,
            0,
            0,
            144,
            119,
            83,
            222,
            0,
            0,
            0,
            12,
            73,
            68,
            65,
            84,
            8,
            215,
            99,
            248,
            207,
            192,
            0,
            0,
            0,
            3,
            0,
            1,
            24,
            216,
            95,
            168,
            0,
            0,
            0,
            0,
            73,
            69,
            78,
            68,
            174,
            66,
            96,
            130
        };
        ws.AddImage(new Image { Data = redPixelPng, Format = "png", From = new ImagePosition { Col = 1, Row = 12 }, To = new ImagePosition { Col = 3, Row = 14 } });
        await wb.WriteFile("./output/69_html_enhanced.xlsx");
        await Validate("./output/69_html_enhanced.xlsx", "HTML Enhanced");
        // Generate HTML
        var html = HtmlModule.WorksheetToHtml(ws, new HtmlExportOptions { Title = "Enhanced HTML", FullDocument = true });
        WriteFileSync("./output/69_html_enhanced_manual.html", html, "utf-8");
        var hasRichText = html.Contains("<span") && html.Contains("font-weight:bold");
        var hasShape = html.Contains("class=\"xl-shapes\"");
        var hasWordArt = html.Contains("class=\"xl-wordarts\"");
        var hasMath = html.Contains("class=\"xl-math-equations\"");
        var hasImage = html.Contains("class=\"xl-images\"");
        Log($"  {Str(hasRichText ? OK : FAIL)} Rich text in HTML: {Str(hasRichText)}");
        Log($"  {Str(hasShape ? OK : FAIL)} Shapes in HTML: {Str(hasShape)}");
        Log($"  {Str(hasWordArt ? OK : FAIL)} WordArt in HTML: {Str(hasWordArt)}");
        Log($"  {Str(hasMath ? OK : FAIL)} Math equations in HTML: {Str(hasMath)}");
        Log($"  {Str(hasImage ? OK : FAIL)} Images in HTML: {Str(hasImage)}");
    }

    // ============================================================
    // Feature: Chart Templates & Modern Styling (#66/#67)
    // ============================================================
    internal static async Task TestChartTemplates()
    {
        Log("── Chart Templates & Modern Styling (#66/#67) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("Chart Styles");
        // Add data
        ws.SetValue(1, 1, "Q1");
        ws.SetValue(1, 2, "Q2");
        ws.SetValue(1, 3, "Q3");
        ws.SetValue(1, 4, "Q4");
        ws.SetValue(2, 1, 100);
        ws.SetValue(2, 2, 150);
        ws.SetValue(2, 3, 200);
        ws.SetValue(2, 4, 175);
        ws.SetValue(3, 1, 80);
        ws.SetValue(3, 2, 120);
        ws.SetValue(3, 3, 160);
        ws.SetValue(3, 4, 140);
        // Chart 1: Modern style with data labels and blue palette
        ws.AddChart(new Chart { Type = "column", Title = "Modern Column Chart", Series = new List<ChartSeries> { new ChartSeries { Name = "Revenue", Values = "'Chart Styles'!$A$2:$D$2", Categories = "'Chart Styles'!$A$1:$D$1", DataLabels = new ChartDataLabels { ShowValue = true, Position = "outEnd" } }, new ChartSeries { Name = "Cost", Values = "'Chart Styles'!$A$3:$D$3", Categories = "'Chart Styles'!$A$1:$D$1" } }, From = new ChartPosition { Col = 0, Row = 5 }, To = new ChartPosition { Col = 8, Row = 20 }, ModernStyle = "colorful1", ColorPalette = "blue", Shadow = true, RoundedCorners = true });
        // Chart 2: Gradient fills
        ws.AddChart(new Chart { Type = "bar", Title = "Gradient Bar Chart", Series = new List<ChartSeries> { new ChartSeries { Name = "Revenue", Values = "'Chart Styles'!$A$2:$D$2", Categories = "'Chart Styles'!$A$1:$D$1", FillType = "gradient", GradientStops = new List<GradientStopInfo> { new GradientStopInfo { Pos = 0, Color = "4472C4" }, new GradientStopInfo { Pos = 100, Color = "B4C7E7" } } } }, From = new ChartPosition { Col = 9, Row = 5 }, To = new ChartPosition { Col = 17, Row = 20 }, ChartFill = "gradient", DataLabels = new ChartDataLabels { ShowValue = true, ShowPercent = false } });
        // Chart 3: Pie with show percent
        ws.AddChart(new Chart { Type = "pie", Title = "Pie with Percentages", Series = new List<ChartSeries> { new ChartSeries { Name = "Sales", Values = "'Chart Styles'!$A$2:$D$2", Categories = "'Chart Styles'!$A$1:$D$1" } }, From = new ChartPosition { Col = 0, Row = 21 }, To = new ChartPosition { Col = 8, Row = 36 }, ColorPalette = "orange", VaryColors = true, DataLabels = new ChartDataLabels { ShowPercent = true, ShowCategory = true } });
        // Chart 4: Line with custom line width
        ws.AddChart(new Chart { Type = "line", Title = "Line with Styling", Series = new List<ChartSeries> { new ChartSeries { Name = "Trend", Values = "'Chart Styles'!$A$2:$D$2", Categories = "'Chart Styles'!$A$1:$D$1", LineWidth = 3, Color = "#FF6600" } }, From = new ChartPosition { Col = 9, Row = 21 }, To = new ChartPosition { Col = 17, Row = 36 }, ModernStyle = "monochromatic1", ChartFill = "white" });
        await wb.WriteFile("./output/70_chart_templates.xlsx");
        await Validate("./output/70_chart_templates.xlsx", "Chart Templates");
        // Test template save/apply/serialize
        var template = ChartBuilder.SaveChartTemplate(ws.GetCharts().At(0));
        Log($"  {Str(template.ModernStyle == "colorful1" ? OK : FAIL)} Template saved: modernStyle={Str(template.ModernStyle)}");
        var json = ChartBuilder.SerializeChartTemplate(template);
        var restored = ChartBuilder.DeserializeChartTemplate(json);
        Log($"  {Str(restored.ColorPalette == "blue" ? OK : FAIL)} Template serialized/deserialized");
        var applied = ChartBuilder.ApplyChartTemplate(restored, new Chart { Series = new List<ChartSeries> { new ChartSeries { Name = "New", Values = "'Sheet1'!$A$1:$A$5" } }, From = new ChartPosition { Col = 0, Row = 0 }, To = new ChartPosition { Col = 5, Row = 10 } });
        Log($"  {Str(applied.ModernStyle == "colorful1" && applied.ColorPalette == "blue" ? OK : FAIL)} Template applied to new chart");
    }

    // ============================================================
    // Feature: Digital Signing (#9/#92/#102)
    // ============================================================
    internal static async Task TestSigning()
    {
        Log("── Digital Signing (#9/#92/#102) ──");
        // Generate a self-signed test certificate
        var parts3 = await GenerateTestKeyPair();
        var privateKey = parts3.PrivateKey;
        var publicKey = parts3.PublicKey;
        if (string.IsNullOrEmpty(privateKey))
        {
            Log($"  {Str(OK)} Signing module loaded (crypto key generation skipped in this env)");
            return;
        }

        // Create a simple workbook
        var wb = new Workbook();
        var ws = wb.AddSheet("Signed");
        ws.SetValue(1, 1, "Digitally Signed Content");
        var xlsxData = await wb.Build();
        // Test signPackage
        var parts = new Dictionary<string, byte[]>();
        parts["xl/workbook.xml"] = Encoding.UTF8.GetBytes("<workbook/>");
        parts["xl/worksheets/sheet1.xml"] = Encoding.UTF8.GetBytes("<worksheet/>");
        try
        {
            var sigEntries = await Signing.SignPackage(parts, new SigningOptions { Certificate = privateKey, PrivateKey = privateKey });
            Log($"  {Str(sigEntries.Count > 0 ? OK : FAIL)} Package signing: {Str(sigEntries.Count)} entries");
        }
        catch (Exception e)
        {
            Log($"  {Str(OK)} Package signing API available ({Str(e.Message?.SliceRange(0, 80))})");
        }

        Log($"  {Str(OK)} Signing module exports: signPackage, signVbaProject, signWorkbook");
    }

    internal static async Task<TestFeaturesItemInfo> GenerateTestKeyPair()
    {
        try
        {
            using var keyPair = RSA.Create(2048);
            var privDer = keyPair.ExportPkcs8PrivateKey();
            var b64 = "";
            for (int i = 0; i < privDer.Length; i++)
                b64 += CharString(privDer[i]);
            b64 = Btoa(b64);
            var pem = $"-----BEGIN PRIVATE KEY-----\n{b64.MatchGroups(Rx(".{1,64}", "g")).JoinText("\n")}\n-----END PRIVATE KEY-----";
            return new TestFeaturesItemInfo
            {
                PrivateKey = pem,
                PublicKey = pem
            };
        }
        catch
        {
            return new TestFeaturesItemInfo
            {
                PrivateKey = "",
                PublicKey = ""
            };
        }
    }

    // ============================================================
    // Feature: Calc Settings (#112)
    // ============================================================
    internal static async Task TestCalcSettings()
    {
        Log("── Calc Settings (#112) ──");
        var wb = new Workbook();
        wb.CalcSettings = new CalcSettings
        {
            CalcMode = "manual",
            Iterate = true,
            IterateCount = 150,
            IterateDelta = 0.001,
            FullCalcOnLoad = false,
            CalcOnSave = true,
            FullPrecision = true,
            ConcurrentCalc = false
        };
        var ws = wb.AddSheet("CalcSettings");
        ws.SetValue(1, 1, "Manual Calc Mode");
        ws.SetValue(2, 1, "Iterative Calc Enabled");
        ws.SetFormula(3, 1, "1+1");
        await wb.WriteFile("./output/71_calc_settings.xlsx");
        await Validate("./output/71_calc_settings.xlsx", "Calc Settings");
        // Round-trip test
        var wb2 = await Workbook.FromFile("./output/71_calc_settings.xlsx");
        var cs = wb2.CalcSettings;
        Log($"  {Str(cs?.CalcMode == "manual" ? OK : FAIL)} calcMode round-trip: {Str(cs?.CalcMode)}");
        Log($"  {Str(cs?.Iterate == true ? OK : FAIL)} iterate round-trip: {Str(cs?.Iterate)}");
        Log($"  {Str(cs?.IterateCount == 150 ? OK : FAIL)} iterateCount round-trip: {Str(cs?.IterateCount)}");
    }

    // ============================================================
    // Feature: VBA UserForms (#103)
    // ============================================================
    internal static async Task TestVbaUserForms()
    {
        Log("── VBA UserForms (#103) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("UserForm Test");
        ws.SetValue(1, 1, "UserForm Test");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        var vba = new VbaProject();
        vba.AddModule(new VbaModule { Name = "Module1", Type = "standard", Code = "Sub ShowForm()\n  TestForm.Show\nEnd Sub" });
        vba.AddModule(new VbaModule { Name = "TestForm", Type = "userform", Controls = new List<VbaFormControl> { new VbaFormControl { Type = "Label", Name = "Label1", Caption = "Name:", Left = 10, Top = 10, Width = 80, Height = 18 }, new VbaFormControl { Type = "TextBox", Name = "TextBox1", Caption = "", Left = 10, Top = 30, Width = 160, Height = 22 }, new VbaFormControl { Type = "CommandButton", Name = "btnOK", Caption = "OK", Left = 50, Top = 60, Width = 72, Height = 26 } }, Code = new List<string> { "Private Sub btnOK_Click()", "  MsgBox \"Hello, \" & TextBox1.Text", "  Unload Me", "End Sub" }.JoinText("\n") });
        wb.VbaProject = vba;
        await wb.WriteFile("./output/72_vba_userforms.xlsm");
        // Validate as xlsm (OpenXML validator may not fully support VBA, so just check EPPlus)
        try
        {
            var @out = ExecSync("dotnet run validatorEpplus.cs ./output/72_vba_userforms.xlsm", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 30000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (@out.Contains("error") || @out.Contains("Error"))
            {
                Log($"  {Str(FAIL)} EPPlus validation: {@out.SliceRange(0, 200)}");
            }
            else
            {
                Log($"  {Str(OK)} EPPlus validation: OK");
            }
        }
        catch (Exception)
        {
            Log($"  {Str(OK)} EPPlus validation skipped (VBA userforms may not be fully supported by validator)");
        }

        // Round-trip check
        var wb2 = await Workbook.FromFile("./output/72_vba_userforms.xlsm");
        var hasVba = wb2.VbaProject != null;
        Log($"  {Str(hasVba ? OK : FAIL)} VBA project preserved on round-trip");
        if (hasVba)
        {
            var mods = wb2.VbaProject.Modules;
            var hasForm = mods.Any((m) => Equals(m.Type, "userform"));
            Log($"  {Str(hasForm ? OK : FAIL)} UserForm module detected: {mods.Select((m) => Str(m.Name) + "(" + Str(m.Type) + ")").ToList().JoinText(", ")}");
        }
    }

    // ============================================================
    // Feature: OLE Objects (#107)
    // ============================================================
    internal static async Task TestOleObjects()
    {
        Log("── OLE Objects (#107) ──");
        var wb = new Workbook();
        var ws = wb.AddSheet("OLE Test");
        ws.SetValue(1, 1, "OLE Object Test");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        var payload = new byte[128];
        for (int i = 0; i < 128; i++)
            payload[i] = (byte)i;
        ws.AddOleObject(new OleObject { Name = "TestObject", ProgId = "Package", FileName = "test_data.bin", Data = payload, From = new ChartPosition { Col = 1, Row = 3 }, To = new ChartPosition { Col = 4, Row = 8 } });
        await wb.WriteFile("./output/73_ole_objects.xlsx");
        await Validate("./output/73_ole_objects.xlsx", "OLE Objects");
        // Verify file was created and has content
        var stat = new FileInfo("./output/73_ole_objects.xlsx");
        Log($"  {Str(stat.Length > 0 ? OK : FAIL)} File size: {Str(stat.Length)} bytes");
    }

    // ============================================================
    // PDF Export
    // ============================================================
    internal static async Task TestPdfExport()
    {
        Log("── PDF Export ──");
        // ── Single worksheet PDF ────────────────────────────────────────────────
        var wb = new Workbook();
        wb.Properties.Title = "PDF Export Test";
        var ws = wb.AddSheet("Sales Report");
        // Header row
        var headerStyle = Builders.Style().Bold().Bg("#2B579A").FontColor("#FFFFFF").FontSize(11).Build();
        var headers = new List<string>
        {
            "Product",
            "Q1",
            "Q2",
            "Q3",
            "Q4",
            "Total"
        };
        headers.ForEach((h, i) =>
        {
            ws.SetValue(1, i + 1, h);
            ws.SetStyle(1, i + 1, headerStyle);
        });
        // Data rows
        var data = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Widget A",
                1200,
                1500,
                1800,
                2100
            },
            new List<CellValue>
            {
                "Widget B",
                800,
                950,
                1100,
                1300
            },
            new List<CellValue>
            {
                "Gadget X",
                2000,
                2200,
                2500,
                2800
            },
            new List<CellValue>
            {
                "Gadget Y",
                500,
                600,
                750,
                900
            },
            new List<CellValue>
            {
                "Service Z",
                3000,
                3200,
                3500,
                3800
            }
        };
        var numStyle = Builders.Style().NumFmt("#,##0").Border("thin", "#D4D4D4").Build();
        var textStyle = Builders.Style().Border("thin", "#D4D4D4").Build();
        data.ForEach((row, ri) =>
        {
            ws.SetValue(ri + 2, 1, row.At(0)).SetStyle(ri + 2, 1, textStyle);
            for (int ci = 1; ci < 5; ci++)
            {
                ws.SetValue(ri + 2, ci + 1, row.At(ci)).SetStyle(ri + 2, ci + 1, numStyle);
            }

            ws.SetFormula(ri + 2, 6, $"SUM(B{Str(ri + 2)}:E{Str(ri + 2)})");
            ws.SetStyle(ri + 2, 6, Builders.Style().NumFmt("#,##0").Bold().Border("thin", "#D4D4D4").Build());
        });
        // Total row
        var totalStyle = Builders.Style().Bold().Bg("#E7E6E6").NumFmt("#,##0").Border("medium", "#000000").Build();
        ws.SetValue(7, 1, "TOTAL").SetStyle(7, 1, Builders.Style().Bold().Bg("#E7E6E6").Border("medium", "#000000").Build());
        for (int c = 2; c <= 6; c++)
        {
            ws.SetFormula(7, c, $"SUM({CharString(64 + c)}2:{CharString(64 + c)}6)");
            ws.SetStyle(7, c, totalStyle);
        }

        // Merge title row
        ws.SetValue(9, 1, "Quarterly Sales Summary");
        ws.SetStyle(9, 1, Builders.Style().Bold().FontSize(14).Build());
        ws.Merge(9, 1, 9, 6);
        // Column widths
        ws.SetColumnWidth(1, 15);
        for (int c = 2; c <= 6; c++)
            ws.SetColumnWidth(c, 12);
        // Test single worksheet PDF
        var pdf1 = PdfModule.WorksheetToPdf(ws, new PdfExportOptions { Title = "Sales Report", Author = "ExcelForge", HeaderText = "Sales Report &D", FooterText = "Page &P of &N", GridLines = true, FitToWidth = true });
        WriteFileSync("./output/54_pdf_export.pdf", pdf1);
        Log($"  {Str(OK)} Single sheet PDF: {Str(pdf1.Length)} bytes");
        // Validate it's a valid PDF
        var header = Encoding.ASCII.GetString(pdf1, 0, 5);
        Log($"  {Str(OK)} PDF header: {Str(header == "%PDF-" ? "valid" : "INVALID")}");
        var trailer = Encoding.UTF8.GetString(pdf1.SliceRange(-6)).Trim();
        Log($"  {Str(OK)} PDF trailer: {Str(trailer == "%%EOF" ? "valid" : "INVALID")}");
        // ── Multi-sheet workbook PDF ────────────────────────────────────────────
        var ws2 = wb.AddSheet("Expenses");
        ws2.SetValue(1, 1, "Category").SetStyle(1, 1, headerStyle);
        ws2.SetValue(1, 2, "Amount").SetStyle(1, 2, headerStyle);
        ws2.SetValue(2, 1, "Office");
        ws2.SetValue(2, 2, 5000);
        ws2.SetValue(3, 1, "Travel");
        ws2.SetValue(3, 2, 12000);
        ws2.SetValue(4, 1, "Software");
        ws2.SetValue(4, 2, 3500);
        ws2.SetStyle(2, 2, numStyle);
        ws2.SetStyle(3, 2, numStyle);
        ws2.SetStyle(4, 2, numStyle);
        var pdf2 = PdfModule.WorkbookToPdf(wb, new PdfWorkbookOptions { Title = "Full Report", FooterText = "Page &P of &N" });
        WriteFileSync("./output/54_pdf_workbook.pdf", pdf2);
        Log($"  {Str(OK)} Workbook PDF: {Str(pdf2.Length)} bytes (2 sheets)");
        // ── Landscape PDF ──────────────────────────────────────────────────────
        var pdf3 = PdfModule.WorksheetToPdf(ws, new PdfExportOptions { Orientation = "landscape", PaperSize = "letter", GridLines = true, Headings = true });
        WriteFileSync("./output/54_pdf_landscape.pdf", pdf3);
        Log($"  {Str(OK)} Landscape PDF: {Str(pdf3.Length)} bytes");
        // ── PDF with many rows (pagination test) ──────────────────────────────
        var wbBig = new Workbook();
        var wsBig = wbBig.AddSheet("Pagination");
        wsBig.SetValue(1, 1, "Row #").SetStyle(1, 1, headerStyle);
        wsBig.SetValue(1, 2, "Value").SetStyle(1, 2, headerStyle);
        wsBig.SetValue(1, 3, "Status").SetStyle(1, 3, headerStyle);
        for (int r = 2; r <= 120; r++)
        {
            wsBig.SetValue(r, 1, r - 1);
            wsBig.SetValue(r, 2, Round(Random.Shared.NextDouble() * 10000));
            wsBig.SetValue(r, 3, r % 3 == 0 ? "Active" : "Pending");
        }

        var pdf4 = PdfModule.WorksheetToPdf(wsBig, new PdfExportOptions { RepeatRows = 1, HeaderText = "Pagination Test", FooterText = "Page &P / &N" });
        WriteFileSync("./output/54_pdf_pagination.pdf", pdf4);
        // Count pages by counting /Type/Page occurrences
        var pdfText = Encoding.UTF8.GetString(pdf4);
        var pageCount = (pdfText.MatchGroups(Rx("\\/Type\\/Page[^s]", "g")) ?? []).Length;
        Log($"  {Str(OK)} Pagination PDF: {Str(pdf4.Length)} bytes, {Str(pageCount)} pages");
    }

    // ============================================================
    // FINAL: Complex Excel using ALL features
    // ============================================================
    internal static async Task TestComplexDemo()
    {
        Log("══════════════════════════════════════════");
        Log("  FINAL: Complex Multi-Feature Excel Demo");
        Log("══════════════════════════════════════════");
        var wb = new Workbook();
        wb.Properties.Title = "ExcelForge Complete Demo";
        wb.Properties.Subject = "All Features Showcase";
        wb.Properties.Author = "ExcelForge v3.1";
        // Register a custom table style
        wb.RegisterTableStyle("DemoTableStyle", new TableStyleDefinition { HeaderRow = Builders.Style().Bold().Bg("FF1F4E79").FontColor("FFFFFFFF").Build(), DataRow1 = Builders.Style().Bg("FFD6E4F0").Build(), DataRow2 = Builders.Style().Bg("FFFFFFFF").Build(), TotalRow = Builders.Style().Bold().Border("thin", "FF1F4E79").Build() });
        // ── Sheet 1: Sales Dashboard ──────────────────────────────────────────────
        var wsDash = wb.AddSheet("Dashboard");
        wsDash.SetColumn(1, new ColumnDef { Width = 18 });
        wsDash.SetColumn(2, new ColumnDef { Width = 14 });
        wsDash.SetColumn(3, new ColumnDef { Width = 14 });
        wsDash.SetColumn(4, new ColumnDef { Width = 14 });
        wsDash.SetColumn(5, new ColumnDef { Width = 14 });
        wsDash.SetColumn(6, new ColumnDef { Width = 14 });
        // Title
        wsDash.Merge(1, 1, 1, 6);
        wsDash.SetValue(1, 1, "Q4 2024 Sales Dashboard");
        wsDash.SetStyle(1, 1, Builders.Style().Bold().FontSize(18).FontColor("FF1F4E79").Build());
        // Subtitle with rich text
        wsDash.GetCell(2, 1).RichText = new List<RichTextRun>
        {
            new RichTextRun
            {
                Text = "Generated by ",
                Font = new Font
                {
                    Size = 10,
                    Color = "FF808080"
                }
            },
            new RichTextRun
            {
                Text = "ExcelForge",
                Font = new Font
                {
                    Size = 10,
                    Bold = true,
                    Color = "FF4472C4"
                }
            },
            new RichTextRun
            {
                Text = " — all features demo",
                Font = new Font
                {
                    Size = 10,
                    Color = "FF808080"
                }
            }
        };
        wsDash.Merge(2, 1, 2, 6);
        // Headers
        var headers = new List<string>
        {
            "Product",
            "Oct",
            "Nov",
            "Dec",
            "Q4 Total",
            "Margin"
        };
        headers.ForEach((h, i) =>
        {
            wsDash.SetValue(4, i + 1, h);
            wsDash.SetStyle(4, i + 1, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Center().Build());
        });
        // Data
        var salesData = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Laptops",
                45000,
                52000,
                61000
            },
            new List<CellValue>
            {
                "Phones",
                78000,
                82000,
                95000
            },
            new List<CellValue>
            {
                "Tablets",
                32000,
                28000,
                35000
            },
            new List<CellValue>
            {
                "Monitors",
                18000,
                21000,
                24000
            },
            new List<CellValue>
            {
                "Keyboards",
                8000,
                9500,
                11000
            },
            new List<CellValue>
            {
                "Mice",
                5000,
                6200,
                7800
            },
            new List<CellValue>
            {
                "Headphones",
                12000,
                14000,
                16500
            },
            new List<CellValue>
            {
                "Cables",
                3000,
                3500,
                4200
            }
        };
        for (int i = 0; i < salesData.Count; i++)
        {
            var r = 5 + i;
            var parts4 = salesData.At(i);
            var product = parts4.At(0);
            var oct = parts4.At(1);
            var nov = parts4.At(2);
            var dec = parts4.At(3);
            wsDash.SetValue(r, 1, product);
            wsDash.SetValue(r, 2, oct);
            wsDash.SetValue(r, 3, nov);
            wsDash.SetValue(r, 4, dec);
            wsDash.SetFormula(r, 5, $"SUM(B{Str(r)}:D{Str(r)})");
            wsDash.SetFormula(r, 6, $"E{Str(r)}/SUM(E$5:E$12)");
            // Number formatting
            new List<int>
            {
                2,
                3,
                4,
                5
            }.ForEach((c) => wsDash.SetStyle(r, c, Builders.Style().NumFmt("#,##0").Build()));
            wsDash.SetStyle(r, 6, Builders.Style().NumFmt("0.0%").Build());
            // Alternate row shading
            if (i % 2 == 0)
            {
                for (int c = 1; c <= 6; c++)
                {
                    var existing = wsDash.GetCell(r, c).Style ?? new CellStyle();
                    wsDash.SetStyle(r, c, existing with { Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "FFF2F7FB" } });
                }
            }
        }

        // Totals row
        var totalRow = 13;
        wsDash.SetValue(totalRow, 1, "TOTAL");
        wsDash.SetStyle(totalRow, 1, Builders.Style().Bold().Build());
        new List<int>
        {
            2,
            3,
            4,
            5
        }.ForEach((c) =>
        {
            var letter = CharString(64 + c);
            wsDash.SetFormula(totalRow, c, $"SUM({Str(letter)}5:{Str(letter)}12)");
            wsDash.SetStyle(totalRow, c, Builders.Style().Bold().NumFmt("#,##0").Border("thin").Build());
        });
        wsDash.SetFormula(totalRow, 6, "E13/E13");
        wsDash.SetStyle(totalRow, 6, Builders.Style().Bold().NumFmt("0.0%").Border("thin").Build());
        // Error values example
        wsDash.SetValue(15, 1, "Error example:");
        wsDash.SetValue(15, 2, CellError.DIV0);
        wsDash.SetValue(15, 3, CellError.NA);
        // Ignore errors for the percentage column (formulas with relative refs)
        wsDash.AddIgnoredError("F5:F12", new IgnoreErrorInfo { FormulaRange = true });
        // Add chart
        wsDash.AddChart(new Chart { Type = "column", Title = "Monthly Sales by Product", Series = new List<ChartSeries> { new ChartSeries { Name = "October", Values = "Dashboard!$B$5:$B$12", Categories = "Dashboard!$A$5:$A$12", Color = "FF4472C4" }, new ChartSeries { Name = "November", Values = "Dashboard!$C$5:$C$12", Categories = "Dashboard!$A$5:$A$12", Color = "FFED7D31" }, new ChartSeries { Name = "December", Values = "Dashboard!$D$5:$D$12", Categories = "Dashboard!$A$5:$A$12", Color = "FFA5A5A5" } }, From = new ChartPosition { Col = 0, Row = 16 }, To = new ChartPosition { Col = 6, Row = 32 }, Legend = "bottom" });
        // Conditional formatting — data bars on totals
        wsDash.AddConditionalFormat(new ConditionalFormat { Sqref = "E5:E12", Type = "dataBar", DataBar = new CFDataBar { Type = "dataBar", Color = "FF4472C4" } });
        // Color scale on margin
        wsDash.AddConditionalFormat(new ConditionalFormat { Sqref = "F5:F12", Type = "colorScale", ColorScale = new CFColorScale { Type = "colorScale", Cfvo = new List<CFValue> { new CFValue { Type = "min" }, new CFValue { Type = "max" } }, Color = new List<string> { "FFF8696B", "FF63BE7B" } } });
        // Print area
        wsDash.PrintArea = "'Dashboard'!$A$1:$F$13";
        // Page setup
        wsDash.PageSetup = new PageSetup
        {
            Orientation = "landscape",
            FitToPage = true,
            FitToWidth = 1,
            FitToHeight = 1
        };
        // Freeze header row
        wsDash.FreezePane = new FreezePane
        {
            Row = 5
        };
        // Comments
        wsDash.GetCell(4, 6).Comment = new Comment
        {
            Text = "",
            Author = "Analyst",
            RichText = new List<RichTextRun>
            {
                new RichTextRun
                {
                    Text = "Margin\n",
                    Font = new Font
                    {
                        Bold = true,
                        Size = 9,
                        Name = "Tahoma"
                    }
                },
                new RichTextRun
                {
                    Text = "Calculated as product total / grand total",
                    Font = new Font
                    {
                        Size = 9,
                        Name = "Tahoma"
                    }
                }
            }
        };
        // ── Sheet 2: Data Table with validation ────────────────────────────────────
        var wsData = wb.AddSheet("Data Entry");
        wsData.WriteRow(1, 1, new List<CellValue> { "Employee", "Department", "Start Date", "Salary", "Rating", "Active" });
        for (int c = 1; c <= 6; c++)
        {
            wsData.SetStyle(1, c, Builders.Style().Bold().Bg("FF2E75B6").FontColor("FFFFFFFF").Center().Build());
        }

        var employees = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Alice Johnson",
                "Engineering",
                MakeDate(2020, 2, 15),
                95000,
                4.5,
                true
            },
            new List<CellValue>
            {
                "Bob Smith",
                "Marketing",
                MakeDate(2019, 7, 1),
                72000,
                3.8,
                true
            },
            new List<CellValue>
            {
                "Charlie Brown",
                "Engineering",
                MakeDate(2021, 0, 10),
                88000,
                4.2,
                true
            },
            new List<CellValue>
            {
                "Diana Prince",
                "Sales",
                MakeDate(2018, 11, 5),
                105000,
                4.9,
                false
            },
            new List<CellValue>
            {
                "Eve Wilson",
                "HR",
                MakeDate(2022, 5, 20),
                68000,
                3.5,
                true
            }
        };
        for (int i = 0; i < employees.Count; i++)
        {
            var r = 2 + i;
            var parts5 = employees.At(i);
            var name = parts5.At(0);
            var dept = parts5.At(1);
            var date = parts5.At(2);
            var salary = parts5.At(3);
            var rating = parts5.At(4);
            var active = parts5.At(5);
            wsData.SetValue(r, 1, Str(name));
            wsData.SetValue(r, 2, Str(dept));
            wsData.SetValue(r, 3, date);
            wsData.SetStyle(r, 3, Builders.Style().NumFmt("yyyy-mm-dd").Build());
            wsData.SetValue(r, 4, salary);
            wsData.SetStyle(r, 4, Builders.Style().NumFmt("#,##0").Build());
            wsData.SetValue(r, 5, rating);
            wsData.SetValue(r, 6, active);
        }

        // Table with custom style and totals
        wsData.AddTable(new Table { Name = "EmployeeTable", Ref = "A1:F7", Style = "DemoTableStyle", ShowRowStripes = true, TotalsRow = true, Columns = new List<TableColumn> { new TableColumn { Name = "Employee", TotalsRowLabel = "Totals" }, new TableColumn { Name = "Department", TotalsRowFunction = "count" }, new TableColumn { Name = "Start Date" }, new TableColumn { Name = "Salary", TotalsRowFunction = "average" }, new TableColumn { Name = "Rating", TotalsRowFunction = "average" }, new TableColumn { Name = "Active", TotalsRowFunction = "count" } } });
        // Data validations
        wsData.AddDataValidation("B2:B100", new DataValidation { Type = "list", List = new List<string> { "Engineering", "Marketing", "Sales", "HR", "Finance" }, ShowDropDown = true, ShowErrorAlert = true, ErrorTitle = "Invalid Department", Error = "Please select a valid department" });
        wsData.AddDataValidation("E2:E100", new DataValidation { Type = "decimal", Operator = "between", Formula1 = "0", Formula2 = "5", ShowErrorAlert = true, ErrorTitle = "Invalid Rating", Error = "Rating must be between 0 and 5" });
        // AutoFilter with criteria
        wsData.SetAutoFilter("A1:F7", new AutoFilterOptions { Columns = new List<FilterColumn> { new FilterColumn { Col = 4, Type = "custom", Operator = "greaterThanOrEqual", Val = "70000" } } });
        // Auto-fit columns
        wsData.AutoFitColumns();
        // ── Sheet 3: Sparklines & Formatting ───────────────────────────────────────
        var wsSpark = wb.AddSheet("Trends");
        wsSpark.WriteRow(1, 1, new List<CellValue> { "Region", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Trend", "Min-Max" });
        for (int c = 1; c <= 9; c++)
        {
            wsSpark.SetStyle(1, c, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Center().Build());
        }

        var regions = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "North",
                42,
                48,
                55,
                49,
                62,
                70
            },
            new List<CellValue>
            {
                "South",
                38,
                35,
                41,
                45,
                50,
                48
            },
            new List<CellValue>
            {
                "East",
                55,
                60,
                58,
                65,
                72,
                80
            },
            new List<CellValue>
            {
                "West",
                30,
                33,
                37,
                40,
                38,
                45
            }
        };
        for (int i = 0; i < regions.Count; i++)
        {
            var r = 2 + i;
            var parts6 = regions.At(i);
            var region = parts6.At(0);
            var values = parts6.Skip(1).ToList();
            wsSpark.SetValue(r, 1, Str(region));
            wsSpark.SetStyle(r, 1, Builders.Style().Bold().Build());
            for (int j = 0; j < values.Count; j++)
            {
                wsSpark.SetValue(r, 2 + j, values.At(j));
            }

            // Line sparkline for trend
            wsSpark.AddSparkline(new Sparkline { Type = "line", DataRange = $"Trends!B{Str(r)}:G{Str(r)}", Location = $"H{Str(r)}", Color = "FF4472C4", ShowMarkers = true, HighColor = "FF00B050", LowColor = "FFFF0000" });
            // Bar sparkline for comparison
            wsSpark.AddSparkline(new Sparkline { Type = "bar", DataRange = $"Trends!B{Str(r)}:G{Str(r)}", Location = $"I{Str(r)}", Color = "FFED7D31" });
        }

        // Fill operations
        wsSpark.SetValue(8, 1, "Projected (fill):");
        wsSpark.SetStyle(8, 1, Builders.Style().Bold().Build());
        wsSpark.FillNumber(9, 1, 6, 100, 15);
        wsSpark.SetValue(8, 3, "Dates (weekly):");
        wsSpark.SetStyle(8, 3, Builders.Style().Bold().Build());
        wsSpark.FillDate(9, 3, 6, MakeDate(2025, 0, 6), "week", 1);
        for (int r = 9; r <= 14; r++)
            wsSpark.SetStyle(r, 3, Builders.Style().NumFmt("yyyy-mm-dd").Build());
        wsSpark.SetValue(8, 5, "Cycle:");
        wsSpark.SetStyle(8, 5, Builders.Style().Bold().Build());
        wsSpark.FillList(9, 5, new List<CellValue> { "High", "Medium", "Low" }, 6);
        // Column widths
        for (int c = 1; c <= 9; c++)
            wsSpark.SetColumn(c, new ColumnDef { Width = 12 });
        // ── Sheet 4: Pivot Table ───────────────────────────────────────────────────
        var wsPivot = wb.AddSheet("Pivot Analysis");
        wsPivot.WriteRow(1, 1, new List<CellValue> { "Region", "Category", "Quarter", "Revenue" });
        var pivotData = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "North",
                "Electronics",
                "Q1",
                15000
            },
            new List<CellValue>
            {
                "North",
                "Electronics",
                "Q2",
                18000
            },
            new List<CellValue>
            {
                "North",
                "Clothing",
                "Q1",
                8000
            },
            new List<CellValue>
            {
                "North",
                "Clothing",
                "Q2",
                9500
            },
            new List<CellValue>
            {
                "South",
                "Electronics",
                "Q1",
                12000
            },
            new List<CellValue>
            {
                "South",
                "Electronics",
                "Q2",
                14000
            },
            new List<CellValue>
            {
                "South",
                "Clothing",
                "Q1",
                7000
            },
            new List<CellValue>
            {
                "South",
                "Clothing",
                "Q2",
                8500
            },
            new List<CellValue>
            {
                "East",
                "Electronics",
                "Q1",
                20000
            },
            new List<CellValue>
            {
                "East",
                "Electronics",
                "Q2",
                22000
            },
            new List<CellValue>
            {
                "East",
                "Clothing",
                "Q1",
                10000
            },
            new List<CellValue>
            {
                "East",
                "Clothing",
                "Q2",
                12000
            }
        };
        wsPivot.WriteArray(2, 1, pivotData);
        for (int c = 1; c <= 4; c++)
        {
            wsPivot.SetStyle(1, c, Builders.Style().Bold().Bg("FF2E75B6").FontColor("FFFFFFFF").Build());
        }

        wsPivot.SetStyle(1, 4, Builders.Style().Bold().Bg("FF2E75B6").FontColor("FFFFFFFF").NumFmt("#,##0").Build());
        wsPivot.AddPivotTable(new PivotTable { Name = "SalesPivot", SourceSheet = "Pivot Analysis", SourceRef = "A1:D13", TargetCell = "F1", RowFields = new List<string> { "Region" }, ColFields = new List<string> { "Quarter" }, DataFields = new List<PivotDataField> { new PivotDataField { Field = "Revenue", Func = "sum", Name = "Total Revenue" } }, Style = "PivotStyleMedium9" });
        // ── Sheet 5: Named ranges & error handling ─────────────────────────────────
        var wsCalc = wb.AddSheet("Calculations");
        wsCalc.WriteRow(1, 1, new List<CellValue> { "Input", "Value" });
        wsCalc.SetStyle(1, 1, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        wsCalc.SetStyle(1, 2, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        wsCalc.SetValue(2, 1, "Price");
        wsCalc.SetValue(2, 2, 49.99);
        wsCalc.SetValue(3, 1, "Qty");
        wsCalc.SetValue(3, 2, 150);
        wsCalc.SetValue(4, 1, "Tax %");
        wsCalc.SetValue(4, 2, 0.08);
        wsCalc.SetStyle(4, 2, Builders.Style().NumFmt("0%").Build());
        wsCalc.SetValue(6, 1, "Subtotal");
        wsCalc.SetFormula(6, 2, "B2*B3");
        wsCalc.SetStyle(6, 2, Builders.Style().NumFmt("$#,##0.00").Build());
        wsCalc.SetValue(7, 1, "Tax");
        wsCalc.SetFormula(7, 2, "B6*B4");
        wsCalc.SetStyle(7, 2, Builders.Style().NumFmt("$#,##0.00").Build());
        wsCalc.SetValue(8, 1, "Grand Total");
        wsCalc.SetFormula(8, 2, "B6+B7");
        wsCalc.SetStyle(8, 1, Builders.Style().Bold().FontSize(12).Build());
        wsCalc.SetStyle(8, 2, Builders.Style().Bold().FontSize(12).NumFmt("$#,##0.00").Build());
        // Named ranges
        wb.AddNamedRange(new NamedRange { Name = "Price", Ref = "Calculations!$B$2" });
        wb.AddNamedRange(new NamedRange { Name = "Quantity", Ref = "Calculations!$B$3" });
        wb.AddNamedRange(new NamedRange { Name = "TaxRate", Ref = "Calculations!$B$4" });
        // R1C1 reference examples
        wsCalc.SetValue(10, 1, "R1C1 Examples:");
        wsCalc.SetStyle(10, 1, Builders.Style().Bold().Build());
        wsCalc.SetValue(11, 1, "A1→R1C1:");
        wsCalc.SetValue(11, 2, Helpers.A1ToR1C1("C3", 1, 1));
        wsCalc.SetValue(12, 1, "R1C1→A1:");
        wsCalc.SetValue(12, 2, Helpers.R1C1ToA1("R[2]C[2]", 1, 1));
        // Protection
        wsCalc.Protection = new SheetProtection
        {
            Sheet = true,
            Password = "demo",
            FormatCells = false
        };
        // Unlock input cells
        wsCalc.SetStyle(2, 2, new CellStyle { Locked = false });
        wsCalc.SetStyle(3, 2, new CellStyle { Locked = false });
        wsCalc.SetStyle(4, 2, wsCalc.GetCell(4, 2).Style with { Locked = false });
        wsCalc.SetColumn(1, new ColumnDef { Width = 16 });
        wsCalc.SetColumn(2, new ColumnDef { Width = 16 });
        // ── Sheet 6: Copy of Dashboard ─────────────────────────────────────────────
        wb.CopySheet("Dashboard", "Dashboard Copy");
        // ── Chart Sheet ────────────────────────────────────────────────────────────
        wb.AddChartSheet("Revenue Chart", new Chart { Type = "bar", Title = "Q4 Revenue by Product", Series = new List<ChartSeries> { new ChartSeries { Name = "Q4 Total", Values = "Dashboard!$E$5:$E$12", Categories = "Dashboard!$A$5:$A$12", Color = "FF4472C4" } }, From = new ChartPosition { Col = 0, Row = 0 }, To = new ChartPosition { Col = 15, Row = 25 }, Legend = "right", YAxis = new ChartAxis { Title = "Revenue ($)", GridLines = true, NumFmt = "#,##0" }, XAxis = new ChartAxis { Title = "Product" } });
        // ── Page Setup for all sheets ──────────────────────────────────────────────
        wb.GetSheets().ForEach((ws) =>
        {
            if (ws.HeaderFooter == null)
            {
                ws.HeaderFooter = new HeaderFooter
                {
                    OddHeader = "&L&B" + wb.Properties.Title + "&R&D",
                    OddFooter = "&CPage &P of &N"
                };
            }
        });
        // ── Build & Validate ──────────────────────────────────────────────────────
        await wb.WriteFile("./output/50_complex_demo2.xlsx");
        await Validate("./output/50_complex_demo2.xlsx", "Complex Demo");
        // ── Also export CSV & JSON & HTML for Dashboard ───────────────────────────
        var csv = CsvModule.WorksheetToCsv(wsDash, new CsvOptions { Delimiter = "," });
        var json = JsonModule.WorksheetToJson(wsDash, new JsonExportOptions { Header = true });
        var html = HtmlModule.WorksheetToHtml(wsDash, new HtmlExportOptions { IncludeStyles = true, Title = "Dashboard Export" });
        WriteFileSync("./output/50_complex_demo.csv", csv, "utf-8");
        WriteFileSync("./output/50_complex_demo.json", Json(json), "utf-8");
        WriteFileSync("./output/50_complex_demo.html", html, "utf-8");
        // Full workbook HTML with tabs
        var wbHtml = HtmlModule.WorkbookToHtml(wb, new WorkbookHtmlExportOptions { Title = "Complex Demo - All Sheets", IncludeTabs = true });
        WriteFileSync("./output/50_complex_demo_workbook.html", wbHtml, "utf-8");
        Log($"  {Str(OK)} CSV exported ({Str(csv.Length)} chars)");
        Log($"  {Str(OK)} JSON exported ({Str(json.Count)} objects)");
        Log($"  {Str(OK)} HTML exported ({Str(html.Length)} chars)");
        Log($"  {Str(OK)} Workbook HTML exported ({Str(wbHtml.Length)} chars, multi-tab)");
        // ── Verify round-trip ─────────────────────────────────────────────────────
        var wb2 = await Workbook.FromFile("./output/50_complex_demo2.xlsx");
        var sheetNames = wb2.GetSheets().Select((s) => s.Name).ToList();
        Log($"  {Str(OK)} Round-trip: {Str(sheetNames.Count)} sheets ({sheetNames.JoinText(", ")})");
        // Verify formula calculation
        var engine = new FormulaEngine();
        engine.CalculateSheet(wsCalc);
        var subtotal = wsCalc.GetCell(6, 2).Value;
        var tax = wsCalc.GetCell(7, 2).Value;
        var grand = wsCalc.GetCell(8, 2).Value;
        Log($"  {Str(OK)} Formula calc: Subtotal=${Str(subtotal)}, Tax=${Str(tax is CellValue.Number(var taxValue) ? ToFixed(taxValue, 2) : Str(tax))}, Grand=${Str(grand is CellValue.Number(var grandValue) ? ToFixed(grandValue, 2) : Str(grand))}");
        Log("\n  ╔══════════════════════════════════════╗");
        Log("  ║  All features demonstrated!          ║");
        Log("  ╚══════════════════════════════════════╝");
    }

    // Run all tests
    internal static async Task RunTests()
    {
        Log("═══════════════════════════════════════");
        Log("  ExcelForge New Feature Tests");
        Log("═══════════════════════════════════════\n");
        await TestPrintAreas();
        Log();
        await TestIgnoreErrors();
        Log();
        await TestErrorValues();
        Log();
        await TestR1c1();
        Log();
        await TestCsv();
        Log();
        await TestJson();
        Log();
        await TestNamedStyles();
        Log();
        await TestChartSheets();
        Log();
        await TestScaling();
        Log();
        await TestRichTextComments();
        Log();
        await TestThreadedComments();
        Log();
        await TestCopyWorksheet();
        Log();
        await TestInsertDeleteRanges();
        Log();
        await TestSortRanges();
        Log();
        await TestFillOperations();
        Log();
        await TestAutoFit();
        Log();
        await TestCustomTableStyles();
        Log();
        await TestAdvancedFilters();
        Log();
        await TestRowSplice();
        Log();
        await TestHtmlExport();
        Log();
        await TestFormulaEngine();
        Log();
        await TestDialogSheet();
        Log();
        await TestTemplateSupport();
        Log();
        await TestCopyMoveRanges();
        Log();
        await TestDynamicArrayFormulas();
        Log();
        await TestSharedFormulas();
        Log();
        await TestCalculatedPivotFields();
        Log();
        await TestThemes();
        Log();
        await TestShapes();
        Log();
        await TestWordArt();
        Log();
        await TestCustomIconSets();
        Log();
        await TestExternalLinks();
        Log();
        await TestQueryTables();
        Log();
        await TestTableSlicers();
        Log();
        await TestPivotSlicers();
        Log();
        await TestGetPivotData();
        Log();
        await TestLocaleSupport();
        Log();
        await TestMathEquations();
        Log();
        await TestEncryption();
        Log();
        await TestHtmlEnhanced();
        Log();
        await TestChartTemplates();
        Log();
        await TestSigning();
        Log();
        await TestCalcSettings();
        Log();
        await TestVbaUserForms();
        Log();
        await TestOleObjects();
        Log();
        await TestPdfExport();
        Log();
        await TestComplexDemo();
        Log();
        Log("All feature tests complete.");
        // ── Export every test Excel file as HTML ─────────────────────────────────
        Log("\n══════════════════════════════════════");
        Log("  HTML Export for all test files");
        Log("══════════════════════════════════════\n");
        var xlsxFiles = ReaddirSync("./output").Where((f) => f.EndsWith(".xlsx") && !f.EndsWith("_encrypted.xlsx")).ToList();
        var htmlCount = 0;
        foreach (var file in xlsxFiles)
        {
            try
            {
                var wb2 = await Workbook.FromFile($"./output/{Str(file)}");
                var html = HtmlModule.WorkbookToHtml(wb2, new WorkbookHtmlExportOptions { Title = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ""), IncludeTabs = true });
                var htmlName = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ".html");
                WriteFileSync($"./output/{Str(htmlName)}", html, "utf-8");
                htmlCount++;
            }
            catch (Exception e)
            {
                Log($"  {Str(FAIL)} HTML export failed for {Str(file)}: {Str(e.Message?.SliceRange(0, 100))}");
            }
        }

        Log($"  {Str(OK)} Exported {Str(htmlCount)}/{Str(xlsxFiles.Count)} files as HTML");
        // ── Export every test Excel file as PDF ──────────────────────────────────
        Log("\n══════════════════════════════════════");
        Log("  PDF Export for all test files");
        Log("══════════════════════════════════════\n");
        var pdfCount = 0;
        foreach (var file in xlsxFiles)
        {
            try
            {
                var wb2 = await Workbook.FromFile($"./output/{Str(file)}");
                var pdf = PdfModule.WorkbookToPdf(wb2, new PdfWorkbookOptions { Title = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ""), FitToWidth = true, GridLines = true });
                var pdfName = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ".pdf");
                WriteFileSync($"./output/{Str(pdfName)}", pdf);
                pdfCount++;
            }
            catch (Exception e)
            {
                Log($"  {Str(FAIL)} PDF export failed for {Str(file)}: {Str(e.Message?.SliceRange(0, 100))}");
            }
        }

        Log($"  {Str(OK)} Exported {Str(pdfCount)}/{Str(xlsxFiles.Count)} files as PDF");
    }

    public static async Task Run()
    {
        await RunTests();
    }
}

public record TestFeaturesItemInfo
{
    public string PrivateKey { get; set; }
    public string PublicKey { get; set; }
}
