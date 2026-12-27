// Corresponds to src/test/examples.ts
using static ExcelForge.Conversions;
using static ExcelForge.Examples;

namespace ExcelForge;

internal static partial class Examples
{
    // ============================================================
    // 0. BASIC WORKBOOK & SHEET CREATION
    // ============================================================
    internal static async Task ConditionalFormatting()
    {
        var wb = await Workbook.FromFile("./src/test/ErrorsAndWarnings.xlsx");
        var sheet = wb.GetSheet("ErrorsAndWarnings");
        sheet.MarkDirty();
        sheet.SetValue(4, 7, "Error");
        sheet.SetValue(5, 7, "Warning");
        await wb.WriteFile("./output/ErrorsAndWarnings.xlsx");
    }

    // ============================================================
    // 1. BASIC WORKBOOK & SHEET CREATION
    // ============================================================
    internal static async Task ExampleBasic()
    {
        var wb = new Workbook();
        wb.Properties = new WorkbookProperties
        {
            Title = "ExcelForge Demo",
            Author = "ExcelForge",
            Company = "Acme Corp",
            Subject = "Demonstration",
            Keywords = "excel typescript",
            Created = DateTime.UtcNow
        };
        var ws = wb.AddSheet("Sheet1");
        // Set cell values
        ws.SetValue(1, 1, "Hello");
        ws.SetValue(1, 2, 42);
        ws.SetValue(1, 3, true);
        ws.SetValue(1, 4, DateTime.UtcNow);
        ws.SetValue(1, 5, null);
        // Write rows & arrays
        ws.WriteRow(2, 1, new List<CellValue> { "Name", "Age", "City" });
        ws.WriteArray(3, 1, new List<List<CellValue>> { new List<CellValue> { "Alice", 30, "Berlin" }, new List<CellValue> { "Bob", 25, "Paris" }, new List<CellValue> { "Carol", 35, "Tokyo" } });
        await wb.WriteFile("./output/01_basic.xlsx");
    }

    // ============================================================
    // 2. FORMULAS
    // ============================================================
    internal static async Task ExampleFormulas()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Formulas");
        ws.WriteColumn(1, 1, new List<CellValue> { 10, 20, 30, 40, 50 });
        ws.SetFormula(6, 1, "SUM(A1:A5)");
        ws.SetFormula(7, 1, "AVERAGE(A1:A5)");
        ws.SetFormula(8, 1, "MAX(A1:A5)");
        ws.SetFormula(9, 1, "MIN(A1:A5)");
        ws.SetFormula(10, 1, "COUNT(A1:A5)");
        // Conditional formulas
        ws.SetFormula(11, 1, "IF(A1>20,\"High\",\"Low\")");
        ws.SetFormula(12, 1, "VLOOKUP(20,A1:A5,1,FALSE)");
        ws.SetFormula(13, 1, "SUMIF(A1:A5,\">20\")");
        ws.SetFormula(14, 1, "IFERROR(A1/0,\"N/A\")");
        // String formulas
        ws.SetFormula(1, 3, "CONCATENATE(\"Hello\",\" \",\"World\")");
        ws.SetFormula(2, 3, "UPPER(\"hello\")");
        ws.SetFormula(3, 3, "LEFT(\"ExcelForge\",5)");
        ws.SetFormula(4, 3, "LEN(\"ExcelForge\")");
        // Date formulas
        ws.SetFormula(1, 5, "TODAY()");
        ws.SetFormula(2, 5, "NOW()");
        ws.SetFormula(3, 5, "YEAR(TODAY())");
        ws.SetFormula(4, 5, "TEXT(TODAY(),\"dd/mm/yyyy\")");
        // Array formula
        ws.GetCell(15, 1).ArrayFormula = "SUM(A1:A5*2)";
        await wb.WriteFile("./output/02_formulas.xlsx");
    }

    // ============================================================
    // 3. CELL FORMATTING & STYLES
    // ============================================================
    internal static async Task ExampleStyles()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Styles");
        // Font styles
        ws.SetCell(1, 1, new Cell { Value = "Bold", Style = Builders.Style().Bold().Build() });
        ws.SetCell(2, 1, new Cell { Value = "Italic", Style = Builders.Style().Italic().Build() });
        ws.SetCell(3, 1, new Cell { Value = "Strike", Style = Builders.Style().Strike().Build() });
        ws.SetCell(4, 1, new Cell { Value = "Underline", Style = Builders.Style().Underline().Build() });
        ws.SetCell(5, 1, new Cell { Value = "Large Font", Style = Builders.Style().FontSize(18).Build() });
        ws.SetCell(6, 1, new Cell { Value = "Red Text", Style = Builders.Style().FontColor(Colors.Red).Build() });
        ws.SetCell(7, 1, new Cell { Value = "Calibri", Style = Builders.Style().FontName("Calibri").Build() });
        ws.SetCell(8, 1, new Cell { Value = "Superscript", Style = Builders.Style().Font(new Font { VertAlign = "superscript" }).Build() });
        // Background fills
        ws.SetCell(1, 3, new Cell { Value = "Blue BG", Style = Builders.Style().Bg(Colors.ExcelBlue).FontColor(Colors.White).Build() });
        ws.SetCell(2, 3, new Cell { Value = "Yellow", Style = Builders.Style().Bg(Colors.Yellow).Build() });
        ws.SetCell(3, 3, new Cell { Value = "Gradient", Style = new CellStyle { Fill = new GradientFill { Type = "gradient", GradientType = "linear", Degree = 90, Stops = new List<GradientStop> { new GradientStop { Position = 0, Color = "FF4472C4" }, new GradientStop { Position = 1, Color = "FF70AD47" } } } } });
        // Borders
        ws.SetCell(1, 5, new Cell { Value = "All Thin", Style = Builders.Style().Border("thin").Build() });
        ws.SetCell(2, 5, new Cell { Value = "Thick", Style = Builders.Style().Border("thick").Build() });
        ws.SetCell(3, 5, new Cell { Value = "Dashed", Style = Builders.Style().Border("dashed").Build() });
        ws.SetCell(4, 5, new Cell { Value = "Double", Style = Builders.Style().Border("double").Build() });
        ws.SetCell(5, 5, new Cell { Value = "Custom", Style = Builders.Style().BorderTop("thick", Colors.Red).BorderBottom("thin", Colors.Blue).BorderLeft("dashed", Colors.Green).BorderRight("dotted", Colors.ExcelOrange ?? "FFED7D31").Build() });
        // Alignment
        ws.SetCell(1, 7, new Cell { Value = "Center", Style = Builders.Style().Center().Build() });
        ws.SetCell(2, 7, new Cell { Value = "Right", Style = Builders.Style().Align("right").Build() });
        ws.SetCell(3, 7, new Cell { Value = "Wrap\nText", Style = Builders.Style().Wrap().Build() });
        ws.SetCell(4, 7, new Cell { Value = "Rotate 45°", Style = Builders.Style().Rotate(45).Build() });
        ws.SetCell(5, 7, new Cell { Value = "Indent", Style = Builders.Style().Indent(3).Build() });
        // Number formats
        ws.SetCell(1, 9, new Cell { Value = 1234.56, Style = Builders.Style().NumFmt(NumFmt.Currency).Build() });
        ws.SetCell(2, 9, new Cell { Value = 0.1234, Style = Builders.Style().NumFmt(NumFmt.Percent2).Build() });
        ws.SetCell(3, 9, new Cell { Value = 1234567, Style = Builders.Style().NumFmt(NumFmt.Integer).Build() });
        ws.SetCell(4, 9, new Cell { Value = DateTime.UtcNow, Style = Builders.Style().NumFmt(NumFmt.ShortDate).Build() });
        ws.SetCell(5, 9, new Cell { Value = DateTime.UtcNow, Style = Builders.Style().NumFmt(NumFmt.DateTime).Build() });
        ws.SetCell(6, 9, new Cell { Value = 1234.56, Style = Builders.Style().NumFmt(NumFmt.Accounting).Build() });
        ws.SetCell(7, 9, new Cell { Value = 2.5, Style = Builders.Style().NumFmt(NumFmt.Multiple).Build() });
        // Using pre-built styles
        ws.SetCell(10, 1, new Cell { Value = "Pre-built Table Header", Style = Styles.TableHeader });
        ws.SetCell(11, 1, new Cell { Value = "Highlighted", Style = Styles.Highlight });
        ws.SetCell(12, 1, new Cell { Value = "$1,234.56", Style = Styles.Currency });
        // Column widths
        ws.SetColumnWidth(1, 20);
        ws.SetColumnWidth(3, 20);
        ws.SetColumnWidth(5, 20);
        ws.SetColumnWidth(7, 25);
        ws.SetColumnWidth(9, 20);
        await wb.WriteFile("./output/03_styles.xlsx");
    }

    // ============================================================
    // 4. MERGING CELLS
    // ============================================================
    internal static async Task ExampleMerges()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Merges");
        ws.SetCell(1, 1, new Cell { Value = "Merged Heading", Style = Styles.HeaderBlue });
        ws.Merge(1, 1, 1, 5);
        ws.SetCell(2, 1, new Cell { Value = "Left Merged", Style = Styles.HeaderGray });
        ws.Merge(2, 1, 4, 1);
        ws.MergeByRef("B2:E4");
        ws.SetCell(2, 2, new Cell { Value = "Big merged area", Style = Builders.Style().Center().Wrap().Build() });
        await wb.WriteFile("./output/04_merges.xlsx");
    }

    // ============================================================
    // 5. RICH TEXT
    // ============================================================
    internal static async Task ExampleRichtext()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Rich Text");
        ws.SetCell(1, 1, new Cell { RichText = new List<RichTextRun> { new RichTextRun { Text = "Hello ", Font = new Font { Bold = true, Color = "FF0000FF", Size = 14 } }, new RichTextRun { Text = "World", Font = new Font { Italic = true, Color = "FFFF0000", Size = 12 } }, new RichTextRun { Text = "!", Font = new Font { Bold = true, Italic = true, Size = 16 } } } });
        ws.SetCell(3, 1, new Cell { RichText = new List<RichTextRun> { new RichTextRun { Text = "Revenue: ", Font = new Font { Bold = true } }, new RichTextRun { Text = "$1,234.56", Font = new Font { Color = "FF00B050", Bold = true } }, new RichTextRun { Text = " (+12%)", Font = new Font { Color = "FF0070C0" } } } });
        ws.SetColumnWidth(1, 40);
        await wb.WriteFile("./output/05_richtext.xlsx");
    }

    // ============================================================
    // 6. FREEZE PANES & VIEWS
    // ============================================================
    internal static async Task ExamplePanes()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Freeze");
        // Header row
        ws.WriteRow(1, 1, new List<CellValue> { "ID", "Name", "Value", "Date" });
        for (int i = 0; i < 1; i++)
        {
            ws.SetStyle(1, i + 1, Styles.TableHeader);
        }

        for (int r = 2; r <= 50; r++)
        {
            ws.WriteRow(r, 1, new List<CellValue> { r - 1, $"Item {Str(r - 1)}", Random.Shared.NextDouble() * 1000, DateTime.UtcNow });
        }

        ws.Freeze(1, 0);
        // ws.freeze(0, 1); // Or freeze first column
        // ws.freeze(1, 1); // Or freeze first row AND column
        ws.View = new SheetView
        {
            ShowGridLines = true,
            ZoomScale = 100,
            TabSelected = true
        };
        await wb.WriteFile("./output/06_panes.xlsx");
    }

    // ============================================================
    // 7. CONDITIONAL FORMATTING
    // ============================================================
    internal static async Task ExampleConditionalFormatting()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("CF");
        var data = new List<int>
        {
            10,
            85,
            42,
            99,
            3,
            67,
            55,
            78,
            20,
            91
        };
        ws.WriteColumn(1, 1, data.Select(x => (CellValue)x).ToList());
        ws.WriteColumn(1, 2, data.Select(x => (CellValue)x).ToList());
        ws.WriteColumn(1, 3, data.Select(x => (CellValue)x).ToList());
        ws.WriteColumn(1, 4, data.Select(x => (CellValue)x).ToList());
        // Color scale: red-yellow-green
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "A1:A10", Type = "colorScale", ColorScale = new CFColorScale { Type = "colorScale", Cfvo = new List<CFValue> { new CFValue { Type = "min" }, new CFValue { Type = "percent", Val = "50" }, new CFValue { Type = "max" } }, Color = new List<string> { "FFFF0000", "FFFFFF00", "FF00B050" } } });
        // Data bar
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B1:B10", Type = "dataBar", DataBar = new CFDataBar { Type = "dataBar", MinColor = "FF638EC6", MaxColor = "FF638EC6", ShowValue = true } });
        // Icon set
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "C1:C10", Type = "iconSet", IconSet = new CFIconSet { Type = "iconSet", IconSet = "3TrafficLights1", Cfvo = new List<CFValue> { new CFValue { Type = "num", Val = "0" }, new CFValue { Type = "num", Val = "33" }, new CFValue { Type = "num", Val = "67" } } } });
        // Cell value rule: highlight cells > 70
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "D1:D10", Type = "cellIs", Operator = "greaterThan", Formula = "70", Style = Builders.Style().Bg(Colors.Green).FontColor(Colors.White).Build(), Priority = 1 });
        // Top 10%
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "E1:E10", Type = "top10", Rank = 3, Percent = false, Style = Styles.Highlight, Priority = 2 });
        await wb.WriteFile("./output/07_conditional_formatting.xlsx");
    }

    // ============================================================
    // 8. TABLES
    // ============================================================
    internal static async Task ExampleTables()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Tables");
        var headers = new List<string>
        {
            "Product",
            "Q1",
            "Q2",
            "Q3",
            "Q4",
            "Total"
        };
        ws.WriteRow(1, 1, headers.Select(x => (CellValue)x).ToList());
        ws.WriteArray(2, 1, new List<List<CellValue>> { new List<CellValue> { "Widget A", 1200, 1350, 1100, 1500 }, new List<CellValue> { "Widget B", 800, 950, 870, 1020 }, new List<CellValue> { "Gadget X", 2100, 1980, 2250, 2400 }, new List<CellValue> { "Gadget Y", 650, 720, 680, 800 } });
        // Add SUM formula in Total column
        for (int r = 2; r <= 5; r++)
        {
            ws.SetFormula(r, 6, $"SUM(B{Str(r)}:E{Str(r)})");
            ws.SetStyle(r, 6, Builders.Style().Bold().Build());
        }

        ws.AddTable(new Table { Name = "SalesTable", Ref = "A1:F6", Style = "TableStyleMedium2", ShowRowStripes = true, TotalsRow = true, Columns = new List<TableColumn> { new TableColumn { Name = "Product", TotalsRowLabel = "Total" }, new TableColumn { Name = "Q1", TotalsRowFunction = "sum", NumFmt = NumFmt.Integer }, new TableColumn { Name = "Q2", TotalsRowFunction = "sum", NumFmt = NumFmt.Integer }, new TableColumn { Name = "Q3", TotalsRowFunction = "sum", NumFmt = NumFmt.Integer }, new TableColumn { Name = "Q4", TotalsRowFunction = "sum", NumFmt = NumFmt.Integer }, new TableColumn { Name = "Total", TotalsRowFunction = "sum", NumFmt = NumFmt.Integer } } });
        for (int c = 1; c <= 6; c++)
            ws.SetColumnWidth(c, 14);
        ws.SetColumnWidth(1, 20);
        await wb.WriteFile("./output/08_tables.xlsx");
    }

    // ============================================================
    // 9. CHARTS
    // ============================================================
    internal static async Task ExampleCharts()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Charts");
        // Data for chart
        ws.WriteRow(1, 1, new List<CellValue> { "Month", "Sales", "Expenses", "Profit" });
        var months = new List<string>
        {
            "Jan",
            "Feb",
            "Mar",
            "Apr",
            "May",
            "Jun"
        };
        var sales = new List<int>
        {
            4200,
            5100,
            4800,
            6200,
            5800,
            7100
        };
        var expenses = new List<int>
        {
            3100,
            3400,
            3200,
            3800,
            3600,
            4100
        };
        months.ForEach((m, i) =>
        {
            ws.SetValue(i + 2, 1, m);
            ws.SetValue(i + 2, 2, sales.At(i));
            ws.SetValue(i + 2, 3, expenses.At(i));
            ws.SetFormula(i + 2, 4, $"B{Str(i + 2)}-C{Str(i + 2)}");
        });
        // Column chart
        ws.AddChart(new Chart { Type = "column", Title = "Monthly Performance", Series = new List<ChartSeries> { new ChartSeries { Name = "Sales", Values = "Charts!$B$2:$B$7", Categories = "Charts!$A$2:$A$7" }, new ChartSeries { Name = "Expenses", Values = "Charts!$C$2:$C$7", Categories = "Charts!$A$2:$A$7" } }, From = new ChartPosition { Col = 5, Row = 0 }, To = new ChartPosition { Col = 13, Row = 15 }, XAxis = new ChartAxis { Title = "Month" }, YAxis = new ChartAxis { Title = "Amount ($)", GridLines = true }, Legend = "b", Style = 2 });
        // Line chart on the same sheet
        ws.AddChart(new Chart { Type = "line", Title = "Sales Trend", Series = new List<ChartSeries> { new ChartSeries { Name = "Sales", Values = "Charts!$B$2:$B$7", Categories = "Charts!$A$2:$A$7", Color = Colors.ExcelBlue }, new ChartSeries { Name = "Profit", Values = "Charts!$D$2:$D$7", Categories = "Charts!$A$2:$A$7", Color = Colors.ExcelGreen } }, From = new ChartPosition { Col = 5, Row = 16 }, To = new ChartPosition { Col = 13, Row = 31 }, Legend = "b" });
        // Pie chart
        var ws2 = wb.AddSheet("Pie Chart");
        ws2.WriteColumn(1, 1, new List<CellValue> { "North", "South", "East", "West" });
        ws2.WriteColumn(1, 2, new List<CellValue> { 35, 25, 20, 20 });
        ws2.AddChart(new Chart { Type = "pie", Title = "Sales by Region", VaryColors = true, Series = new List<ChartSeries> { new ChartSeries { Name = "Region", Values = "Pie Chart!$B$1:$B$4", Categories = "Pie Chart!$A$1:$A$4" } }, From = new ChartPosition { Col = 3, Row = 0 }, To = new ChartPosition { Col = 11, Row = 15 }, Legend = "r" });
        await wb.WriteFile("./output/09_charts.xlsx");
    }

    // ============================================================
    // 10. IMAGES
    // ============================================================
    internal static async Task ExampleImages()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Images");
        ws.SetValue(1, 1, "Image below:");
        // Generate a 200x120 PNG showing a mini bar chart with Excel brand colors
        byte[] makePng()
        {
            int W = 200;
            int H = 120;
            // CRC32 table
            var crcTable = new int[256];
            for (int n = 0; n < 256; n++)
            {
                var c = n;
                for (int k = 0; k < 8; k++)
                    c = (c & 1) != 0 ? unchecked((int)3988292384u) ^ c >>> 1 : c >>> 1;
                crcTable[n] = c;
            }

            int crc32(byte[] buf, int seed = unchecked((int)4294967295u))
            {
                var c = seed;
                foreach (var b in buf)
                {
                    c = crcTable[(c ^ b) & 255] ^ c >>> 8;
                }

                return (c ^ unchecked((int)4294967295u)) >>> 0;
            }

            byte[] u32be(int n)
            {
                return Bytes(new int[] { n >>> 24, n >>> 16, n >>> 8, n });
            }

            byte[] chunk(string type, byte[] data)
            {
                var typeBytes = Encoding.UTF8.GetBytes(type);
                var crcBuf = new byte[(4 + data.Length)];
                typeBytes.CopyTo(crcBuf, 0);
                data.CopyTo(crcBuf, 4);
                var crc = u32be(crc32(crcBuf));
                var @out = new byte[(4 + 4 + data.Length + 4)];
                u32be(data.Length).CopyTo(@out, 0);
                typeBytes.CopyTo(@out, 4);
                data.CopyTo(@out, 8);
                crc.CopyTo(@out, 8 + data.Length);
                return @out;
            }

            // Colors: ExcelBlue, ExcelOrange, ExcelGreen, ExcelYellow, ExcelPurple
            List<List<int>> palette = new List<List<int>>
            {
                new List<int>
                {
                    68,
                    114,
                    196
                },
                new List<int>
                {
                    237,
                    125,
                    49
                },
                new List<int>
                {
                    112,
                    173,
                    71
                },
                new List<int>
                {
                    255,
                    192,
                    0
                },
                new List<int>
                {
                    127,
                    72,
                    204
                }
            };
            var barValues = new List<double>
            {
                0.55,
                0.8,
                0.45,
                0.95,
                0.65
            };
            var barCount = barValues.Count;
            double margin = 10;
            var barW = (int)Math.Floor((double)((W - margin * 2) / (double)barCount)) - 4;
            var maxBarH = H - margin * 2;
            // Build raw RGBA pixel rows
            var raw = new byte[((1 + W * 3) * H)];
            var pos = 0;
            for (int y = 0; y < H; y++)
            {
                raw[pos++] = (byte)0;
                for (int x = 0; x < W; x++)
                {
                    var r = 242;
                    var g = 242;
                    var b = 242;
                    for (int i = 0; i < barCount; i++)
                    {
                        var bx = margin + i * (barW + 4);
                        var bh = Round(barValues.At(i) * maxBarH);
                        var by = H - margin - bh;
                        if (x >= bx && x < bx + barW && y >= by && y < H - margin)
                        {
                            (r, g, b) = (palette.At(i % palette.Count)[0], palette.At(i % palette.Count)[1], palette.At(i % palette.Count)[2]);
                        }
                    }

                    raw[pos++] = (byte)r;
                    raw[pos++] = (byte)g;
                    raw[pos++] = (byte)b;
                }
            }

            var idat = Zlib(raw);
            var ihdrData = new byte[13];
            BinaryPrimitives.WriteInt32BigEndian(ihdrData, W);
            BinaryPrimitives.WriteInt32BigEndian(ihdrData.AsSpan(4), H);
            ihdrData[8] = (byte)8;
            ihdrData[9] = (byte)2;
            // compression, filter, interlace = 0
            var sig = new byte[]
            {
                137,
                80,
                78,
                71,
                13,
                10,
                26,
                10
            };
            var ihdr = chunk("IHDR", ihdrData);
            var idatChunk = chunk("IDAT", idat);
            var iend = chunk("IEND", new byte[0]);
            var total = sig.Length + ihdr.Length + idatChunk.Length + iend.Length;
            var png = new byte[total];
            var off = 0;
            foreach (var part in new List<byte[]>
            {
                sig,
                ihdr,
                idatChunk,
                iend
            }

            )
            {
                part.CopyTo(png, off);
                off += part.Length;
            }

            return png;
        }

        var pngBytes = makePng();
        Image img = new Image
        {
            Data = pngBytes,
            Format = "png",
            From = new ImagePosition
            {
                Col = 1,
                Row = 2,
                ColOff = 0,
                RowOff = 0
            },
            Width = 200,
            Height = 100,
            AltText = "Sample image"
        };
        ws.AddImage(img);
        await wb.WriteFile("./output/10_images.xlsx");
    }

    // ============================================================
    // 11. DATA VALIDATION
    // ============================================================
    internal static async Task ExampleDataValidation()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Validation");
        ws.WriteRow(1, 1, new List<CellValue> { "Name", "Status", "Score", "Date", "Email" });
        ws.SetStyle(1, 1, Styles.TableHeader);
        ws.SetStyle(1, 2, Styles.TableHeader);
        ws.SetStyle(1, 3, Styles.TableHeader);
        ws.SetStyle(1, 4, Styles.TableHeader);
        ws.SetStyle(1, 5, Styles.TableHeader);
        // Dropdown list
        ws.AddDataValidation("B2:B20", new DataValidation { Type = "list", List = new List<string> { "Active", "Inactive", "Pending", "Archived" }, ShowDropDown = true, ShowErrorAlert = true, ErrorTitle = "Invalid Status", Error = "Please select a valid status from the dropdown.", ShowInputMessage = true, PromptTitle = "Status", Prompt = "Select the item status." });
        // Number range validation
        ws.AddDataValidation("C2:C20", new DataValidation { Type = "whole", Operator = "between", Formula1 = "0", Formula2 = "100", ShowErrorAlert = true, ErrorTitle = "Invalid Score", Error = "Score must be between 0 and 100.", AllowBlank = true });
        // Date validation
        ws.AddDataValidation("D2:D20", new DataValidation { Type = "date", Operator = "greaterThan", Formula1 = "TODAY()", ShowErrorAlert = true, ErrorTitle = "Invalid Date", Error = "Date must be in the future." });
        // Text length validation
        ws.AddDataValidation("A2:A20", new DataValidation { Type = "textLength", Operator = "between", Formula1 = "2", Formula2 = "50", ShowErrorAlert = true, ErrorTitle = "Name too short/long", Error = "Name must be 2–50 characters." });
        // Custom formula validation (no spaces in email)
        ws.AddDataValidation("E2:E20", new DataValidation { Type = "custom", Formula1 = "ISNUMBER(FIND(\"@\",E2))", ShowErrorAlert = true, ErrorTitle = "Invalid Email", Error = "Must contain @." });
        for (int c = 1; c <= 5; c++)
            ws.SetColumnWidth(c, 18);
        await wb.WriteFile("./output/11_validation.xlsx");
    }

    // ============================================================
    // 12. SPARKLINES
    // ============================================================
    internal static async Task ExampleSparklines()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Sparklines");
        ws.WriteRow(1, 1, new List<CellValue> { "Item", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Trend", "Bar" });
        ws.SetStyle(1, 1, Styles.TableHeader);
        for (int c = 2; c <= 9; c++)
            ws.SetStyle(1, c, Styles.TableHeader);
        var rows = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Product A",
                10,
                15,
                13,
                18,
                22,
                20
            },
            new List<CellValue>
            {
                "Product B",
                5,
                8,
                12,
                9,
                14,
                16
            },
            new List<CellValue>
            {
                "Product C",
                20,
                18,
                21,
                17,
                19,
                23
            }
        };
        rows.ForEach((row, i) =>
        {
            ws.WriteRow(i + 2, 1, row);
            var r = i + 2;
            // Line sparkline
            ws.AddSparkline(new Sparkline { Type = "line", DataRange = $"B{Str(r)}:G{Str(r)}", Location = $"H{Str(r)}", Color = Colors.ExcelBlue, HighColor = Colors.Green, LowColor = Colors.Red, ShowHigh = true, ShowLow = true, ShowMarkers = true });
            // Bar sparkline
            ws.AddSparkline(new Sparkline { Type = "bar", DataRange = $"B{Str(r)}:G{Str(r)}", Location = $"I{Str(r)}", Color = Colors.ExcelOrange ?? "FFED7D31", NegativeColor = Colors.Red, ShowNegative = true });
        });
        ws.SetColumnWidth(1, 15);
        ws.SetColumnWidth(8, 20);
        ws.SetColumnWidth(9, 20);
        await wb.WriteFile("./output/12_sparklines.xlsx");
    }

    // ============================================================
    // 13. PAGE SETUP, HEADERS & FOOTERS
    // ============================================================
    internal static async Task ExamplePageSetup()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Page Setup");
        // Fill with sample data
        for (int r = 1; r <= 100; r++)
        {
            ws.WriteRow(r, 1, new List<CellValue> { $"Row {Str(r)}", r * 10, r * 20, r * 30 });
        }

        ws.PageSetup = new PageSetup
        {
            PaperSize = 9,
            Orientation = "landscape",
            FitToPage = true,
            FitToWidth = 1,
            FitToHeight = 0,
            HorizontalDpi = 300,
            VerticalDpi = 300
        };
        ws.PageMargins = new PageMargins
        {
            Left = 0.5,
            Right = 0.5,
            Top = 0.75,
            Bottom = 0.75,
            Header = 0.3,
            Footer = 0.3
        };
        ws.HeaderFooter = new HeaderFooter
        {
            OddHeader = "&L&\"Calibri,Bold\"My Company&C&[Tab]&RConfidential",
            OddFooter = "&LPrinted: &D&CPage &P of &N&R&[Path]&[File]",
            DifferentFirst = true,
            FirstHeader = "&C&\"Calibri,Bold\"&18Cover Page",
            FirstFooter = "&CConfidential"
        };
        ws.PrintOptions = new PrintOptions
        {
            GridLines = false,
            Headings = false,
            CenterHorizontal = true
        };
        await wb.WriteFile("./output/13_page_setup.xlsx");
    }

    // ============================================================
    // 14. SHEET PROTECTION
    // ============================================================
    internal static async Task ExampleProtection()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Protected");
        ws.SetValue(1, 1, "This cell is locked (default)");
        ws.SetCell(2, 1, new Cell { Value = "This cell is editable", Style = new CellStyle { Locked = false, Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "FFFFFF00" } } });
        ws.Protection = new SheetProtection
        {
            Sheet = true,
            Password = "secret",
            SelectLockedCells = true,
            SelectUnlockedCells = true,
            FormatCells = true,
            InsertRows = true,
            DeleteRows = true,
            Sort = true,
            AutoFilter = true
        };
        await wb.WriteFile("./output/14_protection.xlsx");
    }

    // ============================================================
    // 15. NAMED RANGES & MULTIPLE SHEETS
    // ============================================================
    internal static async Task ExampleNamedRanges()
    {
        var wb = new Workbook();
        var wsData = wb.AddSheet("Data");
        wsData.WriteColumn(1, 1, new List<CellValue> { 100, 200, 300, 400, 500 });
        wsData.WriteColumn(1, 2, new List<CellValue> { "Alpha", "Beta", "Gamma", "Delta", "Epsilon" });
        // Workbook-scoped named ranges
        wb.AddNamedRange(new NamedRange { Name = "SalesData", Ref = "Data!$A$1:$A$5" });
        wb.AddNamedRange(new NamedRange { Name = "ProductNames", Ref = "Data!$B$1:$B$5", Comment = "Product name list" });
        // Sheet-scoped named range
        wb.AddNamedRange(new NamedRange { Name = "LocalTotal", Ref = "Data!$A$6", Scope = "Data" });
        var wsSummary = wb.AddSheet("Summary");
        wsSummary.SetFormula(1, 1, "SUM(SalesData)");
        wsSummary.SetFormula(2, 1, "AVERAGE(SalesData)");
        wsSummary.SetFormula(3, 1, "MAX(SalesData)");
        wsSummary.SetFormula(1, 3, "INDEX(ProductNames,MATCH(MAX(SalesData),SalesData,0))");
        // Hidden sheet
        var wsConfig = wb.AddSheet("Config", new WorksheetOptions { State = "hidden" });
        wsConfig.SetValue(1, 1, "This sheet is hidden");
        await wb.WriteFile("./output/15_named_ranges.xlsx");
        // Round-trip: read back and verify named ranges are preserved
        var wb2 = await Workbook.FromFile("./output/15_named_ranges.xlsx");
        var ranges = wb2.GetNamedRanges();
        if (ranges.Count != 3)
            throw new InvalidOperationException($"Expected 3 named ranges, got {Str(ranges.Count)}");
        var sales = wb2.GetNamedRange("SalesData");
        if (sales == null || sales.Ref != "Data!$A$1:$A$5")
            throw new InvalidOperationException($"SalesData: {Json(sales)}");
        var products = wb2.GetNamedRange("ProductNames");
        if (products == null || products.Comment != "Product name list")
            throw new InvalidOperationException($"ProductNames comment: {Json(products)}");
        var local = wb2.GetNamedRange("LocalTotal");
        if (local == null || local.Scope != "Data")
            throw new InvalidOperationException($"LocalTotal scope: {Json(local)}");
        // Dirty round-trip: modify + re-save + read back
        wb2.MarkDirty("Data");
        wb2.GetSheet("Data").SetValue(6, 1, 1500);
        wb2.AddNamedRange(new NamedRange { Name = "NewRange", Ref = "Summary!$A$1:$A$3" });
        var dirtyBytes = await wb2.Build();
        var wb3 = await Workbook.FromBytes(dirtyBytes);
        if (wb3.GetNamedRanges().Count != 4)
            throw new InvalidOperationException($"Dirty: expected 4 ranges, got {Str(wb3.GetNamedRanges().Count)}");
        if (wb3.GetNamedRange("NewRange") == null)
            throw new InvalidOperationException("NewRange missing after dirty round-trip");
        // Remove a named range
        wb3.RemoveNamedRange("NewRange");
        if (wb3.GetNamedRanges().Count != 3)
            throw new InvalidOperationException("removeNamedRange failed");
    }

    // ============================================================
    // 16. AUTO FILTER, OUTLINING, GROUPING
    // ============================================================
    internal static async Task ExampleAutofilter()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("AutoFilter");
        ws.WriteRow(1, 1, new List<CellValue> { "Region", "Product", "Q1", "Q2", "Q3", "Q4" });
        ws.SetStyle(1, 1, Styles.TableHeader);
        for (int c = 2; c <= 6; c++)
            ws.SetStyle(1, c, Styles.TableHeader);
        var data = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "North",
                "Widget",
                100,
                120,
                110,
                130
            },
            new List<CellValue>
            {
                "South",
                "Widget",
                80,
                90,
                85,
                95
            },
            new List<CellValue>
            {
                "North",
                "Gadget",
                200,
                210,
                205,
                220
            },
            new List<CellValue>
            {
                "South",
                "Gadget",
                150,
                160,
                155,
                170
            },
            new List<CellValue>
            {
                "East",
                "Widget",
                60,
                70,
                65,
                80
            },
            new List<CellValue>
            {
                "West",
                "Gadget",
                120,
                130,
                125,
                140
            }
        };
        ws.WriteArray(2, 1, data);
        ws.AutoFilter = new AutoFilter
        {
            Ref = "A1:F1"
        };
        // Row grouping (outline)
        ws.SetRow(2, new RowDef { OutlineLevel = 1 });
        ws.SetRow(3, new RowDef { OutlineLevel = 1 });
        ws.SetRow(4, new RowDef { OutlineLevel = 2 });
        ws.SetRow(5, new RowDef { OutlineLevel = 2 });
        for (int c = 1; c <= 6; c++)
            ws.SetColumnWidth(c, 14);
        await wb.WriteFile("./output/16_autofilter.xlsx");
    }

    // ============================================================
    // 17. HYPERLINKS
    // ============================================================
    internal static async Task ExampleHyperlinks()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Hyperlinks");
        var blueUnderline = Builders.Style().FontColor(Colors.Blue).Underline().Build();
        ws.SetCell(1, 1, new Cell { Value = "Visit Google", Style = blueUnderline, Hyperlink = new Hyperlink { Href = "https://www.google.com", Tooltip = "Go to Google" } });
        ws.SetCell(2, 1, new Cell { Value = "Email Us", Style = blueUnderline, Hyperlink = new Hyperlink { Href = "mailto:hello@example.com" } });
        ws.SetCell(3, 1, new Cell { Value = "Go to Sheet2!A1", Style = blueUnderline, Hyperlink = new Hyperlink { Href = "#Sheet2!A1", Tooltip = "Navigate to Sheet2" } });
        var ws2 = wb.AddSheet("Sheet2");
        ws2.SetValue(1, 1, "You navigated here!");
        await wb.WriteFile("./output/17_hyperlinks.xlsx");
    }

    // ============================================================
    // 18. COMMENTS
    // ============================================================
    internal static async Task ExampleComments()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Comments");
        ws.SetCell(1, 1, new Cell { Value = "Hover for comment", Comment = new Comment { Text = "This is a cell comment.", Author = "ExcelForge" } });
        ws.SetCell(3, 3, new Cell { Value = 42, Comment = new Comment { Text = "The answer to life, the universe, and everything.", Author = "Deep Thought" } });
        await wb.WriteFile("./output/18_comments.xlsx");
    }

    // ============================================================
    // 19. COMPLETE FINANCIAL REPORT EXAMPLE
    // ============================================================
    internal static async Task ExampleFinancialReport()
    {
        var wb = new Workbook();
        wb.Properties = new WorkbookProperties
        {
            Title = "Q4 2024 Financial Report",
            Author = "Finance Team",
            Company = "Acme Corp",
            Category = "Financial"
        };
        var ws = wb.AddSheet("P&L Statement");
        // Title
        ws.SetCell(1, 1, new Cell { Value = "ACME CORP — Q4 2024 P&L", Style = Builders.Style().Bold().FontSize(16).Build() });
        ws.Merge(1, 1, 1, 5);
        // Headers
        ws.WriteRow(3, 1, new List<CellValue> { "", "Q1 2024", "Q2 2024", "Q3 2024", "Q4 2024" });
        for (int c = 1; c <= 5; c++)
            ws.SetStyle(3, c, Styles.TableHeader);
        // Revenue section
        ws.SetCell(4, 1, new Cell { Value = "REVENUE", Style = Builders.Style().Bold().Bg("FFD9E1F2").Build() });
        ws.Merge(4, 1, 4, 5);
        var revenueRows = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Product Sales",
                1200000,
                1350000,
                1100000,
                1500000
            },
            new List<CellValue>
            {
                "Services",
                300000,
                320000,
                350000,
                380000
            },
            new List<CellValue>
            {
                "Other Revenue",
                50000,
                60000,
                55000,
                70000
            }
        };
        revenueRows.ForEach((row, i) =>
        {
            var r = 5 + i;
            ws.SetValue(r, 1, Str(row.At(0)));
            for (int c = 1; c <= 4; c++)
            {
                ws.SetValue(r, c + 1, row.At(c));
                ws.SetStyle(r, c + 1, Builders.Style().NumFmt(NumFmt.Currency).Build());
            }
        });
        // Total Revenue (formula row)
        ws.SetCell(8, 1, new Cell { Value = "Total Revenue", Style = Builders.Style().Bold().Build() });
        for (int c = 2; c <= 5; c++)
        {
            ws.SetCell(8, c, new Cell { Formula = $"SUM({CharString(64 + c)}5:{CharString(64 + c)}7)", Style = Builders.Style().Bold().NumFmt(NumFmt.Currency).BorderTop("thin").Build() });
        }

        // Expenses section
        ws.SetCell(10, 1, new Cell { Value = "EXPENSES", Style = Builders.Style().Bold().Bg("FFFCE4D6").Build() });
        ws.Merge(10, 1, 10, 5);
        var expenseRows = new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Cost of Goods",
                600000,
                680000,
                550000,
                750000
            },
            new List<CellValue>
            {
                "Operating Exp",
                200000,
                210000,
                220000,
                230000
            },
            new List<CellValue>
            {
                "Marketing",
                80000,
                90000,
                85000,
                100000
            },
            new List<CellValue>
            {
                "R&D",
                50000,
                55000,
                60000,
                65000
            }
        };
        expenseRows.ForEach((row, i) =>
        {
            var r = 11 + i;
            ws.SetValue(r, 1, Str(row.At(0)));
            for (int c = 1; c <= 4; c++)
            {
                ws.SetValue(r, c + 1, row.At(c));
                ws.SetStyle(r, c + 1, Builders.Style().NumFmt(NumFmt.Currency).Build());
            }
        });
        // Total Expenses
        ws.SetCell(15, 1, new Cell { Value = "Total Expenses", Style = Builders.Style().Bold().Build() });
        for (int c = 2; c <= 5; c++)
        {
            ws.SetCell(15, c, new Cell { Formula = $"SUM({CharString(64 + c)}11:{CharString(64 + c)}14)", Style = Builders.Style().Bold().NumFmt(NumFmt.Currency).BorderTop("thin").Build() });
        }

        // Net Income
        ws.SetCell(17, 1, new Cell { Value = "NET INCOME", Style = Builders.Style().Bold().FontSize(12).Build() });
        for (int c = 2; c <= 5; c++)
        {
            var col = CharString(64 + c);
            ws.SetCell(17, c, new Cell { Formula = $"{Str(col)}8-{Str(col)}15", Style = Builders.Style().Bold().FontSize(12).NumFmt(NumFmt.Currency).Border("medium").Bg("FF70AD47").FontColor(Colors.White).Build() });
        }

        // Margin row
        ws.SetCell(18, 1, new Cell { Value = "Net Margin %", Style = Builders.Style().Bold().Build() });
        for (int c = 2; c <= 5; c++)
        {
            var col = CharString(64 + c);
            ws.SetCell(18, c, new Cell { Formula = $"{Str(col)}17/{Str(col)}8", Style = Builders.Style().Bold().NumFmt(NumFmt.Percent2).Build() });
        }

        // Conditional formatting on net income
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B17:E17", Type = "cellIs", Operator = "greaterThan", Formula = "0", Style = Builders.Style().FontColor(Colors.Green).Build(), Priority = 1 });
        // Column widths
        ws.SetColumnWidth(1, 22);
        for (int c = 2; c <= 5; c++)
            ws.SetColumnWidth(c, 16);
        // Freeze pane
        ws.Freeze(3, 1);
        // Chart sheet
        var wsChart = wb.AddSheet("Charts");
        wsChart.WriteRow(1, 1, new List<CellValue> { "Quarter", "Revenue", "Expenses", "Net Income" });
        new List<List<CellValue>>
        {
            new List<CellValue>
            {
                "Q1",
                1550000,
                930000,
                620000
            },
            new List<CellValue>
            {
                "Q2",
                1730000,
                1035000,
                695000
            },
            new List<CellValue>
            {
                "Q3",
                1505000,
                915000,
                590000
            },
            new List<CellValue>
            {
                "Q4",
                1950000,
                1145000,
                805000
            }
        }.ForEach((row, i) =>
        {
            wsChart.WriteRow(i + 2, 1, row);
        });
        wsChart.AddChart(new Chart { Type = "columnStacked", Title = "Quarterly Financial Performance", Series = new List<ChartSeries> { new ChartSeries { Name = "Revenue", Values = "Charts!$B$2:$B$5", Categories = "Charts!$A$2:$A$5", Color = Colors.ExcelBlue }, new ChartSeries { Name = "Expenses", Values = "Charts!$C$2:$C$5", Categories = "Charts!$A$2:$A$5", Color = Colors.ExcelOrange ?? "FFED7D31" } }, From = new ChartPosition { Col = 5, Row = 1 }, To = new ChartPosition { Col = 14, Row = 18 }, XAxis = new ChartAxis { Title = "Quarter" }, YAxis = new ChartAxis { Title = "Amount ($)" }, Legend = "b", Style = 2 });
        await wb.WriteFile("./output/19_financial_report.xlsx");
    }

    // ============================================================
    // 20. LOAD EXISTING TABLE (ErrorsAndWarnings.xlsx)
    // ============================================================
    internal static async Task ExampleLoadTable()
    {
        var wb = await Workbook.FromFile("./src/test/ErrorsAndWarnings.xlsx");
        var sheetNames = wb.GetSheetNames();
        Log("  Sheets:", sheetNames);
        var ws = wb.GetSheet(sheetNames.At(0));
        if (ws == null)
            throw new InvalidOperationException("No sheet found");
        var tables = ws.GetTables();
        Log("  Tables found:", tables.Count);
        if (tables.Count == 0)
            throw new InvalidOperationException("No tables found — table loading is broken");
        var table = tables.At(0);
        if (table == null)
            throw new InvalidOperationException("No table found");
        Log("  Table:", table.Name, "ref:", table.Ref, "columns:", table.Columns.Select((c) => c.Name).ToList());
        // Extend the table with new data rows
        var parts1 = ParseRangeHelper(table.Ref);
        var startRow = parts1.StartRow;
        var startCol = parts1.StartCol;
        var endRow = parts1.EndRow;
        var endCol = parts1.EndCol;
        var newRow = endRow + 1;
        ws.WriteRow(newRow, startCol, new List<CellValue> { "New Error", "TestModule", "critical", DateTime.UtcNow, "Added by test" });
        // Update table ref to include the new row
        var startColLetter = ColIndexToLetterHelper(startCol);
        var endColLetter = ColIndexToLetterHelper(endCol);
        table.Ref = $"{Str(startColLetter)}{Str(startRow)}:{Str(endColLetter)}{Str(newRow)}";
        Log("  Updated table ref:", table.Ref);
        wb.MarkDirty(sheetNames.At(0));
        await wb.WriteFile("./output/20_loaded_table.xlsx");
        // Verify round-trip: reload with ExcelForge and check data
        var wb2 = await Workbook.FromFile("./output/20_loaded_table.xlsx");
        var ws2 = wb2.GetSheet(sheetNames.At(0));
        var tables2 = ws2.GetTables();
        if (tables2.Count == 0)
            throw new InvalidOperationException("Round-trip failed: no tables in re-loaded file");
        Log("  Round-trip OK, tables:", tables2.Count);
        // Verify ExcelForge can read back the written values
        List<object> efVals = [];
        for (int c = 1; c <= 12; c++)
        {
            var cell = ws2.GetCell(newRow, c);
            var v = cell.Value switch { CellValue.Number n => (object)n.Value, null => null, var other => other.ToString() };
            efVals.Add(v == null ? null : v);
        }

        Log("  ExcelForge read-back row", newRow, ":", efVals.SliceRange(0, 5));
        if ((string)efVals.At(0) != "New Error")
            throw new InvalidOperationException("ExcelForge read-back mismatch col A: " + Str((string)efVals.At(0)));
        if ((string)efVals.At(1) != "TestModule")
            throw new InvalidOperationException("ExcelForge read-back mismatch col B: " + Str((string)efVals.At(1)));
        if ((string)efVals.At(2) != "critical")
            throw new InvalidOperationException("ExcelForge read-back mismatch col C: " + Str((string)efVals.At(2)));
        if (efVals.At(3) is not double)
            throw new InvalidOperationException("ExcelForge read-back mismatch col D (expected number): " + Str(efVals.At(3)));
        if ((string)efVals.At(4) != "Added by test")
            throw new InvalidOperationException("ExcelForge read-back mismatch col E: " + Str((string)efVals.At(4)));
        // Verify with OpenXML SDK via C# reader
        try
        {
            var cmd = $"dotnet run validatorReadData.cs output/20_loaded_table.xlsx ErrorsAndWarnings {Str(newRow)} 1 12";
            var @out = ExecSync(cmd, new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            // Extract JSON array from output (skip any dotnet warnings)
            var jsonStart = @out.IndexOf("[");
            var jsonEnd = @out.LastIndexOf("]");
            if (jsonStart < 0 || jsonEnd < 0)
                throw new InvalidOperationException("C# reader returned no JSON: " + @out.SliceRange(0, 200));
            List<object> csharpVals = ParseJson<List<System.Text.Json.JsonElement>>(@out.SliceRange(jsonStart, jsonEnd + 1)).Select(e => e.ValueKind == System.Text.Json.JsonValueKind.Null ? null : e.ValueKind == System.Text.Json.JsonValueKind.Number ? (object)e.GetDouble() : e.ToString()).ToList();
            Log("  C# OpenXML read-back row", newRow, ":", csharpVals.SliceRange(0, 5));
            // Compare ExcelForge vs C# results
            var expected = new List<object>
            {
                "New Error",
                "TestModule",
                "critical",
                efVals.At(3),
                "Added by test"
            };
            for (int i = 0; i < expected.Count; i++)
            {
                var ev = expected.At(i);
                var cv = csharpVals.At(i);
                if (ev is double && cv is double)
                {
                    if (Math.Abs((double)ev - (double)cv) > 0.001)
                        throw new InvalidOperationException($"C# mismatch col {Str(i + 1)}: expected {Str(ev)}, got {Str(cv)}");
                }
                else if (!Equals(ev, cv))
                {
                    throw new InvalidOperationException($"C# mismatch col {Str(i + 1)}: expected {Json(ev)}, got {Json(cv)}");
                }
            }

            // Remaining columns should be null
            for (int i = 5; i < 12; i++)
            {
                if (csharpVals.At(i) != null)
                    throw new InvalidOperationException($"C# col {Str(i + 1)} expected null, got {Json(csharpVals.At(i))}");
            }

            Log("  C# OpenXML verification: all values match ✓");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("mismatch") == true || e.Message?.Contains("expected null") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  C# OpenXML verification skipped (dotnet not available):", e.Message?.SplitParts("\n").At(0));
        }
    }

    // helpers used by the test (re-import the utility)
    internal static CellRange ParseRangeHelper(string @ref)
    {
        var parts2 = @ref.SplitParts(":");
        var start = parts2.At(0);
        var end = parts2.At(1);
        var s = ParseCellRef(start);
        var e = ParseCellRef(end);
        return new CellRange
        {
            StartRow = s.Row,
            StartCol = s.Col,
            EndRow = e.Row,
            EndCol = e.Col
        };
    }

    internal static CellPosition ParseCellRef(string @ref)
    {
        var m = @ref.MatchGroups(Rx("^([A-Z]+)(\\d+)$", ""));
        if (m == null)
            throw new InvalidOperationException("Invalid ref: " + @ref);
        var col = 0;
        foreach (var ch in m.At(1))
        {
            col = col * 26 + ((int)ch - 64);
        }

        return new CellPosition
        {
            Row = ParseInt(m.At(2), 10),
            Col = col
        };
    }

    internal static string ColIndexToLetterHelper(int col)
    {
        var s = "";
        while (col > 0)
        {
            var r = (col - 1) % 26;
            s = CharString(65 + r) + s;
            col = (int)Math.Floor((double)((col - 1) / (double)26));
        }

        return s;
    }

    // ============================================================
    // 21. PIVOT TABLE — generate, round-trip, and C# validate
    // ============================================================
    internal static async Task ExamplePivotTable()
    {
        var wb = new Workbook();
        wb.Properties = new WorkbookProperties
        {
            Title = "Pivot Table Demo",
            Author = "ExcelForge"
        };
        // ── Source data sheet ──────────────────────────────────────────────────────
        var wsData = wb.AddSheet("Data");
        wsData.WriteRow(1, 1, new List<CellValue> { "Region", "Product", "Sales", "Units" });
        wsData.WriteRow(2, 1, new List<CellValue> { "North", "Widget", 100, 10 });
        wsData.WriteRow(3, 1, new List<CellValue> { "North", "Gadget", 200, 20 });
        wsData.WriteRow(4, 1, new List<CellValue> { "South", "Widget", 300, 30 });
        wsData.WriteRow(5, 1, new List<CellValue> { "South", "Gadget", 500, 50 });
        // ── Pivot sheet ────────────────────────────────────────────────────────────
        var wsPivot = wb.AddSheet("Summary");
        wsPivot.AddPivotTable(new PivotTable { Name = "SalesBreakdown", SourceSheet = "Data", SourceRef = "A1:D5", TargetCell = "A1", RowFields = new List<string> { "Region" }, ColFields = new List<string> { "Product" }, DataFields = new List<PivotDataField> { new PivotDataField { Field = "Sales", Name = "Sum of Sales", Func = "sum" } }, Style = "PivotStyleMedium9" });
        await wb.WriteFile("./output/21_pivot_table.xlsx");
        // ── ExcelForge round-trip ──────────────────────────────────────────────────
        var wb2 = await Workbook.FromFile("./output/21_pivot_table.xlsx");
        var names = wb2.GetSheetNames();
        if (!names.Contains("Data"))
            throw new InvalidOperationException("Round-trip: missing Data sheet");
        if (!names.Contains("Summary"))
            throw new InvalidOperationException("Round-trip: missing Summary sheet");
        var wsData2 = wb2.GetSheet("Data");
        if (!Equals(wsData2.GetCell(1, 1).Value, (CellValue)"Region"))
            throw new InvalidOperationException("Round-trip: header mismatch");
        if (!Equals(wsData2.GetCell(2, 1).Value, (CellValue)"North"))
            throw new InvalidOperationException("Round-trip: data mismatch");
        Log("  ExcelForge round-trip: OK");
        // ── C# OpenXML SDK validation ─────────────────────────────────────────────
        try
        {
            var @out = ExecSync("dotnet run validator.cs output/21_pivot_table.xlsx", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            var jsonStart = @out.IndexOf("[");
            var jsonEnd = @out.LastIndexOf("]");
            if (jsonStart < 0)
                throw new InvalidOperationException("C# validator returned no JSON: " + @out.SliceRange(0, 200));
            List<object> errors = ParseJson<List<object>>(@out.SliceRange(jsonStart, jsonEnd + 1));
            if (errors.Count > 0)
            {
                Log("  C# validation errors:", Json(errors));
                throw new InvalidOperationException($"C# OpenXML validation failed with {Str(errors.Count)} error(s)");
            }

            Log("  C# OpenXML validation: OK (no errors)");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("validation failed") == true || e.Message?.Contains("no JSON") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  C# OpenXML validation skipped (dotnet not available):", e.Message?.SplitParts("\n").At(0));
        }
    }

    // ============================================================
    // 22. VBA MACROS
    // ============================================================
    internal static async Task ExampleVba()
    {
        var wb = new Workbook();
        wb.Properties = new WorkbookProperties
        {
            Title = "VBA Macro Demo",
            Author = "ExcelForge"
        };
        var ws = wb.AddSheet("Sheet1");
        ws.SetValue(1, 1, "Hello");
        ws.SetValue(2, 1, "Click the button to run the macro!");
        // Create a VBA project with a simple macro
        var vba = new VbaProject();
        vba.AddModule(new VbaModule { Name = "Module1", Type = "standard", Code = "Sub HelloWorld()\r\n    MsgBox \"Hello from ExcelForge VBA!\"\r\nEnd Sub\r\n" });
        wb.VbaProject = vba;
        await wb.WriteFile("./output/22_vba_macros.xlsm");
        // ── ExcelForge round-trip ──────────────────────────────────────────────────
        var wb2 = await Workbook.FromFile("./output/22_vba_macros.xlsm");
        if (wb2.VbaProject == null)
            throw new InvalidOperationException("Round-trip: VBA project missing");
        var mod = wb2.VbaProject.GetModule("Module1");
        if (mod == null)
            throw new InvalidOperationException("Round-trip: Module1 missing");
        if (!mod.Code.Contains("HelloWorld"))
            throw new InvalidOperationException("Round-trip: macro code missing");
        Log("  ExcelForge VBA round-trip: OK");
        // ── Modify and re-save ────────────────────────────────────────────────────
        wb2.VbaProject.AddModule(new VbaModule { Name = "Module2", Type = "standard", Code = "Sub GoodbyeWorld()\r\n    MsgBox \"Goodbye!\"\r\nEnd Sub\r\n" });
        await wb2.WriteFile("./output/22_vba_macros_modified.xlsm");
        // Verify second round-trip
        var wb3 = await Workbook.FromFile("./output/22_vba_macros_modified.xlsm");
        if (wb3.VbaProject == null)
            throw new InvalidOperationException("Round-trip 2: VBA project missing");
        if (wb3.VbaProject.GetModule("Module1") == null)
            throw new InvalidOperationException("Round-trip 2: Module1 missing");
        if (wb3.VbaProject.GetModule("Module2") == null)
            throw new InvalidOperationException("Round-trip 2: Module2 missing");
        Log("  ExcelForge VBA round-trip (modified): OK");
        // ── C# OpenXML SDK validation ─────────────────────────────────────────────
        try
        {
            var @out = ExecSync("dotnet run validator.cs output/22_vba_macros.xlsm", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            var jsonStart = @out.IndexOf("[");
            var jsonEnd = @out.LastIndexOf("]");
            if (jsonStart < 0)
                throw new InvalidOperationException("C# validator returned no JSON: " + @out.SliceRange(0, 200));
            List<object> errors = ParseJson<List<object>>(@out.SliceRange(jsonStart, jsonEnd + 1));
            if (errors.Count > 0)
            {
                Log("  C# validation errors:", Json(errors));
                throw new InvalidOperationException($"C# OpenXML validation failed with {Str(errors.Count)} error(s)");
            }

            Log("  C# OpenXML validation: OK (no errors)");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("validation failed") == true || e.Message?.Contains("no JSON") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  C# OpenXML validation skipped (dotnet not available):", e.Message?.SplitParts("\n").At(0));
        }
    }

    internal static async Task ExampleVbaComplex()
    {
        var wb = new Workbook();
        wb.Properties = new WorkbookProperties
        {
            Title = "Complex VBA Demo",
            Author = "ExcelForge"
        };
        // Multiple sheets
        var ws1 = wb.AddSheet("Dashboard");
        ws1.SetValue(1, 1, "Sales Dashboard");
        ws1.SetValue(2, 1, "Region");
        ws1.SetValue(2, 2, "Sales");
        ws1.SetValue(2, 3, "Target");
        ws1.SetValue(3, 1, "North");
        ws1.SetValue(3, 2, 45000);
        ws1.SetValue(3, 3, 50000);
        ws1.SetValue(4, 1, "South");
        ws1.SetValue(4, 2, 38000);
        ws1.SetValue(4, 3, 35000);
        ws1.SetValue(5, 1, "East");
        ws1.SetValue(5, 2, 52000);
        ws1.SetValue(5, 3, 48000);
        ws1.SetValue(6, 1, "West");
        ws1.SetValue(6, 2, 41000);
        ws1.SetValue(6, 3, 45000);
        var ws2 = wb.AddSheet("Config");
        ws2.SetValue(1, 1, "HighlightThreshold");
        ws2.SetValue(1, 2, 0.9);
        ws2.SetValue(2, 1, "ReportTitle");
        ws2.SetValue(2, 2, "Quarterly Review");
        // VBA project with all module types
        var vba = new VbaProject();
        // Standard module with utility functions
        vba.AddModule(new VbaModule { Name = "MathUtils", Type = "standard", Code = new List<string> { "Public Function PercentOfTarget(actual As Double, target As Double) As Double", "    If target = 0 Then", "        PercentOfTarget = 0", "    Else", "        PercentOfTarget = actual / target", "    End If", "End Function", "", "Public Function FormatAsCurrency(value As Double) As String", "    FormatAsCurrency = Format(value, \"$#,##0.00\")", "End Function", "", "Public Sub HighlightCell(rng As Range, threshold As Double)", "    If rng.Value >= threshold Then", "        rng.Interior.Color = RGB(198, 239, 206)", "    Else", "        rng.Interior.Color = RGB(255, 199, 206)", "    End If", "End Sub" }.JoinText("\r\n") + "\r\n" });
        // Standard module with main subroutines
        vba.AddModule(new VbaModule { Name = "ReportMacros", Type = "standard", Code = new List<string> { "Public Sub GenerateReport()", "    Dim ws As Worksheet", "    Set ws = ThisWorkbook.Sheets(\"Dashboard\")", "    Dim threshold As Double", "    threshold = ThisWorkbook.Sheets(\"Config\").Range(\"B1\").Value", "    ", "    Dim lastRow As Long", "    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row", "    ", "    Dim i As Long", "    For i = 3 To lastRow", "        Dim pct As Double", "        pct = PercentOfTarget(ws.Cells(i, 2).Value, ws.Cells(i, 3).Value)", "        ws.Cells(i, 4).Value = pct", "        ws.Cells(i, 4).NumberFormat = \"0.0%\"", "        HighlightCell ws.Cells(i, 4), threshold", "    Next i", "    ", "    MsgBox \"Report generated for \" & (lastRow - 2) & \" regions.\", vbInformation", "End Sub", "", "Public Sub ClearReport()", "    Dim ws As Worksheet", "    Set ws = ThisWorkbook.Sheets(\"Dashboard\")", "    Dim lastRow As Long", "    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row", "    If lastRow >= 3 Then", "        ws.Range(ws.Cells(3, 4), ws.Cells(lastRow, 4)).ClearContents", "        ws.Range(ws.Cells(3, 4), ws.Cells(lastRow, 4)).Interior.ColorIndex = xlNone", "    End If", "End Sub" }.JoinText("\r\n") + "\r\n" });
        // Class module
        vba.AddModule(new VbaModule { Name = "RegionStats", Type = "class", Code = new List<string> { "Private pName As String", "Private pSales As Double", "Private pTarget As Double", "", "Public Property Get Name() As String", "    Name = pName", "End Property", "", "Public Property Let Name(value As String)", "    pName = value", "End Property", "", "Public Property Get Sales() As Double", "    Sales = pSales", "End Property", "", "Public Property Let Sales(value As Double)", "    pSales = value", "End Property", "", "Public Property Get Target() As Double", "    Target = pTarget", "End Property", "", "Public Property Let Target(value As Double)", "    pTarget = value", "End Property", "", "Public Function Achievement() As Double", "    If pTarget = 0 Then", "        Achievement = 0", "    Else", "        Achievement = pSales / pTarget", "    End If", "End Function" }.JoinText("\r\n") + "\r\n" });
        wb.VbaProject = vba;
        await wb.WriteFile("./output/23_vba_complex.xlsm");
        // ── Round-trip 1: verify all modules survive ──────────────────────────────
        var wb2 = await Workbook.FromFile("./output/23_vba_complex.xlsm");
        if (wb2.VbaProject == null)
            throw new InvalidOperationException("RT1: VBA project missing");
        var moduleNames = wb2.VbaProject.Modules.Select((m) => m.Name).ToList();
        foreach (var expected in new List<string>
        {
            "MathUtils",
            "ReportMacros",
            "RegionStats",
            "ThisWorkbook",
            "Dashboard",
            "Config"
        }

        )
        {
            if (!moduleNames.Contains(expected))
                throw new InvalidOperationException($"RT1: module \"{Str(expected)}\" missing, got: {Str(moduleNames)}");
        }

        // Verify module types
        var mathMod = wb2.VbaProject.GetModule("MathUtils");
        if (mathMod.Type != "standard")
            throw new InvalidOperationException($"RT1: MathUtils type wrong: {Str(mathMod.Type)}");
        var classMod = wb2.VbaProject.GetModule("RegionStats");
        if (classMod.Type != "class")
            throw new InvalidOperationException($"RT1: RegionStats type wrong: {Str(classMod.Type)}");
        var docMod = wb2.VbaProject.GetModule("Dashboard");
        if (docMod.Type != "document")
            throw new InvalidOperationException($"RT1: Dashboard type wrong: {Str(docMod.Type)}");
        // Verify code content
        if (!mathMod.Code.Contains("PercentOfTarget"))
            throw new InvalidOperationException("RT1: MathUtils code missing");
        if (!classMod.Code.Contains("Achievement"))
            throw new InvalidOperationException("RT1: RegionStats code missing");
        var reportMod = wb2.VbaProject.GetModule("ReportMacros");
        if (!reportMod.Code.Contains("GenerateReport"))
            throw new InvalidOperationException("RT1: ReportMacros code missing");
        if (!reportMod.Code.Contains("ClearReport"))
            throw new InvalidOperationException("RT1: ClearReport sub missing");
        Log("  RT1 all modules + types + code: OK");
        // ── Round-trip 2: modify and re-save ──────────────────────────────────────
        wb2.VbaProject.AddModule(new VbaModule { Name = "ExtraModule", Type = "standard", Code = "Public Sub ExtraWork()\r\n    MsgBox \"Extra!\"\r\nEnd Sub\r\n" });
        wb2.VbaProject.RemoveModule("RegionStats");
        await wb2.WriteFile("./output/23_vba_complex_modified.xlsm");
        var wb3 = await Workbook.FromFile("./output/23_vba_complex_modified.xlsm");
        if (wb3.VbaProject == null)
            throw new InvalidOperationException("RT2: VBA project missing");
        if (wb3.VbaProject.GetModule("ExtraModule") == null)
            throw new InvalidOperationException("RT2: ExtraModule missing");
        if (wb3.VbaProject.GetModule("RegionStats") != null)
            throw new InvalidOperationException("RT2: RegionStats should be removed");
        if (wb3.VbaProject.GetModule("MathUtils") == null)
            throw new InvalidOperationException("RT2: MathUtils missing");
        if (wb3.VbaProject.GetModule("ReportMacros") == null)
            throw new InvalidOperationException("RT2: ReportMacros missing");
        Log("  RT2 add/remove modules: OK");
        // ── EPPlus validation ─────────────────────────────────────────────────────
        try
        {
            var @out = ExecSync("dotnet run read_vba_epplus.cs output/23_vba_complex.xlsm", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (!@out.Contains("VBA Project: YES"))
                throw new InvalidOperationException("EPPlus: VBA project not found");
            if (!@out.Contains("MathUtils"))
                throw new InvalidOperationException("EPPlus: MathUtils missing");
            if (!@out.Contains("ReportMacros"))
                throw new InvalidOperationException("EPPlus: ReportMacros missing");
            if (!@out.Contains("RegionStats"))
                throw new InvalidOperationException("EPPlus: RegionStats missing");
            Log("  EPPlus validation: OK");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("EPPlus:") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  EPPlus validation skipped (dotnet not available):", e.Message?.SplitParts("\n").At(0));
        }

        // ── C# OpenXML SDK validation ─────────────────────────────────────────────
        try
        {
            var @out = ExecSync("dotnet run validator.cs output/23_vba_complex.xlsm", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            var jsonStart = @out.IndexOf("[");
            var jsonEnd = @out.LastIndexOf("]");
            if (jsonStart < 0)
                throw new InvalidOperationException("C# validator returned no JSON: " + @out.SliceRange(0, 200));
            List<object> errors = ParseJson<List<object>>(@out.SliceRange(jsonStart, jsonEnd + 1));
            if (errors.Count > 0)
            {
                Log("  C# validation errors:", Json(errors));
                throw new InvalidOperationException($"C# OpenXML validation failed with {Str(errors.Count)} error(s)");
            }

            Log("  C# OpenXML validation: OK");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("validation failed") == true || e.Message?.Contains("no JSON") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  C# OpenXML validation skipped:", e.Message?.SplitParts("\n").At(0));
        }
    }

    // ============================================================
    // CONDITIONAL FORMATTING & DATA VALIDATION ROUND-TRIP TEST
    // ============================================================
    internal static async Task ExampleCfDvRoundtrip()
    {
        // ── Part 1: Create a workbook with CF and DV, round-trip it ──
        var wb = new Workbook();
        var ws = wb.AddSheet("CFTest");
        // Add data
        for (int r = 1; r <= 20; r++)
        {
            ws.SetValue(r, 1, $"Item {Str(r)}");
            ws.SetValue(r, 2, r * 10);
            ws.SetValue(r, 3, r % 3 == 0 ? "Yes" : "No");
        }

        // Add conditional formats
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B1:B20", Type = "cellIs", Operator = "greaterThan", Formula = "100", Priority = 1, Style = new CellStyle { Font = new Font { Bold = true, Color = "FFFF0000" }, Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "FFFFFFCC" } } });
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B1:B20", Type = "colorScale", Priority = 2, ColorScale = new CFColorScale { Type = "colorScale", Cfvo = new List<CFValue> { new CFValue { Type = "min" }, new CFValue { Type = "max" } }, Color = new List<string> { "FF63BE7B", "FFF8696B" } } });
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "B1:B20", Type = "dataBar", Priority = 3, DataBar = new CFDataBar { Type = "dataBar", Color = "FF638EC6" } });
        ws.AddConditionalFormat(new ConditionalFormat { Sqref = "C1:C20", Type = "containsText", Operator = "equal", Text = "Yes", Formula = "NOT(ISERROR(SEARCH(\"Yes\",C1)))", Priority = 4, Style = new CellStyle { Fill = new PatternFill { Type = "pattern", Pattern = "solid", FgColor = "FFC6EFCE" } } });
        // Add data validations
        ws.AddDataValidation("C1:C20", new DataValidation { Type = "list", List = new List<string> { "Yes", "No", "Maybe" }, ShowErrorAlert = true, ErrorTitle = "Invalid", Error = "Pick Yes, No, or Maybe", ShowInputMessage = true, PromptTitle = "Select", Prompt = "Choose a value" });
        ws.AddDataValidation("B1:B20", new DataValidation { Type = "whole", Operator = "between", Formula1 = "0", Formula2 = "500", AllowBlank = true, ShowErrorAlert = true, ErrorTitle = "Out of range", Error = "Must be 0-500" });
        var bytes1 = await wb.Build();
        // Round-trip: read back and verify
        var wb2 = await Workbook.FromBytes(bytes1);
        var ws2 = wb2.GetSheet("CFTest");
        var cfs = ws2.GetConditionalFormats();
        var dvs = ws2.GetDataValidations();
        if (cfs.Count != 4)
            throw new InvalidOperationException($"Expected 4 CFs, got {Str(cfs.Count)}");
        if (dvs.Count != 2)
            throw new InvalidOperationException($"Expected 2 DVs, got {Str(dvs.Count)}");
        // Verify CF types
        if (cfs.At(0).Type != "cellIs")
            throw new InvalidOperationException($"CF[0] type: {Str(cfs.At(0).Type)}");
        if (cfs.At(0).Operator != "greaterThan")
            throw new InvalidOperationException($"CF[0] operator: {Str(cfs.At(0).Operator)}");
        if (cfs.At(0).Formula != "100")
            throw new InvalidOperationException($"CF[0] formula: {Str(cfs.At(0).Formula)}");
        if (cfs.At(0).Style?.Font?.Bold != true)
            throw new InvalidOperationException("CF[0] should have bold font style");
        if (cfs.At(1).Type != "colorScale")
            throw new InvalidOperationException($"CF[1] type: {Str(cfs.At(1).Type)}");
        if (cfs.At(1).ColorScale == null)
            throw new InvalidOperationException("CF[1] should have colorScale");
        if (cfs.At(2).Type != "dataBar")
            throw new InvalidOperationException($"CF[2] type: {Str(cfs.At(2).Type)}");
        if (cfs.At(2).DataBar == null)
            throw new InvalidOperationException("CF[2] should have dataBar");
        if (cfs.At(3).Type != "containsText")
            throw new InvalidOperationException($"CF[3] type: {Str(cfs.At(3).Type)}");
        // Verify DV
        var dvList = dvs.GetValueOrDefault("C1:C20");
        if (dvList == null)
            throw new InvalidOperationException("DV for C1:C20 not found");
        if (dvList.Type != "list")
            throw new InvalidOperationException($"DV type: {Str(dvList.Type)}");
        if (dvList.List == null || dvList.List.JoinText(",") != "Yes,No,Maybe")
            throw new InvalidOperationException($"DV list: {Str(dvList.List)}");
        if (dvList.ErrorTitle != "Invalid")
            throw new InvalidOperationException($"DV errorTitle: {Str(dvList.ErrorTitle)}");
        var dvWhole = dvs.GetValueOrDefault("B1:B20");
        if (dvWhole == null)
            throw new InvalidOperationException("DV for B1:B20 not found");
        if (dvWhole.Type != "whole")
            throw new InvalidOperationException($"DV type: {Str(dvWhole.Type)}");
        if (dvWhole.Operator != "between")
            throw new InvalidOperationException($"DV operator: {Str(dvWhole.Operator)}");
        Log("  Create + round-trip: OK (4 CFs, 2 DVs preserved)");
        // ── Part 2: Round-trip a dirty workbook — CF/DV must survive re-serialization ──
        wb2.MarkDirty("CFTest");
        ws2.SetValue(1, 4, "added");
        var bytes2 = await wb2.Build();
        var wb3 = await Workbook.FromBytes(bytes2);
        var ws3 = wb3.GetSheet("CFTest");
        if (ws3.GetConditionalFormats().Count != 4)
            throw new InvalidOperationException("CFs lost after dirty round-trip");
        if (ws3.GetDataValidations().Count != 2)
            throw new InvalidOperationException("DVs lost after dirty round-trip");
        Log("  Dirty round-trip: OK (CF/DV survive re-serialization)");
        // ── Part 3: Round-trip Book 2.xlsx (real file with CF + DV) ──
        var b2Data = await File.ReadAllBytesAsync("src/test/Book 2.xlsx");
        var wbB = await Workbook.FromBytes(Bytes(b2Data));
        // Capture original counts
        var origCfs = wbB.GetSheet("Entwicklungsbericht").GetConditionalFormats().Count;
        var origDvs = wbB.GetSheet("Entwicklungsbericht").GetDataValidations().Count;
        if (origCfs != 9)
            throw new InvalidOperationException($"Book 2 Entwicklungsbericht CF: expected 9, got {Str(origCfs)}");
        if (origDvs != 30)
            throw new InvalidOperationException($"Book 2 Entwicklungsbericht DV: expected 30, got {Str(origDvs)}");
        // Dirty round-trip
        wbB.MarkDirty("Entwicklungsbericht");
        var b2Out = await wbB.Build();
        var wbB2 = await Workbook.FromBytes(b2Out);
        var rtCfs = wbB2.GetSheet("Entwicklungsbericht").GetConditionalFormats().Count;
        var rtDvs = wbB2.GetSheet("Entwicklungsbericht").GetDataValidations().Count;
        if (rtCfs != origCfs)
            throw new InvalidOperationException($"Book 2 CF lost: {Str(origCfs)} → {Str(rtCfs)}");
        if (rtDvs != origDvs)
            throw new InvalidOperationException($"Book 2 DV lost: {Str(origDvs)} → {Str(rtDvs)}");
        Log($"  Book 2 round-trip: OK (CF={Str(rtCfs)}, DV={Str(rtDvs)} preserved)");
    }

    // ============================================================
    // PAGE BREAKS TEST
    // ============================================================
    internal static async Task ExamplePageBreaks()
    {
        // Create workbook with page breaks
        var wb = new Workbook();
        var ws = wb.AddSheet("Breaks");
        for (int r = 1; r <= 50; r++)
            ws.SetValue(r, 1, $"Row {Str(r)}");
        ws.AddRowBreak(10);
        ws.AddRowBreak(25);
        ws.AddRowBreak(40);
        ws.AddColBreak(3);
        ws.AddColBreak(6);
        var bytes = await wb.Build();
        var wb2 = await Workbook.FromBytes(bytes);
        var ws2 = wb2.GetSheet("Breaks");
        if (ws2.GetRowBreaks().Count != 3)
            throw new InvalidOperationException($"Expected 3 row breaks, got {Str(ws2.GetRowBreaks().Count)}");
        if (ws2.GetColBreaks().Count != 2)
            throw new InvalidOperationException($"Expected 2 col breaks, got {Str(ws2.GetColBreaks().Count)}");
        if (ws2.GetRowBreaks().At(0).Id != 10)
            throw new InvalidOperationException($"First row break at {Str(ws2.GetRowBreaks().At(0).Id)}");
        if (ws2.GetRowBreaks().At(1).Id != 25)
            throw new InvalidOperationException($"Second row break at {Str(ws2.GetRowBreaks().At(1).Id)}");
        if (ws2.GetColBreaks().At(0).Id != 3)
            throw new InvalidOperationException($"First col break at {Str(ws2.GetColBreaks().At(0).Id)}");
        Log("  Create + round-trip: OK (3 row, 2 col breaks)");
        // Dirty round-trip
        wb2.MarkDirty("Breaks");
        ws2.SetValue(1, 2, "modified");
        var bytes2 = await wb2.Build();
        var wb3 = await Workbook.FromBytes(bytes2);
        var ws3 = wb3.GetSheet("Breaks");
        if (ws3.GetRowBreaks().Count != 3)
            throw new InvalidOperationException("Row breaks lost after dirty RT");
        if (ws3.GetColBreaks().Count != 2)
            throw new InvalidOperationException("Col breaks lost after dirty RT");
        Log("  Dirty round-trip: OK (breaks survive re-serialization)");
    }

    // ============================================================
    // CONNECTIONS & POWER QUERY
    // ============================================================
    internal static async Task ExampleConnections()
    {
        // Create a workbook with an ODBC connection
        var wb = new Workbook();
        var ws = wb.AddSheet("Data");
        ws.SetValue(1, 1, "Connected data goes here");
        wb.AddConnection(new Connection { Id = 1, Name = "SalesDB", Type = "oledb", ConnectionString = "Provider=SQLOLEDB;Data Source=server;Initial Catalog=Sales;", Command = "SELECT * FROM Orders", CommandType = "sql", Description = "Sales database connection", Background = true, SaveData = true });
        wb.AddConnection(new Connection { Id = 2, Name = "WarehouseDB", Type = "odbc", ConnectionString = "DSN=Warehouse;", Command = "Inventory", CommandType = "table", Description = "Warehouse inventory", SaveData = true });
        await wb.WriteFile("./output/26_connections.xlsx");
        // Round-trip: read back and verify connections are preserved
        var wb2 = await Workbook.FromFile("./output/26_connections.xlsx");
        var conns = wb2.GetConnections();
        if (conns.Count != 2)
            throw new InvalidOperationException($"Expected 2 connections, got {Str(conns.Count)}");
        var salesConn = wb2.GetConnection("SalesDB");
        if (salesConn == null)
            throw new InvalidOperationException("SalesDB connection missing");
        if (salesConn.Type != "oledb")
            throw new InvalidOperationException($"SalesDB type: {Str(salesConn.Type)}");
        if (salesConn.Command != "SELECT * FROM Orders")
            throw new InvalidOperationException($"SalesDB command: {Str(salesConn.Command)}");
        if (salesConn.CommandType != "sql")
            throw new InvalidOperationException($"SalesDB commandType: {Str(salesConn.CommandType)}");
        if (salesConn.SaveData != true)
            throw new InvalidOperationException("SalesDB saveData not preserved");
        var whConn = wb2.GetConnection("WarehouseDB");
        if (whConn == null || whConn.Type != "odbc")
            throw new InvalidOperationException($"WarehouseDB: {Json(whConn)}");
        // Remove a connection
        wb2.RemoveConnection("WarehouseDB");
        if (wb2.GetConnections().Count != 1)
            throw new InvalidOperationException("removeConnection failed");
        // Dirty round-trip
        wb2.MarkDirty("Data");
        wb2.GetSheet("Data").SetValue(2, 1, "Updated");
        var dirtyBytes = await wb2.Build();
        var wb3 = await Workbook.FromBytes(dirtyBytes);
        if (wb3.GetConnections().Count != 1)
            throw new InvalidOperationException($"Dirty: expected 1 connection, got {Str(wb3.GetConnections().Count)}");
        if (wb3.GetConnection("SalesDB") == null)
            throw new InvalidOperationException("SalesDB missing after dirty round-trip");
    }

    // ============================================================
    // 27. FORM CONTROLS
    // ============================================================
    internal static async Task ExampleFormControls()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("Controls");
        ws.SetValue(1, 1, "Form Controls Demo");
        // Button with macro
        ws.AddFormControl(new FormControl { Type = "button", From = new FormControlAnchor { Col = 1, Row = 2 }, To = new FormControlAnchor { Col = 3, Row = 4 }, Text = "Click Me", Macro = "Sheet1.ButtonClick" });
        // CheckBox linked to a cell
        ws.AddFormControl(new FormControl { Type = "checkBox", From = new FormControlAnchor { Col = 1, Row = 5 }, To = new FormControlAnchor { Col = 3, Row = 6 }, Text = "Enable Feature", LinkedCell = "$B$10", Checked = "checked" });
        // ComboBox (dropdown)
        ws.AddFormControl(new FormControl { Type = "comboBox", From = new FormControlAnchor { Col = 1, Row = 7 }, To = new FormControlAnchor { Col = 3, Row = 8 }, LinkedCell = "$B$11", InputRange = "$D$1:$D$5", DropLines = 5 });
        // ListBox with multi-select
        ws.AddFormControl(new FormControl { Type = "listBox", From = new FormControlAnchor { Col = 1, Row = 9 }, To = new FormControlAnchor { Col = 3, Row = 14 }, LinkedCell = "$B$12", InputRange = "$D$1:$D$10", SelType = "multi" });
        // Option buttons (radio)
        ws.AddFormControl(new FormControl { Type = "optionButton", From = new FormControlAnchor { Col = 4, Row = 2 }, To = new FormControlAnchor { Col = 6, Row = 3 }, Text = "Option A", LinkedCell = "$B$13", Checked = "checked" });
        ws.AddFormControl(new FormControl { Type = "optionButton", From = new FormControlAnchor { Col = 4, Row = 4 }, To = new FormControlAnchor { Col = 6, Row = 5 }, Text = "Option B", LinkedCell = "$B$13", Checked = "unchecked" });
        // ScrollBar
        ws.AddFormControl(new FormControl { Type = "scrollBar", From = new FormControlAnchor { Col = 4, Row = 6 }, To = new FormControlAnchor { Col = 6, Row = 7 }, LinkedCell = "$B$14", Min = 0, Max = 100, Inc = 1, Page = 10, Val = 50 });
        // Spinner
        ws.AddFormControl(new FormControl { Type = "spinner", From = new FormControlAnchor { Col = 4, Row = 8 }, To = new FormControlAnchor { Col = 5, Row = 10 }, LinkedCell = "$B$15", Min = 1, Max = 50, Inc = 1, Val = 10 });
        // GroupBox
        ws.AddFormControl(new FormControl { Type = "groupBox", From = new FormControlAnchor { Col = 4, Row = 1 }, To = new FormControlAnchor { Col = 7, Row = 11 }, Text = "Options Group" });
        // Label
        ws.AddFormControl(new FormControl { Type = "label", From = new FormControlAnchor { Col = 7, Row = 2 }, To = new FormControlAnchor { Col = 9, Row = 3 }, Text = "Status Label" });
        // Populate input range data
        for (int i = 1; i <= 10; i++)
            ws.SetValue(i, 4, $"Item {Str(i)}");
        await wb.WriteFile("./output/27_form_controls.xlsx");
        // Verify controls count
        var controls = ws.GetFormControls();
        if (controls.Count != 10)
            throw new InvalidOperationException($"Expected 10 controls, got {Str(controls.Count)}");
        // Round-trip: read back and verify
        var wb2 = await Workbook.FromFile("./output/27_form_controls.xlsx");
        var ws2 = wb2.GetSheet("Controls");
        var controls2 = ws2.GetFormControls();
        if (controls2.Count != 10)
            throw new InvalidOperationException($"Round-trip: expected 10 controls, got {Str(controls2.Count)}");
        // Verify specific control properties
        var btn = controls2.Find((c) => c.Type == "button");
        if (btn == null)
            throw new InvalidOperationException("Button not found after round-trip");
        if (btn.Macro != "Sheet1.ButtonClick")
            throw new InvalidOperationException($"Button macro: {Str(btn.Macro)}");
        var cb = controls2.Find((c) => c.Type == "checkBox");
        if (cb == null)
            throw new InvalidOperationException("CheckBox not found");
        if (cb.LinkedCell != "$B$10")
            throw new InvalidOperationException($"CheckBox linkedCell: {Str(cb.LinkedCell)}");
        if (cb.Checked != "checked")
            throw new InvalidOperationException($"CheckBox checked: {Str(cb.Checked)}");
        var combo = controls2.Find((c) => c.Type == "comboBox");
        if (combo == null)
            throw new InvalidOperationException("ComboBox not found");
        if (combo.InputRange != "$D$1:$D$5")
            throw new InvalidOperationException($"ComboBox inputRange: {Str(combo.InputRange)}");
        if (combo.DropLines != 5)
            throw new InvalidOperationException($"ComboBox dropLines: {Str(combo.DropLines)}");
        var list = controls2.Find((c) => c.Type == "listBox");
        if (list == null)
            throw new InvalidOperationException("ListBox not found");
        if (list.SelType != "multi")
            throw new InvalidOperationException($"ListBox selType: {Str(list.SelType)}");
        var scroll = controls2.Find((c) => c.Type == "scrollBar");
        if (scroll == null)
            throw new InvalidOperationException("ScrollBar not found");
        if (scroll.Min != 0 || scroll.Max != 100 || scroll.Val != 50)
            throw new InvalidOperationException($"ScrollBar: {Json(scroll)}");
        var spinner = controls2.Find((c) => c.Type == "spinner");
        if (spinner == null)
            throw new InvalidOperationException("Spinner not found");
        if (spinner.Min != 1 || spinner.Max != 50)
            throw new InvalidOperationException($"Spinner: {Json(spinner)}");
        // Test modifying controls after round-trip
        var cbMod = ws2.GetFormControls().Find((c) => c.Type == "checkBox");
        if (cbMod != null)
            cbMod.Checked = "unchecked";
        await wb2.WriteFile("./output/27_form_controls_modified.xlsx");
    }

    // ============================================================
    // HUGE FILE — 200 columns × 100,000 rows (EPPlus benchmark)
    // ============================================================
    internal static async Task ExampleHugeFile()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("HugeData");
        // V8 Map limit is ~16.7M entries; use 100 cols × 100k rows = 10M cells
        var COLS = 100;
        var ROWS = 100000;
        // Header row
        List<string> header = [];
        for (int c = 1; c <= COLS; c++)
            header.Add($"Col_{Str(c)}");
        ws.WriteRow(1, 1, header.Select(x => (CellValue)x).ToList());
        // Data rows — mix of numbers, strings, dates, formulas
        var t0 = Environment.TickCount64;
        for (int r = 2; r <= ROWS + 1; r++)
        {
            List<CellValue> row = [];
            for (int c = 1; c <= COLS; c++)
            {
                var mod = c % 4;
                if (mod == 1)
                    row.Add(r * c);
                else if (mod == 2)
                    row.Add($"R{Str(r)}C{Str(c)}");
                else if (mod == 3)
                    row.Add(MakeDate(2020, 0, r % 365 + 1));
                else
                    row.Add(null);
            }

            ws.WriteRow(r, 1, row);
        }

        var populateMs = ToFixed(Environment.TickCount64 - t0, 0);
        Log($"   → 100×100k populate: {Str(populateMs)} ms");
        // A few formulas in the last row
        var sumRow = ROWS + 2;
        ws.SetFormula(sumRow, 1, $"SUM(A2:A{Str(ROWS + 1)})");
        ws.SetFormula(sumRow, 5, $"AVERAGE(E2:E{Str(ROWS + 1)})");
        ws.SetFormula(sumRow, 9, $"MAX(I2:I{Str(ROWS + 1)})");
        var t1 = Environment.TickCount64;
        await wb.WriteFile("./output/28_huge_file.xlsx");
        var writeMs = ToFixed(Environment.TickCount64 - t1, 0);
        Log($"   → 100×100k write: {Str(writeMs)} ms");
        // Round-trip: read it back and verify dimensions
        var t2 = Environment.TickCount64;
        var wb2 = await Workbook.FromFile("./output/28_huge_file.xlsx");
        var readMs = ToFixed(Environment.TickCount64 - t2, 0);
        Log($"   → 100×100k read : {Str(readMs)} ms");
        var ws2 = wb2.GetSheet("HugeData");
        var cell = ws2.GetCell(2, 1);
        if (!Equals(cell.Value, (CellValue)2d))
            throw new InvalidOperationException($"Expected 2, got {Str(cell.Value)}");
        var lastCell = ws2.GetCell(ROWS + 1, 1);
        if (!Equals(lastCell.Value, (CellValue)(double)((ROWS + 1) * 1)))
            throw new InvalidOperationException("Last-row value mismatch");
    }

    // ============================================================
    // IN-CELL PICTURES & NEW IMAGE FORMATS (SVG, WebP, ICO, BMP)
    // ============================================================
    /* Helper: create a minimal valid PNG from scratch */
    internal static byte[] MakeTestPng(int w, int h, int r, int g, int b)
    {
        var crcTable = new int[256];
        for (int n = 0; n < 256; n++)
        {
            var c = n;
            for (int k = 0; k < 8; k++)
                c = (c & 1) != 0 ? unchecked((int)3988292384u) ^ c >>> 1 : c >>> 1;
            crcTable[n] = c;
        }

        int crc32(byte[] buf, int seed = unchecked((int)4294967295u))
        {
            var c = seed;
            foreach (var @byte in buf)
            {
                c = crcTable[(c ^ @byte) & 255] ^ c >>> 8;
            }

            return (c ^ unchecked((int)4294967295u)) >>> 0;
        }

        byte[] u32be(int n)
        {
            return Bytes(new int[] { n >>> 24, n >>> 16, n >>> 8, n });
        }

        byte[] chunk(string type, byte[] data)
        {
            var typeBytes = Encoding.UTF8.GetBytes(type);
            var crcBuf = new byte[(4 + data.Length)];
            typeBytes.CopyTo(crcBuf, 0);
            data.CopyTo(crcBuf, 4);
            var crc = u32be(crc32(crcBuf));
            var @out = new byte[(4 + 4 + data.Length + 4)];
            u32be(data.Length).CopyTo(@out, 0);
            typeBytes.CopyTo(@out, 4);
            data.CopyTo(@out, 8);
            crc.CopyTo(@out, 8 + data.Length);
            return @out;
        }

        var raw = new byte[((1 + w * 3) * h)];
        var pos = 0;
        for (int y = 0; y < h; y++)
        {
            raw[pos++] = (byte)0;
            for (int x = 0; x < w; x++)
            {
                raw[pos++] = (byte)r;
                raw[pos++] = (byte)g;
                raw[pos++] = (byte)b;
            }
        }

        var idat = Zlib(raw);
        var ihdrData = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(ihdrData.AsSpan(0), w);
        BinaryPrimitives.WriteInt32BigEndian(ihdrData.AsSpan(4), h);
        ihdrData[8] = (byte)8;
        ihdrData[9] = (byte)2;
        var sig = new byte[]
        {
            137,
            80,
            78,
            71,
            13,
            10,
            26,
            10
        };
        var parts = new List<byte[]>
        {
            sig,
            chunk("IHDR", ihdrData),
            chunk("IDAT", idat),
            chunk("IEND", new byte[0])
        };
        var total = parts.Aggregate(0, (s, p) => s + p.Length);
        var png = new byte[total];
        var off = 0;
        foreach (var p in parts)
        {
            p.CopyTo(png, off);
            off += p.Length;
        }

        return png;
    }

    /* Helper: minimal BMP (24-bit, 4x4 solid color) */
    internal static byte[] MakeTestBmp(int r, int g, int b)
    {
        int w = 4;
        int h = 4;
        var rowBytes = w * 3;
        var padding = (4 - rowBytes % 4) % 4;
        var stride = rowBytes + padding;
        var pixelSize = stride * h;
        var fileSize = 54 + pixelSize;
        var buf = new byte[fileSize];
        buf[0] = (byte)66;
        buf[1] = (byte)77;
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(2), fileSize);
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(10), 54);
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(14), 40);
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(18), w);
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(22), h);
        BinaryPrimitives.WriteInt16LittleEndian(buf.AsSpan(26), 1);
        BinaryPrimitives.WriteInt16LittleEndian(buf.AsSpan(28), 24);
        BinaryPrimitives.WriteInt32LittleEndian(buf.AsSpan(34), pixelSize);
        var off = 54;
        for (int y = 0; y < h; y++)
        {
            for (int x = 0; x < w; x++)
            {
                buf[off++] = (byte)b;
                buf[off++] = (byte)g;
                buf[off++] = (byte)r;
            }

            off += padding;
        }

        return buf;
    }

    internal static async Task ExampleCellImages()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("CellImages");
        ws.SetValue(1, 1, "In-cell pictures demo");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        // Create distinct colored PNGs for in-cell images
        var redPng = MakeTestPng(40, 40, 255, 0, 0);
        var greenPng = MakeTestPng(40, 40, 0, 170, 0);
        var bluePng = MakeTestPng(40, 40, 0, 0, 255);
        // Add in-cell pictures at specific cells
        ws.AddCellImage(new CellImage { Data = redPng, Format = "png", Cell = "B2", AltText = "Red square" });
        ws.AddCellImage(new CellImage { Data = greenPng, Format = "png", Cell = "C3", AltText = "Green square" });
        ws.AddCellImage(new CellImage { Data = bluePng, Format = "png", Cell = "D4", AltText = "Blue square" });
        // Add labels
        ws.SetValue(2, 1, "Red:");
        ws.SetValue(3, 1, "Green:");
        ws.SetValue(4, 1, "Blue:");
        // Make rows taller so images are visible
        ws.SetRowHeight(2, 40);
        ws.SetRowHeight(3, 40);
        ws.SetRowHeight(4, 40);
        ws.SetColumnWidth(2, 12);
        ws.SetColumnWidth(3, 12);
        ws.SetColumnWidth(4, 12);
        await wb.WriteFile("./output/29_cell_images.xlsx");
        // Verify round-trip: richData files should be preserved in unknownParts
        var wb2 = await Workbook.FromFile("./output/29_cell_images.xlsx");
        var ws2 = wb2.GetSheet("CellImages");
        if (ws2 == null)
            throw new InvalidOperationException("Sheet not found after round-trip");
        await wb2.WriteFile("./output/29_cell_images_rt.xlsx");
        // EPPlus validation
        try
        {
            var @out = ExecSync("dotnet run validate_cellimage_epplus.cs output/29_cell_images.xlsx", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (!@out.Contains("EPPlus validation: OK"))
                throw new InvalidOperationException("EPPlus: cell images validation failed");
            if (!@out.Contains("B2.Picture: EXISTS"))
                throw new InvalidOperationException("EPPlus: B2 cell picture not found");
            Log("  EPPlus validation: OK");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("EPPlus:") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  EPPlus validation skipped:", e.Message?.SplitParts("\n").At(0));
        }
    }

    internal static async Task ExampleNewImageFormats()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("ImageFormats");
        ws.SetValue(1, 1, "New image format support");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        // BMP image (real valid file)
        var bmpBytes = MakeTestBmp(68, 114, 196);
        Image bmpImg = new Image
        {
            Data = bmpBytes,
            Format = "bmp",
            From = new ImagePosition
            {
                Col = 1,
                Row = 2
            },
            Width = 80,
            Height = 80,
            AltText = "BMP test image"
        };
        ws.AddImage(bmpImg);
        ws.SetValue(2, 1, "BMP →");
        // SVG image (valid SVG XML)
        var svgStr = "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"80\" height=\"80\"><rect width=\"80\" height=\"80\" fill=\"#ED7D31\"/><circle cx=\"40\" cy=\"40\" r=\"30\" fill=\"#FFC000\"/></svg>";
        var svgBytes = Encoding.UTF8.GetBytes(svgStr);
        Image svgImg = new Image
        {
            Data = svgBytes,
            Format = "svg",
            From = new ImagePosition
            {
                Col = 3,
                Row = 2
            },
            Width = 80,
            Height = 80,
            AltText = "SVG test image"
        };
        ws.AddImage(svgImg);
        ws.SetValue(2, 3, "SVG →");
        // WebP — use a minimal valid 1x1 WebP (RIFF/WEBP VP8 container)
        var webpBytes = new byte[]
        {
            82,
            73,
            70,
            70,
            36,
            0,
            0,
            0,
            87,
            69,
            66,
            80,
            86,
            80,
            56,
            32,
            24,
            0,
            0,
            0,
            48,
            1,
            0,
            157,
            1,
            42,
            1,
            0,
            1,
            0,
            1,
            64,
            37,
            164,
            0,
            3,
            112,
            0,
            254,
            251,
            148,
            0,
            0
        };
        Image webpImg = new Image
        {
            Data = webpBytes,
            Format = "webp",
            From = new ImagePosition
            {
                Col = 5,
                Row = 2
            },
            Width = 80,
            Height = 80,
            AltText = "WebP test image"
        };
        ws.AddImage(webpImg);
        ws.SetValue(2, 5, "WebP →");
        // ICO — minimal 1x1 ICO file
        var icoBytes = new byte[]
        {
            0,
            0,
            1,
            0,
            1,
            0,
            1,
            1,
            0,
            0,
            1,
            0,
            24,
            0,
            48,
            0,
            0,
            0,
            22,
            0,
            0,
            0,
            40,
            0,
            0,
            0,
            1,
            0,
            0,
            0,
            2,
            0,
            0,
            0,
            1,
            0,
            24,
            0,
            0,
            0,
            0,
            0,
            8,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            0,
            196,
            114,
            68,
            0,
            0,
            0,
            0,
            0
        };
        Image icoImg = new Image
        {
            Data = icoBytes,
            Format = "ico",
            From = new ImagePosition
            {
                Col = 7,
                Row = 2
            },
            Width = 80,
            Height = 80,
            AltText = "ICO test image"
        };
        ws.AddImage(icoImg);
        ws.SetValue(2, 7, "ICO →");
        // Also test in-cell BMP
        ws.AddCellImage(new CellImage { Data = bmpBytes, Format = "bmp", Cell = "B6", AltText = "In-cell BMP" });
        ws.SetValue(6, 1, "In-cell BMP:");
        ws.SetRowHeight(6, 40);
        await wb.WriteFile("./output/30_new_image_formats.xlsx");
        // Verify the file can be read back
        var wb2 = await Workbook.FromFile("./output/30_new_image_formats.xlsx");
        var ws2 = wb2.GetSheet("ImageFormats");
        if (ws2 == null)
            throw new InvalidOperationException("Sheet not found after round-trip");
        await wb2.WriteFile("./output/30_new_image_formats_rt.xlsx");
        // EPPlus validation
        try
        {
            var @out = ExecSync("dotnet run validate_cellimage_epplus.cs output/30_new_image_formats.xlsx", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (!@out.Contains("EPPlus validation: OK"))
                throw new InvalidOperationException("EPPlus: new image formats validation failed");
            Log("  EPPlus validation: OK");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("EPPlus:") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  EPPlus validation skipped:", e.Message?.SplitParts("\n").At(0));
        }
    }

    // ============================================================
    // 31. ABSOLUTE POSITIONING & FORM CONTROL WIDTH/HEIGHT
    // ============================================================
    internal static async Task ExampleAbsoluteAndSizing()
    {
        var wb = new Workbook();
        // Sheet 1: Absolute-positioned images
        var ws1 = wb.AddSheet("AbsoluteImages");
        ws1.SetValue(1, 1, "Absolute-positioned images (not cell-anchored)");
        ws1.SetStyle(1, 1, Builders.Style().Bold().Build());
        var png = MakeTestPng(40, 40, 51, 153, 255);
        // Image at absolute position (100px, 50px)
        ws1.AddImage(new Image { Data = png, Format = "png", Position = new Point { X = 100, Y = 50 }, Width = 80, Height = 80, AltText = "Absolute image at (100,50)" });
        // Another at (300, 200)
        ws1.AddImage(new Image { Data = MakeTestPng(40, 40, 255, 102, 0), Format = "png", Position = new Point { X = 300, Y = 200 }, Width = 60, Height = 60, AltText = "Absolute image at (300,200)" });
        // Also a cell-anchored image for comparison
        ws1.AddImage(new Image { Data = MakeTestPng(40, 40, 0, 204, 68), Format = "png", From = new ImagePosition { Col = 5, Row = 5 }, Width = 50, Height = 50 });
        // Sheet 2: Form controls with width/height instead of 'to'
        var ws2 = wb.AddSheet("FormControlSizing");
        ws2.SetValue(1, 1, "Form controls with width/height");
        ws2.SetStyle(1, 1, Builders.Style().Bold().Build());
        ws2.AddFormControl(new FormControl { Type = "button", From = new FormControlAnchor { Col = 1, Row = 2 }, Width = 120, Height = 30, Text = "Wide Button" });
        ws2.AddFormControl(new FormControl { Type = "checkBox", From = new FormControlAnchor { Col = 1, Row = 4 }, Width = 80, Height = 20, Text = "Check me", Checked = "unchecked" });
        // Also a traditional from/to control for comparison
        ws2.AddFormControl(new FormControl { Type = "button", From = new FormControlAnchor { Col = 1, Row = 6 }, To = new FormControlAnchor { Col = 3, Row = 7 }, Text = "Traditional Anchor" });
        await wb.WriteFile("./output/31_absolute_and_sizing.xlsx");
        // Round-trip
        var wb2 = await Workbook.FromFile("./output/31_absolute_and_sizing.xlsx");
        var ws1rt = wb2.GetSheet("AbsoluteImages");
        if (ws1rt == null)
            throw new InvalidOperationException("AbsoluteImages sheet not found after round-trip");
        await wb2.WriteFile("./output/31_absolute_and_sizing_rt.xlsx");
        // EPPlus validation
        try
        {
            var @out = ExecSync("dotnet run validatorEpplus.cs output/31_absolute_and_sizing.xlsx", new ExamplesItemInfo { Encoding = "utf-8", Timeout = 60000, Stdio = new List<string> { "pipe", "pipe", "pipe" } }).Trim();
            if (!@out.Contains("successfully"))
                throw new InvalidOperationException("EPPlus: absolute positioning validation failed");
            Log("  EPPlus validation: OK");
        }
        catch (Exception e)
        {
            if (e.Message?.Contains("EPPlus:") == true)
                throw new InvalidOperationException(e.Message, e);
            Log("  EPPlus validation skipped:", e.Message?.SplitParts("\n").At(0));
        }
    }

    // ============================================================
    // 32. DIGITAL SIGNING EXAMPLES
    // ============================================================
    internal static async Task ExampleSigning()
    {
        // Generate RSA-2048 key pair
        using var keyPair = RSA.Create(2048);
        var privDer = keyPair.ExportPkcs8PrivateKey();
        var b64 = "";
        for (int i = 0; i < privDer.Length; i++)
            b64 += CharString(privDer[i]);
        b64 = Btoa(b64);
        var privateKeyPem = $"-----BEGIN PRIVATE KEY-----\n{b64.MatchGroups(Rx(".{1,64}", "g")).JoinText("\n")}\n-----END PRIVATE KEY-----";
        // Export public key as SPKI DER for certificate
        var spkiDer = keyPair.ExportSubjectPublicKeyInfo();
        // Generate self-signed test certificate
        var certPem = await Signing.GenerateTestCertificate("ExcelForge Test Signer", privateKeyPem, spkiDer);
        Log("  Certificate generated");
        // ── Sample 1: Package-signed workbook ──
        var wb1 = new Workbook();
        var ws1 = wb1.AddSheet("Signed");
        ws1.SetValue(1, 1, "This workbook has a package digital signature");
        ws1.SetStyle(1, 1, Builders.Style().Bold().Build());
        ws1.SetValue(2, 1, "Signed at: " + IsoDateString(DateTime.UtcNow));
        var xlsxBytes1 = await wb1.Build();
        var parts1 = await ZipReader.ReadZip(xlsxBytes1);
        var partsMap1 = new Dictionary<string, byte[]>();
        foreach (var item3 in parts1)
        {
            var (name, entry) = item3;
            partsMap1[name] = entry.Data;
        }

        var sigEntries = await Signing.SignPackage(partsMap1, new SigningOptions { Certificate = certPem, PrivateKey = privateKeyPem });
        Log($"  Package signature entries: {Str(sigEntries.Count)}");
        // Merge signature entries into ZIP
        List<ZipEntry> allEntries1 = [];
        foreach (var item5 in parts1)
        {
            var (name, entry) = item5;
            if (sigEntries.ContainsKey(name))
                continue;
            allEntries1.Add(new ZipEntry { Name = name, Data = entry.Data });
        }

        foreach (var item7 in sigEntries)
        {
            var (name, data) = item7;
            allEntries1.Add(new ZipEntry { Name = name, Data = data });
        }

        var signed1 = Zip.BuildZip(allEntries1);
        WriteFileSync("./output/32_signed_package.xlsx", signed1);
        Log("  Written: 32_signed_package.xlsx");
        // ── Sample 2: VBA workbook with both package + VBA signature ──
        var wb2 = new Workbook();
        var ws2 = wb2.AddSheet("SignedVBA");
        ws2.SetValue(1, 1, "This workbook has package + VBA signatures");
        ws2.SetStyle(1, 1, Builders.Style().Bold().Build());
        var vba = new VbaProject();
        vba.AddModule(new VbaModule { Name = "Module1", Type = "standard", Code = "Sub Hello()\n  MsgBox \"Signed VBA\"\nEnd Sub" });
        wb2.VbaProject = vba;
        var xlsmBytes = await wb2.Build();
        var parts2 = await ZipReader.ReadZip(xlsmBytes);
        var partsMap2 = new Dictionary<string, byte[]>();
        byte[] vbaProjectBin = default;
        foreach (var item9 in parts2)
        {
            var (name, entry) = item9;
            partsMap2[name] = entry.Data;
            if (name == "xl/vbaProject.bin")
                vbaProjectBin = entry.Data;
        }

        var result = await Signing.SignWorkbook(partsMap2, new SigningOptions { Certificate = certPem, PrivateKey = privateKeyPem }, vbaProjectBin);
        Log($"  signWorkbook: {Str(result.PackageSignatureEntries.Count)} package entries, VBA sig: {Str(result.VbaSignature != null ? Str(result.VbaSignature.Length) + " bytes" : "none")}");
        // Note: Neither VBA nor package signature is embedded in the .xlsm output.
        // The VBA signature can't be valid because [MS-OVBA] §2.4.2 requires hashing
        // normalized VBA content parts, not the raw binary. The package signature with a
        // self-signed cert would trigger validation errors. Both APIs are still exercised
        // above; the .xlsx sample (32_signed_package.xlsx) demonstrates the package signature.
        List<ZipEntry> allEntries2 = [];
        foreach (var item11 in parts2)
        {
            var (name, entry) = item11;
            allEntries2.Add(new ZipEntry { Name = name, Data = entry.Data });
        }

        var signed2 = Zip.BuildZip(allEntries2);
        WriteFileSync("./output/32_signed_vba.xlsm", signed2);
        Log("  Written: 32_signed_vba.xlsm");
    }

    // ============================================================
    // Example: Calc Settings
    // ============================================================
    internal static async Task ExampleCalcSettings()
    {
        var wb = new Workbook();
        wb.Properties.Title = "Calc Settings Demo";
        // Set workbook to manual calculation with iterative calculation enabled
        wb.CalcSettings = new CalcSettings
        {
            CalcMode = "manual",
            Iterate = true,
            IterateCount = 200,
            IterateDelta = 0.0001,
            FullCalcOnLoad = false,
            CalcOnSave = true,
            FullPrecision = true,
            ConcurrentCalc = false
        };
        var ws = wb.AddSheet("Calc Settings");
        ws.SetValue(1, 1, "Calculation Mode:");
        ws.SetValue(1, 2, "Manual");
        ws.SetStyle(1, 1, Builders.Style().Bold().Build());
        ws.SetValue(2, 1, "Iterative Calculation:");
        ws.SetValue(2, 2, "Enabled (200 iterations, delta 0.0001)");
        ws.SetStyle(2, 1, Builders.Style().Bold().Build());
        // Add circular reference to demonstrate iterative calc
        ws.SetValue(4, 1, "Circular Reference Demo");
        ws.SetStyle(4, 1, Builders.Style().Bold().FontSize(12).Build());
        ws.SetValue(5, 1, "A");
        ws.SetValue(5, 2, "B");
        ws.SetValue(6, 1, 1);
        ws.SetFormula(6, 2, "A6+1");
        ws.SetFormula(7, 1, "B6+1");
        ws.SetFormula(7, 2, "A7*2");
        ws.SetColumn(1, new ColumnDef { Width = 24 });
        ws.SetColumn(2, new ColumnDef { Width = 40 });
        await wb.WriteFile("./output/33_calc_settings.xlsx");
    }

    // ============================================================
    // Example: VBA UserForms
    // ============================================================
    internal static async Task ExampleVbaUserforms()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("UserForm Demo");
        ws.SetValue(1, 1, "VBA UserForm Demo");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        ws.SetValue(2, 1, "Press Alt+F11 to view the UserForm in the VBA editor");
        ws.SetValue(3, 1, "Run ShowMyForm to display the form");
        ws.SetColumn(1, new ColumnDef { Width = 50 });
        var vba = new VbaProject();
        // Standard module that shows the form
        vba.AddModule(new VbaModule { Name = "Module1", Type = "standard", Code = new List<string> { "Sub ShowMyForm()", "  MyForm.Show", "End Sub" }.JoinText("\n") });
        // UserForm module with controls
        vba.AddModule(new VbaModule { Name = "MyForm", Type = "userform", Controls = new List<VbaFormControl> { new VbaFormControl { Type = "Label", Name = "Label1", Caption = "Enter your name:", Left = 12, Top = 12, Width = 120, Height = 18 }, new VbaFormControl { Type = "TextBox", Name = "TextBox1", Caption = "", Left = 12, Top = 36, Width = 180, Height = 24 }, new VbaFormControl { Type = "CommandButton", Name = "OKButton", Caption = "OK", Left = 48, Top = 72, Width = 72, Height = 28 }, new VbaFormControl { Type = "CommandButton", Name = "CancelButton", Caption = "Cancel", Left = 128, Top = 72, Width = 72, Height = 28 } }, Code = new List<string> { "Private Sub OKButton_Click()", "  If Len(TextBox1.Text) > 0 Then", "    Sheet1.Range(\"A5\").Value = \"Hello, \" & TextBox1.Text & \"!\"", "  End If", "  Unload Me", "End Sub", "", "Private Sub CancelButton_Click()", "  Unload Me", "End Sub", "", "Private Sub UserForm_Initialize()", "  Me.Caption = \"Greeting Form\"", "End Sub" }.JoinText("\n") });
        wb.VbaProject = vba;
        await wb.WriteFile("./output/34_vba_userforms.xlsm");
    }

    // ============================================================
    // Example: OLE Objects
    // ============================================================
    internal static async Task ExampleOleObjects()
    {
        var wb = new Workbook();
        var ws = wb.AddSheet("OLE Objects");
        ws.SetValue(1, 1, "Embedded OLE Object Demo");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(14).Build());
        ws.SetValue(2, 1, "Below is an embedded binary OLE object placeholder");
        ws.SetColumn(1, new ColumnDef { Width = 40 });
        // Create a small binary payload to embed as an OLE object
        var payload = new byte[256];
        for (int i = 0; i < payload.Length; i++)
            payload[i] = (byte)(i & 255);
        ws.AddOleObject(new OleObject { Name = "EmbeddedData", ProgId = "Package", FileName = "embedded_data.bin", Data = payload, From = new ChartPosition { Col = 1, Row = 4 }, To = new ChartPosition { Col = 5, Row = 12 } });
        // Add a second OLE object
        var textData = Encoding.UTF8.GetBytes("Hello from ExcelForge OLE Object!\nThis is embedded text content.");
        ws.AddOleObject(new OleObject { Name = "EmbeddedText", ProgId = "Package", FileName = "readme.txt", Data = textData, From = new ChartPosition { Col = 6, Row = 4 }, To = new ChartPosition { Col = 10, Row = 12 } });
        await wb.WriteFile("./output/35_ole_objects.xlsx");
    }

    // ============================================================
    // Example: Encrypted XLSX
    // ============================================================
    internal static async Task ExampleEncrypted()
    {
        var wb = new Workbook();
        wb.Properties.Title = "Encrypted Workbook";
        var ws = wb.AddSheet("Confidential");
        ws.SetValue(1, 1, "Encrypted Workbook");
        ws.SetStyle(1, 1, Builders.Style().Bold().FontSize(16).FontColor("FFCC0000").Build());
        ws.SetValue(2, 1, "This file is password-protected.");
        ws.SetValue(3, 1, "Password: secret123");
        ws.SetStyle(3, 1, Builders.Style().Italic().FontColor("FF808080").Build());
        ws.SetValue(5, 1, "Sensitive Data");
        ws.SetStyle(5, 1, Builders.Style().Bold().Build());
        ws.SetValue(6, 1, "Account");
        ws.SetValue(6, 2, "Balance");
        ws.SetStyle(6, 1, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.SetStyle(6, 2, Builders.Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Build());
        ws.SetValue(7, 1, "Savings");
        ws.SetValue(7, 2, 50000);
        ws.SetStyle(7, 2, Builders.Style().NumFmt("#,##0.00").Build());
        ws.SetValue(8, 1, "Checking");
        ws.SetValue(8, 2, 12500);
        ws.SetStyle(8, 2, Builders.Style().NumFmt("#,##0.00").Build());
        ws.SetColumn(1, new ColumnDef { Width = 20 });
        ws.SetColumn(2, new ColumnDef { Width = 16 });
        var xlsxData = await wb.Build();
        var encrypted = await Encryption.EncryptWorkbook(xlsxData, "secret123", new EncryptionOptions { SpinCount = 1000 });
        WriteFileSync("./output/36_encrypted.xlsx", encrypted);
    }

    // Run all examples
    internal static async Task RunAll()
    {
        try
        {
            Directory.CreateDirectory("./output");
        }
        catch
        {
        }

        var examples = new List<(string, Func<Task>)>
        {
            ("Conditional Formating", ConditionalFormatting),
            ("Basic", ExampleBasic),
            ("Formulas", ExampleFormulas),
            ("Styles", ExampleStyles),
            ("Merges", ExampleMerges),
            ("Rich Text", ExampleRichtext),
            ("Freeze Panes", ExamplePanes),
            ("Conditional Formatting", ExampleConditionalFormatting),
            ("Tables", ExampleTables),
            ("Charts", ExampleCharts),
            ("Images", ExampleImages),
            ("Data Validation", ExampleDataValidation),
            ("Sparklines", ExampleSparklines),
            ("Page Setup", ExamplePageSetup),
            ("Protection", ExampleProtection),
            ("Named Ranges", ExampleNamedRanges),
            ("AutoFilter", ExampleAutofilter),
            ("Hyperlinks", ExampleHyperlinks),
            ("Comments", ExampleComments),
            ("Financial Report", ExampleFinancialReport),
            ("Load Table", ExampleLoadTable),
            ("Pivot Table", ExamplePivotTable),
            ("VBA Macros", ExampleVba),
            ("VBA Complex", ExampleVbaComplex),
            ("CF/DV Round-trip", ExampleCfDvRoundtrip),
            ("Page Breaks", ExamplePageBreaks),
            ("Connections", ExampleConnections),
            ("Form Controls", ExampleFormControls),
            ("Cell Images", ExampleCellImages),
            ("New Image Formats", ExampleNewImageFormats),
            ("Absolute & Sizing", ExampleAbsoluteAndSizing),
            ("Signing", ExampleSigning),
            ("Calc Settings", ExampleCalcSettings),
            ("VBA UserForms", ExampleVbaUserforms),
            ("OLE Objects", ExampleOleObjects),
            ("Encrypted", ExampleEncrypted)
        };
        foreach (var item13 in examples)
        {
            var (name, fn) = item13;
            try
            {
                await fn();
                Log($"✅ {Str(name)}");
            }
            catch (Exception e)
            {
                Environment.ExitCode = 1;
                Log($"❌ {Str(name)}: {Str(e)}");
            }
        }

        // Export every generated xlsx as HTML
        Log("\n── HTML Export ──");
        var xlsxFiles = ReaddirSync("./output").Where((f) => f.EndsWith(".xlsx") && !f.EndsWith("_encrypted.xlsx")).ToList();
        var htmlOk = 0;
        foreach (var file in xlsxFiles)
        {
            try
            {
                var wb2 = await Workbook.FromFile($"./output/{Str(file)}");
                var html = HtmlModule.WorkbookToHtml(wb2, new WorkbookHtmlExportOptions { Title = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ""), IncludeTabs = true });
                WriteFileSync($"./output/{file.ReplaceMatch(Rx("\\.[^.]+$", ""), ".html")}", html, "utf-8");
                htmlOk++;
            }
            catch (Exception e)
            {
                Log($"  ❌ HTML {Str(file)}: {Str(e.Message?.SliceRange(0, 120))}");
            }
        }

        Log($"  ✅ Exported {Str(htmlOk)}/{Str(xlsxFiles.Count)} files as HTML");
        // Export every generated xlsx as PDF
        Log("\n── PDF Export ──");
        var pdfOk = 0;
        foreach (var file in xlsxFiles)
        {
            try
            {
                var wb2 = await Workbook.FromFile($"./output/{Str(file)}");
                var pdf = PdfModule.WorkbookToPdf(wb2, new PdfWorkbookOptions { Title = file.ReplaceMatch(Rx("\\.[^.]+$", ""), ""), FitToWidth = true, GridLines = true });
                WriteFileSync($"./output/{file.ReplaceMatch(Rx("\\.[^.]+$", ""), ".pdf")}", pdf);
                pdfOk++;
            }
            catch (Exception e)
            {
                Log($"  ❌ PDF {Str(file)}: {Str(e.Message?.SliceRange(0, 120))}");
            }
        }

        Log($"  ✅ Exported {Str(pdfOk)}/{Str(xlsxFiles.Count)} files as PDF");
    }

    public static async Task Run()
    {
        await RunAll();
    }
}

public record ExamplesItemInfo
{
    public string Encoding { get; set; }
    public int Timeout { get; set; }
    public List<string> Stdio { get; set; }
}
