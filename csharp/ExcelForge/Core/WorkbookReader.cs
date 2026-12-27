// Corresponds to src/core/WorkbookReader.ts
using static ExcelForge.Conversions;
using static ExcelForge.WorkbookReader;
using static ExcelForge.FormControlBuilderCommon;

namespace ExcelForge;

// ─── Relationship map ─────────────────────────────────────────────────────────
public record RelEntry
{
    public string Type { get; set; }
    public string Target { get; set; }
    public string TargetMode { get; set; }
}

// ─── Raw file store (for unknown parts) ───────────────────────────────────────
public record RawPart
{
    public string Path { get; set; }
    public byte[] Data { get; set; }
    public string ContentType { get; set; }
}

public static partial class WorkbookReader
{
    internal static Dictionary<string, RelEntry> ParseRels(string xml)
    {
        Dictionary<string, RelEntry> map = [];
        try
        {
            var root = XmlParser.ParseXml(xml);
            foreach (var c in root.Children)
            {
                if (XmlParser.LocalName(c.Tag) == "Relationship")
                {
                    RelEntry entry = new RelEntry
                    {
                        Type = c.Attrs.GetValueOrDefault("Type") ?? "",
                        Target = c.Attrs.GetValueOrDefault("Target") ?? ""
                    };
                    if (!string.IsNullOrEmpty(c.Attrs.GetValueOrDefault("TargetMode")))
                        entry.TargetMode = c.Attrs.GetValueOrDefault("TargetMode");
                    map[c.Attrs.GetValueOrDefault("Id") ?? ""] = entry;
                }
            }
        }
        catch
        {
        }

        return map;
    }

    internal static Dictionary<string, string> ParseContentTypes(string xml)
    {
        Dictionary<string, string> map = [];
        try
        {
            var root = XmlParser.ParseXml(xml);
            foreach (var c in root.Children)
            {
                var ln = XmlParser.LocalName(c.Tag);
                if (ln == "Override")
                {
                    var part = c.Attrs.GetValueOrDefault("PartName") ?? "";
                    var ct = c.Attrs.GetValueOrDefault("ContentType") ?? "";
                    map[part.StartsWith("/") ? part.SliceRange(1) : part] = ct;
                }
            }
        }
        catch
        {
        }

        return map;
    }
}

// ─── Style parsing ────────────────────────────────────────────────────────────
public record ParsedStyles
{
    /* xf index → CellStyle */
    public List<CellStyle> Xfs { get; set; }
    /* custom numFmtId → formatCode */
    public Dictionary<int, string> NumFmts { get; set; }
    /* dxf index → CellStyle (differential formats for conditional formatting) */
    public List<CellStyle> Dxfs { get; set; }
}

public static partial class WorkbookReader
{
    internal static ParsedStyles ParseStyles(string xml)
    {
        var root = XmlParser.ParseXml(xml);
        var numFmts = new Dictionary<int, string>();
        List<CellStyle> xfs = [];
        // Built-in numfmt IDs
        Dictionary<int, string> builtinFmts = new Dictionary<int, string>
        {
            [0] = "General",
            [1] = "0",
            [2] = "0.00",
            [3] = "#,##0",
            [4] = "#,##0.00",
            [9] = "0%",
            [10] = "0.00%",
            [11] = "0.00E+00",
            [12] = "# ?/?",
            [13] = "# ??/??",
            [14] = "mm-dd-yy",
            [15] = "d-mmm-yy",
            [16] = "d-mmm",
            [17] = "mmm-yy",
            [18] = "h:mm AM/PM",
            [19] = "h:mm:ss AM/PM",
            [20] = "h:mm",
            [21] = "h:mm:ss",
            [22] = "m/d/yy h:mm",
            [37] = "#,##0 ;(#,##0)",
            [38] = "#,##0 ;[Red](#,##0)",
            [39] = "#,##0.00;(#,##0.00)",
            [40] = "#,##0.00;[Red](#,##0.00)",
            [45] = "mm:ss",
            [46] = "[h]:mm:ss",
            [47] = "mmss.0",
            [48] = "##0.0E+0",
            [49] = "@"
        };
        // Parse custom numFmts
        var numFmtNode = Find(root, "numFmts");
        if (numFmtNode != null)
        {
            foreach (var n in XmlParser.Children(numFmtNode, "numFmt"))
            {
                var id = ParseInt(n.Attrs.GetValueOrDefault("numFmtId") ?? "0", 10);
                var code = n.Attrs.GetValueOrDefault("formatCode") ?? "";
                numFmts[id] = code;
            }
        }

        // Parse fonts
        var fontsNode = Find(root, "fonts");
        List<Font> fonts = [];
        if (fontsNode != null)
        {
            foreach (var fn in XmlParser.Children(fontsNode, "font"))
            {
                fonts.Add(ParseFont(fn));
            }
        }

        // Parse fills
        var fillsNode = Find(root, "fills");
        List<Fill> fills = [];
        if (fillsNode != null)
        {
            foreach (var fn in XmlParser.Children(fillsNode, "fill"))
            {
                fills.Add(ParseFill(fn));
            }
        }

        // Parse borders
        var bordersNode = Find(root, "borders");
        List<Border> borders = [];
        if (bordersNode != null)
        {
            foreach (var bn in XmlParser.Children(bordersNode, "border"))
            {
                borders.Add(ParseBorder(bn));
            }
        }

        // Parse cellXfs
        var cellXfsNode = Find(root, "cellXfs");
        if (cellXfsNode != null)
        {
            foreach (var xf in XmlParser.Children(cellXfsNode, "xf"))
            {
                var fontId = ParseInt(xf.Attrs.GetValueOrDefault("fontId") ?? "0", 10);
                var fillId = ParseInt(xf.Attrs.GetValueOrDefault("fillId") ?? "0", 10);
                var borderId = ParseInt(xf.Attrs.GetValueOrDefault("borderId") ?? "0", 10);
                var numFmtId = ParseInt(xf.Attrs.GetValueOrDefault("numFmtId") ?? "0", 10);
                var applyFont = xf.Attrs.GetValueOrDefault("applyFont") == "1";
                var applyFill = xf.Attrs.GetValueOrDefault("applyFill") == "1";
                var applyBorder = xf.Attrs.GetValueOrDefault("applyBorder") == "1";
                var applyAlignment = xf.Attrs.GetValueOrDefault("applyAlignment") == "1";
                var applyNumFmt = xf.Attrs.GetValueOrDefault("applyNumberFormat") == "1";
                var applyProt = xf.Attrs.GetValueOrDefault("applyProtection") == "1";
                CellStyle style = new CellStyle();
                if (applyFont && fonts.At(fontId) != null)
                    style.Font = fonts.At(fontId);
                if (applyFill && fills.At(fillId) != null)
                    style.Fill = fills.At(fillId);
                if (applyBorder && borders.At(borderId) != null)
                    style.Border = borders.At(borderId);
                if (applyNumFmt && numFmtId != 0)
                {
                    if (numFmts.ContainsKey(numFmtId))
                    {
                        style.NumberFormat = new NumberFormat
                        {
                            FormatCode = numFmts.GetValueOrDefault(numFmtId)
                        };
                    }
                    else if (!string.IsNullOrEmpty(builtinFmts.GetValueOrDefault(numFmtId)))
                    {
                        style.NumFmtId = numFmtId;
                    }
                }

                var alignNode = XmlParser.Child(xf, "alignment");
                if (applyAlignment && alignNode != null)
                {
                    style.Alignment = ParseAlignment(alignNode);
                }

                var protNode = XmlParser.Child(xf, "protection");
                if (applyProt && protNode != null)
                {
                    if (protNode.Attrs.GetValueOrDefault("locked") != null)
                        style.Locked = protNode.Attrs.GetValueOrDefault("locked") != "0";
                    if (protNode.Attrs.GetValueOrDefault("hidden") != null)
                        style.Hidden = protNode.Attrs.GetValueOrDefault("hidden") != "0";
                }

                xfs.Add(style);
            }
        }

        // Parse dxfs (differential formats for conditional formatting)
        List<CellStyle> dxfs = [];
        var dxfsNode = Find(root, "dxfs");
        if (dxfsNode != null)
        {
            foreach (var dxf in XmlParser.Children(dxfsNode, "dxf"))
            {
                CellStyle style = new CellStyle();
                var fontNode = XmlParser.Child(dxf, "font");
                if (fontNode != null)
                    style.Font = ParseFont(fontNode);
                var fillNode = XmlParser.Child(dxf, "fill");
                if (fillNode != null)
                    style.Fill = ParseFill(fillNode);
                var borderNode = XmlParser.Child(dxf, "border");
                if (borderNode != null)
                    style.Border = ParseBorder(borderNode);
                var numFmtDxf = XmlParser.Child(dxf, "numFmt");
                if (numFmtDxf != null)
                {
                    var code = numFmtDxf.Attrs.GetValueOrDefault("formatCode") ?? "";
                    if (!string.IsNullOrEmpty(code))
                        style.NumberFormat = new NumberFormat
                        {
                            FormatCode = code
                        };
                }

                var alignDxf = XmlParser.Child(dxf, "alignment");
                if (alignDxf != null)
                    style.Alignment = ParseAlignment(alignDxf);
                dxfs.Add(style);
            }
        }

        return new ParsedStyles
        {
            Xfs = xfs,
            NumFmts = numFmts,
            Dxfs = dxfs
        };
    }

    internal static XmlNode Find(XmlNode node, string localTag)
    {
        if (XmlParser.LocalName(node.Tag) == localTag)
            return node;
        foreach (var c in node.Children)
        {
            var r = Find(c, localTag);
            if (r != null)
                return r;
        }

        return null;
    }

    internal static string ParseOoxmlColor(XmlNode node)
    {
        if (node == null)
            return null;
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("rgb")))
            return node.Attrs.GetValueOrDefault("rgb");
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("theme")))
        {
            return $"theme:{node.Attrs.GetValueOrDefault("theme")}{Str(!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("tint")) ? ":tint:" + node.Attrs.GetValueOrDefault("tint") : "")}";
        }

        return null;
    }

    internal static Font ParseFont(XmlNode node)
    {
        Font f = new Font();
        foreach (var c in node.Children)
        {
            switch (XmlParser.LocalName(c.Tag))
            {
                case "b":
                    {
                        f.Bold = c.Attrs.GetValueOrDefault("val") != "0";
                        break;
                    }

                case "i":
                    {
                        f.Italic = c.Attrs.GetValueOrDefault("val") != "0";
                        break;
                    }

                case "strike":
                    {
                        f.Strike = c.Attrs.GetValueOrDefault("val") != "0";
                        break;
                    }

                case "u":
                    {
                        f.Underline = c.Attrs.GetValueOrDefault("val") ?? "single";
                        break;
                    }

                case "sz":
                    {
                        f.Size = ParseFloat(c.Attrs.GetValueOrDefault("val") ?? "11");
                        break;
                    }

                case "name":
                    {
                        f.Name = c.Attrs.GetValueOrDefault("val");
                        break;
                    }

                case "family":
                    {
                        f.Family = ParseInt(c.Attrs.GetValueOrDefault("val") ?? "0", 10);
                        break;
                    }

                case "scheme":
                    {
                        f.Scheme = c.Attrs.GetValueOrDefault("val");
                        break;
                    }

                case "charset":
                    {
                        f.Charset = ParseInt(c.Attrs.GetValueOrDefault("val") ?? "0", 10);
                        break;
                    }

                case "vertAlign":
                    {
                        f.VertAlign = c.Attrs.GetValueOrDefault("val");
                        break;
                    }

                case "color":
                    {
                        var rgb = c.Attrs.GetValueOrDefault("rgb");
                        var theme = c.Attrs.GetValueOrDefault("theme");
                        if (!string.IsNullOrEmpty(rgb))
                            f.Color = rgb;
                        else if (!string.IsNullOrEmpty(theme))
                            f.Color = $"theme:{Str(theme)}{Str(!string.IsNullOrEmpty(c.Attrs.GetValueOrDefault("tint")) ? ":tint:" + c.Attrs.GetValueOrDefault("tint") : "")}";
                        break;
                    }
            }
        }

        return f;
    }

    internal static Fill ParseFill(XmlNode node)
    {
        var pattern = XmlParser.Child(node, "patternFill");
        if (pattern != null)
        {
            var fg = XmlParser.Child(pattern, "fgColor");
            var bg = XmlParser.Child(pattern, "bgColor");
            return (PatternFill)new PatternFill
            {
                Type = "pattern",
                Pattern = pattern.Attrs.GetValueOrDefault("patternType"),
                FgColor = fg?.Attrs.GetValueOrDefault("rgb") ?? (!string.IsNullOrEmpty(fg?.Attrs.GetValueOrDefault("theme")) ? $"theme:{fg.Attrs.GetValueOrDefault("theme")}{Str(!string.IsNullOrEmpty(fg.Attrs.GetValueOrDefault("tint")) ? ":tint:" + fg.Attrs.GetValueOrDefault("tint") : "")}" : null),
                BgColor = bg?.Attrs.GetValueOrDefault("rgb") ?? (!string.IsNullOrEmpty(bg?.Attrs.GetValueOrDefault("theme")) ? $"theme:{bg.Attrs.GetValueOrDefault("theme")}{Str(!string.IsNullOrEmpty(bg.Attrs.GetValueOrDefault("tint")) ? ":tint:" + bg.Attrs.GetValueOrDefault("tint") : "")}" : null)
            };
        }

        var gradient = XmlParser.Child(node, "gradientFill");
        if (gradient != null)
        {
            var stops = XmlParser.Children(gradient, "stop").Concat(XmlParser.Children(gradient, "gradientStop")).Select((s) =>
            {
                var colorNode = XmlParser.Child(s, "color");
                return new GradientStop
                {
                    Position = ParseFloat(s.Attrs.GetValueOrDefault("position") ?? "0"),
                    Color = colorNode?.Attrs.GetValueOrDefault("rgb") ?? (!string.IsNullOrEmpty(colorNode?.Attrs.GetValueOrDefault("theme")) ? $"theme:{colorNode.Attrs.GetValueOrDefault("theme")}{Str(!string.IsNullOrEmpty(colorNode.Attrs.GetValueOrDefault("tint")) ? ":tint:" + colorNode.Attrs.GetValueOrDefault("tint") : "")}" : "FF000000")
                };
            }).ToList();
            return (GradientFill)new GradientFill
            {
                Type = "gradient",
                GradientType = gradient.Attrs.GetValueOrDefault("type"),
                Degree = !string.IsNullOrEmpty(gradient.Attrs.GetValueOrDefault("degree")) ? ParseFloat(gradient.Attrs.GetValueOrDefault("degree")) : null,
                Stops = stops
            };
        }

        return (PatternFill)new PatternFill
        {
            Type = "pattern",
            Pattern = "none"
        };
    }

    internal static Border ParseBorder(XmlNode node)
    {
        BorderSide parseSide(string tag)
        {
            var n = XmlParser.Child(node, tag);
            if (n == null)
                return null;
            var style = n.Attrs.GetValueOrDefault("style");
            var color = XmlParser.Child(n, "color");
            if (string.IsNullOrEmpty(style) && color == null)
                return null;
            var colorVal = color?.Attrs.GetValueOrDefault("rgb") ?? (!string.IsNullOrEmpty(color?.Attrs.GetValueOrDefault("theme")) ? $"theme:{color.Attrs.GetValueOrDefault("theme")}{Str(!string.IsNullOrEmpty(color.Attrs.GetValueOrDefault("tint")) ? ":tint:" + color.Attrs.GetValueOrDefault("tint") : "")}" : null);
            return new BorderSide
            {
                Style = style,
                Color = colorVal
            };
        }

        return new Border
        {
            Left = parseSide("left"),
            Right = parseSide("right"),
            Top = parseSide("top"),
            Bottom = parseSide("bottom"),
            Diagonal = parseSide("diagonal"),
            DiagonalUp = node.Attrs.GetValueOrDefault("diagonalUp") == "1",
            DiagonalDown = node.Attrs.GetValueOrDefault("diagonalDown") == "1"
        };
    }

    internal static Alignment ParseAlignment(XmlNode node)
    {
        Alignment a = new Alignment();
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("horizontal")))
            a.Horizontal = node.Attrs.GetValueOrDefault("horizontal");
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("vertical")))
            a.Vertical = node.Attrs.GetValueOrDefault("vertical");
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("wrapText")))
            a.WrapText = node.Attrs.GetValueOrDefault("wrapText") != "0";
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("shrinkToFit")))
            a.ShrinkToFit = node.Attrs.GetValueOrDefault("shrinkToFit") != "0";
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("textRotation")))
            a.TextRotation = ParseInt(node.Attrs.GetValueOrDefault("textRotation"), 10);
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("indent")))
            a.Indent = ParseInt(node.Attrs.GetValueOrDefault("indent"), 10);
        if (!string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("readingOrder")))
            a.ReadingOrder = ParseInt(node.Attrs.GetValueOrDefault("readingOrder"), 10);
        return a;
    }
}

// ─── Shared strings parsing ───────────────────────────────────────────────────
public record SharedStringEntry
{
    public string Text { get; set; }
    public List<RichTextRun> RichText { get; set; }
}

public static partial class WorkbookReader
{
    internal static List<SharedStringEntry> ParseSharedStrings(string xml)
    {
        var root = XmlParser.ParseXml(xml);
        return XmlParser.Children(root, "si").Select(ParseStringEntry).ToList();
    }

    internal static SharedStringEntry ParseStringEntry(XmlNode si)
    {
        // Simple string (no rich text runs)
        var t = XmlParser.Child(si, "t");
        var runs = XmlParser.Children(si, "r");
        if (t != null && runs.Count == 0)
            return new SharedStringEntry
            {
                Text = t.Text ?? ""
            };
        // Rich text — parse each run with font info
        List<RichTextRun> richRuns = runs.Select((r) =>
        {
            var runText = XmlParser.Child(r, "t")?.Text ?? "";
            var rPr = XmlParser.Child(r, "rPr");
            RichTextRun run = new RichTextRun
            {
                Text = runText
            };
            if (rPr != null)
                run.Font = ParseFont(rPr);
            return run;
        }).ToList();
        var plainText = richRuns.Select((r) => r.Text).JoinText("");
        // Only set richText if runs have formatting; otherwise just return plain text
        var hasFormatting = richRuns.Any((r) => r.Font != null && r.Font != new Font());
        if (hasFormatting)
            return new SharedStringEntry
            {
                Text = plainText,
                RichText = richRuns
            };
        return new SharedStringEntry
        {
            Text = plainText
        };
    }
}

// ─── Worksheet parsing ────────────────────────────────────────────────────────
public record ParsedSheet
{
    public Worksheet Ws { get; set; }
    /* The original XML, used for patching */
    public string OriginalXml { get; set; }
    /* Unknown top-level elements (pivot tables, VML, etc.) — preserved verbatim */
    public List<string> UnknownParts { get; set; }
    /* Relationship IDs of tables referenced by <tableParts> */
    public List<string> TableRIds { get; set; }
    /* Legacy drawing (VML) relationship ID */
    public string LegacyDrawingRId { get; set; }
    /* ctrlProp relationship IDs parsed from <controls> inside mc:AlternateContent */
    public List<string> CtrlPropRIds { get; set; }
    /* Drawing relationship ID (for images, charts, shapes) */
    public string DrawingRId { get; set; }
    /* Cells with vm (value metadata) attributes: cellRef → vm index (1-based) */
    public Dictionary<string, int> VmCells { get; set; }
}

public static partial class WorkbookReader
{
    internal static ParsedSheet ParseWorksheet(string xml, string name, ParsedStyles styles, List<SharedStringEntry> sharedStrings)
    {
        var ws = new Worksheet(name);
        var root = XmlParser.ParseXml(xml);
        List<string> unknownParts = [];
        List<string> tableRIds = [];
        var legacyDrawingRId = "";
        var drawingRId = "";
        List<string> ctrlPropRIds = [];
        var vmCells = new Dictionary<string, int>();
        var knownTags = new HashSet<string>(new List<string> { "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "mergeCells", "conditionalFormatting", "dataValidations", "sheetProtection", "printOptions", "pageMargins", "pageSetup", "headerFooter", "drawing", "tableParts", "autoFilter", "rowBreaks", "colBreaks", "picture", "oleObjects", "ctrlProps", "legacyDrawing", "AlternateContent", "extLst" });
        foreach (var node in root.Children)
        {
            var tag = XmlParser.LocalName(node.Tag);
            switch (tag)
            {
                case "sheetViews":
                    {
                        ParseSheetViews(node, ws);
                        break;
                    }

                case "cols":
                    {
                        ParseCols(node, ws, styles);
                        break;
                    }

                case "sheetData":
                    {
                        ParseSheetData(node, ws, styles, sharedStrings, vmCells);
                        break;
                    }

                case "mergeCells":
                    {
                        ParseMerges(node, ws);
                        break;
                    }

                case "autoFilter":
                    {
                        ws.AutoFilter = new AutoFilter
                        {
                            Ref = node.Attrs.GetValueOrDefault("ref") ?? ""
                        };
                        break;
                    }

                case "tableParts":
                    {
                        foreach (var tp in XmlParser.Children(node, "tablePart"))
                        {
                            var rid = tp.Attrs.GetValueOrDefault("r:id") ?? "";
                            if (!string.IsNullOrEmpty(rid))
                                tableRIds.Add(rid);
                        }

                        break;
                    }

                case "sheetProtection":
                    {
                        ParseProtection(node, ws);
                        break;
                    }

                case "pageMargins":
                    {
                        ParsePageMargins(node, ws);
                        break;
                    }

                case "pageSetup":
                    {
                        ParsePageSetup(node, ws);
                        break;
                    }

                case "headerFooter":
                    {
                        ParseHeaderFooter(node, ws);
                        break;
                    }

                case "printOptions":
                    {
                        ParsePrintOptions(node, ws);
                        break;
                    }

                case "conditionalFormatting":
                    {
                        ParseConditionalFormatting(node, ws, styles);
                        break;
                    }

                case "dataValidations":
                    {
                        ParseDataValidations(node, ws);
                        break;
                    }

                case "rowBreaks":
                    {
                        foreach (var brk in XmlParser.Children(node, "brk"))
                        {
                            var id = ParseInt(brk.Attrs.GetValueOrDefault("id") ?? "0", 10);
                            if (id > 0)
                                ws.AddRowBreak(id, brk.Attrs.GetValueOrDefault("man") == "1");
                        }

                        break;
                    }

                case "colBreaks":
                    {
                        foreach (var brk in XmlParser.Children(node, "brk"))
                        {
                            var id = ParseInt(brk.Attrs.GetValueOrDefault("id") ?? "0", 10);
                            if (id > 0)
                                ws.AddColBreak(id, brk.Attrs.GetValueOrDefault("man") == "1");
                        }

                        break;
                    }

                case "drawing":
                    {
                        drawingRId = node.Attrs.GetValueOrDefault("r:id") ?? "";
                        break;
                    }

                case "legacyDrawing":
                    {
                        legacyDrawingRId = node.Attrs.GetValueOrDefault("r:id") ?? "";
                        break;
                    }

                case "AlternateContent":
                    {
                        // Parse <mc:AlternateContent><mc:Choice Requires="x14"><controls>...
                        var choiceNode = node.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "Choice");
                        XmlNode controlsNode = choiceNode != null ? choiceNode.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "controls") : null;
                        if (controlsNode != null)
                        {
                            foreach (var acNode in controlsNode.Children)
                            {
                                // Each control is wrapped: <mc:AlternateContent><mc:Choice><control>...</control></mc:Choice></mc:AlternateContent>
                                XmlNode ctrlNode = default;
                                if (XmlParser.LocalName(acNode.Tag) == "control")
                                {
                                    ctrlNode = acNode;
                                }
                                else if (XmlParser.LocalName(acNode.Tag) == "AlternateContent")
                                {
                                    var innerChoice = acNode.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "Choice");
                                    ctrlNode = innerChoice?.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "control");
                                }

                                if (ctrlNode == null)
                                    continue;
                                // r:id on <control> points to ctrlProp (our format & EPPlus);
                                // fallback: older format may have r:id on <controlPr> instead
                                var controlPr = ctrlNode.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "controlPr");
                                var ctrlRId = (ctrlNode.Attrs.GetValueOrDefault("r:id") ?? controlPr?.Attrs.GetValueOrDefault("r:id")) ?? "";
                                if (!string.IsNullOrEmpty(ctrlRId))
                                    ctrlPropRIds.Add(ctrlRId);
                            }
                        }

                        break;
                    }

                case "extLst":
                    {
                        ParseSparklineExtensions(node, ws);
                        break;
                    }

                default:
                    {
                        if (!knownTags.Contains(tag))
                        {
                            unknownParts.Add(XmlParser.NodeToXml(node));
                        }

                        break;
                    }
            }
        }

        return new ParsedSheet
        {
            Ws = ws,
            OriginalXml = xml,
            UnknownParts = unknownParts,
            TableRIds = tableRIds,
            LegacyDrawingRId = legacyDrawingRId,
            CtrlPropRIds = ctrlPropRIds,
            DrawingRId = drawingRId,
            VmCells = vmCells
        };
    }

    internal static void ParseSheetViews(XmlNode node, Worksheet ws)
    {
        var sv = XmlParser.Children(node, "sheetView").At(0);
        if (sv == null)
            return;
        ws.View = new SheetView
        {
            ShowGridLines = sv.Attrs.GetValueOrDefault("showGridLines") != "0",
            ShowRowColHeaders = sv.Attrs.GetValueOrDefault("showRowColHeaders") != "0",
            ZoomScale = !string.IsNullOrEmpty(sv.Attrs.GetValueOrDefault("zoomScale")) ? ParseInt(sv.Attrs.GetValueOrDefault("zoomScale"), 10) : null,
            RightToLeft = sv.Attrs.GetValueOrDefault("rightToLeft") == "1",
            TabSelected = sv.Attrs.GetValueOrDefault("tabSelected") == "1",
            View = sv.Attrs.GetValueOrDefault("view")
        };
        var pane = XmlParser.Child(sv, "pane");
        if (pane != null && pane.Attrs.GetValueOrDefault("state") == "frozen")
        {
            ws.FreezePane = new FreezePane
            {
                Col = !string.IsNullOrEmpty(pane.Attrs.GetValueOrDefault("xSplit")) ? ParseInt(pane.Attrs.GetValueOrDefault("xSplit"), 10) : null,
                Row = !string.IsNullOrEmpty(pane.Attrs.GetValueOrDefault("ySplit")) ? ParseInt(pane.Attrs.GetValueOrDefault("ySplit"), 10) : null
            };
        }
    }

    internal static void ParseCols(XmlNode node, Worksheet ws, ParsedStyles styles)
    {
        foreach (var col in XmlParser.Children(node, "col"))
        {
            var min = ParseInt(col.Attrs.GetValueOrDefault("min") ?? "1", 10);
            var max = ParseInt(col.Attrs.GetValueOrDefault("max") ?? "1", 10);
            var def = new ColumnDef
            {
                Width = !string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("width")) ? ParseFloat(col.Attrs.GetValueOrDefault("width")) : null,
                Hidden = col.Attrs.GetValueOrDefault("hidden") == "1",
                CustomWidth = col.Attrs.GetValueOrDefault("customWidth") == "1",
                OutlineLevel = !string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("outlineLevel")) ? ParseInt(col.Attrs.GetValueOrDefault("outlineLevel"), 10) : null,
                Style = !string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("style")) ? styles.Xfs.At(ParseInt(col.Attrs.GetValueOrDefault("style"), 10)) : null
            };
            for (int c = min; c <= max; c++)
                ws.SetColumn(c, def);
        }
    }

    internal static void ParseSheetData(XmlNode node, Worksheet ws, ParsedStyles styles, List<SharedStringEntry> sharedStrings, Dictionary<string, int> vmCells = null)
    {
        foreach (var rowNode in XmlParser.Children(node, "row"))
        {
            var rowIdx = ParseInt(rowNode.Attrs.GetValueOrDefault("r") ?? "0", 10);
            if (rowIdx == 0)
                continue;
            RowDef rowDef = new RowDef();
            if (!string.IsNullOrEmpty(rowNode.Attrs.GetValueOrDefault("ht")))
                rowDef.Height = ParseFloat(rowNode.Attrs.GetValueOrDefault("ht"));
            if (!string.IsNullOrEmpty(rowNode.Attrs.GetValueOrDefault("hidden")))
                rowDef.Hidden = rowNode.Attrs.GetValueOrDefault("hidden") == "1";
            if (!string.IsNullOrEmpty(rowNode.Attrs.GetValueOrDefault("outlineLevel")))
                rowDef.OutlineLevel = ParseInt(rowNode.Attrs.GetValueOrDefault("outlineLevel"), 10);
            if (!string.IsNullOrEmpty(rowNode.Attrs.GetValueOrDefault("collapsed")))
                rowDef.Collapsed = rowNode.Attrs.GetValueOrDefault("collapsed") == "1";
            if (!string.IsNullOrEmpty(rowNode.Attrs.GetValueOrDefault("s")))
                rowDef.Style = styles.Xfs.At(ParseInt(rowNode.Attrs.GetValueOrDefault("s"), 10));
            if (rowDef != new RowDef())
                ws.SetRow(rowIdx, rowDef);
            foreach (var cNode in XmlParser.Children(rowNode, "c"))
            {
                var @ref = cNode.Attrs.GetValueOrDefault("r") ?? "";
                if (string.IsNullOrEmpty(@ref))
                    continue;
                var parts1 = Helpers.CellRefToIndices(@ref);
                var row = parts1.Row;
                var col = parts1.Col;
                int styleIdx = !string.IsNullOrEmpty(cNode.Attrs.GetValueOrDefault("s")) ? ParseInt(cNode.Attrs.GetValueOrDefault("s"), 10) : 0;
                CellStyle cellStyle = styleIdx > 0 ? styles.Xfs.At(styleIdx) : null;
                var t = cNode.Attrs.GetValueOrDefault("t") ?? "";
                var fNode = XmlParser.Child(cNode, "f");
                var vNode = XmlParser.Child(cNode, "v");
                Cell cell = new Cell();
                if (cellStyle != null)
                    cell.Style = cellStyle;
                // Track value metadata (used for in-cell images / rich values)
                var vmAttr = cNode.Attrs.GetValueOrDefault("vm");
                if ((!string.IsNullOrEmpty(vmAttr)) && vmCells != null)
                {
                    vmCells[@ref] = ParseInt(vmAttr, 10);
                }

                if (fNode != null)
                {
                    cell.CalculateCell = fNode.Attrs.GetValueOrDefault("ca") is "1" or "true";
                    cell.AlwaysCalculateArray = fNode.Attrs.GetValueOrDefault("aca") is "1" or "true";
                    if (fNode.Attrs.GetValueOrDefault("t") == "array")
                    {
                        cell.ArrayFormula = fNode.Text ?? "";
                        cell.ArrayFormulaRef = fNode.Attrs.GetValueOrDefault("ref");
                    }
                    else
                    {
                        cell.Formula = fNode.Text ?? "";
                        var si = fNode.Attrs.GetValueOrDefault("si");
                        if (fNode.Attrs.GetValueOrDefault("t") == "shared" &&
                            uint.TryParse(si, System.Globalization.NumberStyles.None, null, out var index))
                        {
                            cell._sharedIdx = index;
                            cell._sharedRef = fNode.Attrs.GetValueOrDefault("ref");
                        }
                    }
                }

                // Formula cells can also contain a cached result; read both independently.
                var inline = t == "inlineStr" ? XmlParser.Child(cNode, "is") : null;
                if (inline != null)
                {
                    var entry = ParseStringEntry(inline);
                    cell.Value = entry.Text;
                    cell.RichText = entry.RichText;
                }
                else if (vNode != null)
                {
                    var raw = vNode.Text ?? "";
                    switch (t)
                    {
                        case "s":
                            {
                                var idx = ParseInt(raw, 10);
                                var ss = sharedStrings.At(idx);
                                if (ss != null)
                                {
                                    cell.Value = ss.Text;
                                    if (ss.RichText != null)
                                        cell.RichText = ss.RichText;
                                }
                                else
                                {
                                    cell.Value = "";
                                }

                                break;
                            }

                        case "b":
                            {
                                cell.Value = raw == "1" || raw == "true";
                                break;
                            }

                        case "str":
                        case "inlineStr":
                            {
                                cell.Value = raw;
                                break;
                            }

                        case "e":
                            {
                                cell.Value = new CellError(raw);
                                break;
                            }

                        default:
                            {
                                if (fNode != null && string.IsNullOrWhiteSpace(raw))
                                    break;
                                var n = ParseFloat(raw);
                                cell.Value = double.IsNaN(n) ? raw : n;
                                break;
                            }
                    }
                }

                if (cell.Style != null || cell.Formula != null || cell.ArrayFormula != null || cell.RichText != null || cell.Value != null)
                {
                    ws.SetCell(row, col, cell);
                }
            }
        }
    }

    internal static void ParseMerges(XmlNode node, Worksheet ws)
    {
        foreach (var m in XmlParser.Children(node, "mergeCell"))
        {
            var @ref = m.Attrs.GetValueOrDefault("ref") ?? "";
            if (@ref.Contains(":"))
                ws.MergeByRef(@ref);
        }
    }

    internal static void ParseProtection(XmlNode node, Worksheet ws)
    {
        ws.Protection = new SheetProtection
        {
            Sheet = node.Attrs.GetValueOrDefault("sheet") != "0",
            Password = null,
            SelectLockedCells = node.Attrs.GetValueOrDefault("selectLockedCells") != "0",
            SelectUnlockedCells = node.Attrs.GetValueOrDefault("selectUnlockedCells") != "0",
            FormatCells = node.Attrs.GetValueOrDefault("formatCells") == "0",
            FormatColumns = node.Attrs.GetValueOrDefault("formatColumns") == "0",
            FormatRows = node.Attrs.GetValueOrDefault("formatRows") == "0",
            InsertColumns = node.Attrs.GetValueOrDefault("insertColumns") == "0",
            InsertRows = node.Attrs.GetValueOrDefault("insertRows") == "0",
            InsertHyperlinks = node.Attrs.GetValueOrDefault("insertHyperlinks") == "0",
            DeleteColumns = node.Attrs.GetValueOrDefault("deleteColumns") == "0",
            DeleteRows = node.Attrs.GetValueOrDefault("deleteRows") == "0",
            Sort = node.Attrs.GetValueOrDefault("sort") == "0",
            AutoFilter = node.Attrs.GetValueOrDefault("autoFilter") == "0",
            PivotTables = node.Attrs.GetValueOrDefault("pivotTables") == "0"
        };
    }

    internal static void ParsePageMargins(XmlNode node, Worksheet ws)
    {
        ws.PageMargins = new PageMargins
        {
            Left = ParseFloat(node.Attrs.GetValueOrDefault("left") ?? "0.7"),
            Right = ParseFloat(node.Attrs.GetValueOrDefault("right") ?? "0.7"),
            Top = ParseFloat(node.Attrs.GetValueOrDefault("top") ?? "0.75"),
            Bottom = ParseFloat(node.Attrs.GetValueOrDefault("bottom") ?? "0.75"),
            Header = ParseFloat(node.Attrs.GetValueOrDefault("header") ?? "0.3"),
            Footer = ParseFloat(node.Attrs.GetValueOrDefault("footer") ?? "0.3")
        };
    }

    internal static void ParsePageSetup(XmlNode node, Worksheet ws)
    {
        ws.PageSetup = new PageSetup
        {
            PaperSize = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("paperSize")) ? ParseInt(node.Attrs.GetValueOrDefault("paperSize"), 10) : null,
            Orientation = node.Attrs.GetValueOrDefault("orientation"),
            FitToPage = node.Attrs.GetValueOrDefault("fitToPage") == "1",
            FitToWidth = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("fitToWidth")) ? ParseInt(node.Attrs.GetValueOrDefault("fitToWidth"), 10) : null,
            FitToHeight = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("fitToHeight")) ? ParseInt(node.Attrs.GetValueOrDefault("fitToHeight"), 10) : null,
            Scale = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("scale")) ? ParseInt(node.Attrs.GetValueOrDefault("scale"), 10) : null,
            HorizontalDpi = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("horizontalDpi")) ? ParseInt(node.Attrs.GetValueOrDefault("horizontalDpi"), 10) : null,
            VerticalDpi = !string.IsNullOrEmpty(node.Attrs.GetValueOrDefault("verticalDpi")) ? ParseInt(node.Attrs.GetValueOrDefault("verticalDpi"), 10) : null
        };
    }

    internal static void ParseHeaderFooter(XmlNode node, Worksheet ws)
    {
        ws.HeaderFooter = new HeaderFooter
        {
            OddHeader = XmlParser.Child(node, "oddHeader")?.Text,
            OddFooter = XmlParser.Child(node, "oddFooter")?.Text,
            EvenHeader = XmlParser.Child(node, "evenHeader")?.Text,
            EvenFooter = XmlParser.Child(node, "evenFooter")?.Text,
            FirstHeader = XmlParser.Child(node, "firstHeader")?.Text,
            FirstFooter = XmlParser.Child(node, "firstFooter")?.Text,
            DifferentOddEven = node.Attrs.GetValueOrDefault("differentOddEven") == "1",
            DifferentFirst = node.Attrs.GetValueOrDefault("differentFirst") == "1"
        };
    }

    internal static void ParsePrintOptions(XmlNode node, Worksheet ws)
    {
        ws.PrintOptions = new PrintOptions
        {
            GridLines = node.Attrs.GetValueOrDefault("gridLines") == "1",
            GridLinesSet = node.Attrs.GetValueOrDefault("gridLinesSet") == "1",
            Headings = node.Attrs.GetValueOrDefault("headings") == "1",
            CenterHorizontal = node.Attrs.GetValueOrDefault("horizontalCentered") == "1",
            CenterVertical = node.Attrs.GetValueOrDefault("verticalCentered") == "1"
        };
    }

    // ─── Conditional formatting parsing ──────────────────────────────────────────
    internal static void ParseConditionalFormatting(XmlNode node, Worksheet ws, ParsedStyles styles)
    {
        var sqref = node.Attrs.GetValueOrDefault("sqref") ?? "";
        foreach (var rule in XmlParser.Children(node, "cfRule"))
        {
            var type = rule.Attrs.GetValueOrDefault("type") ?? "cellIs";
            ConditionalFormat cf = new ConditionalFormat
            {
                Sqref = sqref,
                Type = type
            };
            if (!string.IsNullOrEmpty(rule.Attrs.GetValueOrDefault("operator")))
                cf.Operator = rule.Attrs.GetValueOrDefault("operator");
            if (!string.IsNullOrEmpty(rule.Attrs.GetValueOrDefault("priority")))
                cf.Priority = ParseInt(rule.Attrs.GetValueOrDefault("priority"), 10);
            if (!string.IsNullOrEmpty(rule.Attrs.GetValueOrDefault("text")))
                cf.Text = rule.Attrs.GetValueOrDefault("text");
            if (rule.Attrs.GetValueOrDefault("aboveAverage") == "0")
                cf.AboveAverage = false;
            if (rule.Attrs.GetValueOrDefault("percent") == "1")
                cf.Percent = true;
            if (!string.IsNullOrEmpty(rule.Attrs.GetValueOrDefault("rank")))
                cf.Rank = ParseInt(rule.Attrs.GetValueOrDefault("rank"), 10);
            if (!string.IsNullOrEmpty(rule.Attrs.GetValueOrDefault("timePeriod")))
                cf.TimePeriod = rule.Attrs.GetValueOrDefault("timePeriod");
            // Resolve dxfId to CellStyle
            if (rule.Attrs.GetValueOrDefault("dxfId") != null)
            {
                var dxfId = ParseInt(rule.Attrs.GetValueOrDefault("dxfId"), 10);
                if (styles.Dxfs.At(dxfId) != null)
                    cf.Style = styles.Dxfs.At(dxfId);
            }

            // Parse formulas
            var formulas = XmlParser.Children(rule, "formula");
            if (!string.IsNullOrEmpty(formulas.At(0)?.Text))
                cf.Formula = formulas.At(0).Text;
            if (!string.IsNullOrEmpty(formulas.At(1)?.Text))
                cf.Formula2 = formulas.At(1).Text;
            // Parse colorScale
            var csNode = XmlParser.Child(rule, "colorScale");
            if (csNode != null)
            {
                var cfvos = XmlParser.Children(csNode, "cfvo").Select((c) => new CFValue { Type = c.Attrs.GetValueOrDefault("type") ?? "min", Val = c.Attrs.GetValueOrDefault("val") }).ToList();
                var colors = XmlParser.Children(csNode, "color").Select((c) => ParseOoxmlColor(c) ?? "").ToList();
                cf.ColorScale = new CFColorScale
                {
                    Type = "colorScale",
                    Cfvo = cfvos,
                    Color = colors
                };
            }

            // Parse dataBar
            var dbNode = XmlParser.Child(rule, "dataBar");
            if (dbNode != null)
            {
                var cfvos = XmlParser.Children(dbNode, "cfvo");
                var colorNode = XmlParser.Child(dbNode, "color");
                cf.DataBar = new CFDataBar
                {
                    Type = "dataBar",
                    ShowValue = dbNode.Attrs.GetValueOrDefault("showValue") != "0" ? null : false,
                    MinType = cfvos.At(0)?.Attrs.GetValueOrDefault("type"),
                    MinVal = cfvos.At(0)?.Attrs.GetValueOrDefault("val"),
                    MaxType = cfvos.At(1)?.Attrs.GetValueOrDefault("type"),
                    MaxVal = cfvos.At(1)?.Attrs.GetValueOrDefault("val"),
                    Color = ParseOoxmlColor(colorNode)
                };
            }

            // Parse iconSet
            var isNode = XmlParser.Child(rule, "iconSet");
            if (isNode != null)
            {
                var cfvos = XmlParser.Children(isNode, "cfvo").Select((c) => new CFValue { Type = c.Attrs.GetValueOrDefault("type") ?? "percent", Val = c.Attrs.GetValueOrDefault("val") }).ToList();
                cf.IconSet = new CFIconSet
                {
                    Type = "iconSet",
                    IconSet = isNode.Attrs.GetValueOrDefault("iconSet") ?? "3TrafficLights1",
                    Cfvo = cfvos,
                    ShowValue = isNode.Attrs.GetValueOrDefault("showValue") == "0" ? false : null,
                    Reverse = isNode.Attrs.GetValueOrDefault("reverse") == "1" ? true : null
                };
            }

            ws.AddConditionalFormat(cf);
        }
    }

    // ─── Data validation parsing ─────────────────────────────────────────────────
    internal static void ParseDataValidations(XmlNode node, Worksheet ws)
    {
        foreach (var dv in XmlParser.Children(node, "dataValidation"))
        {
            var sqref = dv.Attrs.GetValueOrDefault("sqref") ?? "";
            if (string.IsNullOrEmpty(sqref))
                continue;
            var type = dv.Attrs.GetValueOrDefault("type") ?? "whole";
            DataValidation val = new DataValidation
            {
                Type = type
            };
            if (!string.IsNullOrEmpty(dv.Attrs.GetValueOrDefault("operator")))
                val.Operator = dv.Attrs.GetValueOrDefault("operator");
            if (dv.Attrs.GetValueOrDefault("allowBlank") == "1")
                val.AllowBlank = true;
            if (dv.Attrs.GetValueOrDefault("showErrorMessage") == "1")
                val.ShowErrorAlert = true;
            if (!string.IsNullOrEmpty(dv.Attrs.GetValueOrDefault("errorTitle")))
                val.ErrorTitle = dv.Attrs.GetValueOrDefault("errorTitle");
            if (!string.IsNullOrEmpty(dv.Attrs.GetValueOrDefault("error")))
                val.Error = dv.Attrs.GetValueOrDefault("error");
            if (dv.Attrs.GetValueOrDefault("showInputMessage") == "1")
                val.ShowInputMessage = true;
            if (!string.IsNullOrEmpty(dv.Attrs.GetValueOrDefault("promptTitle")))
                val.PromptTitle = dv.Attrs.GetValueOrDefault("promptTitle");
            if (!string.IsNullOrEmpty(dv.Attrs.GetValueOrDefault("prompt")))
                val.Prompt = dv.Attrs.GetValueOrDefault("prompt");
            // showDropDown in OOXML means "suppress dropdown" (inverted semantics)
            if (dv.Attrs.GetValueOrDefault("showDropDown") == "1")
                val.ShowDropDown = false;
            var f1 = XmlParser.Child(dv, "formula1");
            var f2 = XmlParser.Child(dv, "formula2");
            if (!string.IsNullOrEmpty(f1?.Text))
            {
                if (type == "list" && f1.Text.StartsWith("\"") && f1.Text.EndsWith("\""))
                {
                    val.List = f1.Text.SliceRange(1, -1).SplitParts(",");
                }
                else
                {
                    val.Formula1 = f1.Text;
                }
            }

            if (!string.IsNullOrEmpty(f2?.Text))
                val.Formula2 = f2.Text;
            ws.AddDataValidation(sqref, val);
        }
    }

    // ─── Table XML parsing ────────────────────────────────────────────────────────
    internal static Table ParseTableXml(string xml, ParsedStyles styles)
    {
        try
        {
            var root = XmlParser.ParseXml(xml);
            var tag = XmlParser.LocalName(root.Tag);
            if (tag != "table")
                return null;
            var name = root.Attrs.GetValueOrDefault("name") ?? "";
            var displayName = root.Attrs.GetValueOrDefault("displayName") ?? name;
            var @ref = root.Attrs.GetValueOrDefault("ref") ?? "";
            var totalsCount = ParseInt(root.Attrs.GetValueOrDefault("totalsRowCount") ?? "0", 10);
            List<TableColumn> columns = [];
            var colsNode = Find(root, "tableColumns");
            if (colsNode != null)
            {
                foreach (var col in XmlParser.Children(colsNode, "tableColumn"))
                {
                    TableColumn tc = new TableColumn
                    {
                        Name = col.Attrs.GetValueOrDefault("name") ?? ""
                    };
                    if (!string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("totalsRowFunction")))
                        tc.TotalsRowFunction = col.Attrs.GetValueOrDefault("totalsRowFunction");
                    if (!string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("totalsRowFormula")))
                        tc.TotalsRowFormula = col.Attrs.GetValueOrDefault("totalsRowFormula");
                    if (!string.IsNullOrEmpty(col.Attrs.GetValueOrDefault("totalsRowLabel")))
                        tc.TotalsRowLabel = col.Attrs.GetValueOrDefault("totalsRowLabel");
                    if (col.Attrs.GetValueOrDefault("filterButton") == "0")
                        tc.FilterButton = false;
                    var dataDxfId = col.Attrs.GetValueOrDefault("dataDxfId");
                    if (dataDxfId != null)
                    {
                        var parsedStyle = styles.Dxfs.At(ParseInt(dataDxfId, 10));
                        if (parsedStyle != null)
                            tc.Style = parsedStyle;
                    }

                    columns.Add(tc);
                }
            }

            Table table = new Table
            {
                Name = name,
                Ref = @ref,
                Columns = columns
            };
            if ((!string.IsNullOrEmpty(displayName)) && displayName != name)
                table.DisplayName = displayName;
            if (totalsCount > 0)
                table.TotalsRow = true;
            var styleNode = Find(root, "tableStyleInfo");
            if (styleNode != null)
            {
                if (!string.IsNullOrEmpty(styleNode.Attrs.GetValueOrDefault("name")))
                    table.Style = styleNode.Attrs.GetValueOrDefault("name");
                if (styleNode.Attrs.GetValueOrDefault("showFirstColumn") == "1")
                    table.ShowFirstColumn = true;
                if (styleNode.Attrs.GetValueOrDefault("showLastColumn") == "1")
                    table.ShowLastColumn = true;
                if (styleNode.Attrs.GetValueOrDefault("showRowStripes") == "1")
                    table.ShowRowStripes = true;
                if (styleNode.Attrs.GetValueOrDefault("showColumnStripes") == "1")
                    table.ShowColumnStripes = true;
            }

            return table;
        }
        catch
        {
            return null;
        }
    }

    /* Resolve a relative path (e.g. "../tables/table1.xml") against a base directory */
    // ─── Drawing / Image parsing ──────────────────────────────────────────────────
    internal static int EMU_PX = 9525;
    internal static ImagePosition ParseAnchorPos(XmlNode node)
    {
        return new ImagePosition
        {
            Col = ParseInt(XmlParser.Child(node, "col")?.Text ?? "0", 10),
            Row = ParseInt(XmlParser.Child(node, "row")?.Text ?? "0", 10),
            ColOff = ParseInt(XmlParser.Child(node, "colOff")?.Text ?? "0", 10),
            RowOff = ParseInt(XmlParser.Child(node, "rowOff")?.Text ?? "0", 10)
        };
    }

    internal static string ExtToFormat(string ext)
    {
        Dictionary<string, string> map = new Dictionary<string, string>
        {
            ["png"] = "png",
            ["jpg"] = "jpeg",
            ["jpeg"] = "jpeg",
            ["gif"] = "gif",
            ["emf"] = "emf",
            ["wmf"] = "wmf",
            ["tiff"] = "tiff",
            ["tif"] = "tiff",
            ["svg"] = "svg",
            ["ico"] = "ico",
            ["webp"] = "webp",
            ["bmp"] = "bmp"
        };
        return map.GetValueOrDefault(ext.ToLowerInvariant()) ?? "png";
    }

    internal static void ParseDrawingObjects(string drawXml, Dictionary<string, RelEntry> drawRels, string drawDir, Func<string, ZipReadEntry> getEntry, Worksheet ws)
    {
        var root = XmlParser.ParseXml(drawXml);
        foreach (var anchor in root.Children)
        {
            var tag = XmlParser.LocalName(anchor.Tag);
            if (tag != "twoCellAnchor" && tag != "oneCellAnchor" && tag != "absoluteAnchor")
                continue;
            // Parse anchor position
            var anchorFrom = ParseDrawingAnchorFrom(anchor, tag);
            // Try image first: find <pic> element
            var pic = FindDescendant(anchor, "pic");
            if (pic != null)
            {
                ParseDrawingImage(pic, anchor, tag, anchorFrom, drawRels, drawDir, getEntry, ws);
                continue;
            }

            // Try chart: find <graphicFrame> with chart reference
            var graphicFrame = FindDescendant(anchor, "graphicFrame");
            if (graphicFrame != null)
            {
                ParseDrawingChart(graphicFrame, anchor, tag, drawRels, drawDir, getEntry, ws);
                continue;
            }

            // Try math equation: find <m:oMath> inside shape text body
            var oMath = FindDescendant(anchor, "oMath");
            if (oMath != null)
            {
                ParseDrawingMathEquation(oMath, anchor, tag, anchorFrom, ws);
                continue;
            }

            // Try shape: find <sp> element
            var sp = FindDescendant(anchor, "sp");
            if (sp != null)
            {
                ParseDrawingShape(sp, anchor, tag, ws);
                continue;
            }
        }
    }

    // ─── Chart parsing from drawing ────────────────────────────────────────────
    internal static void ParseDrawingChart(XmlNode graphicFrame, XmlNode anchor, string tag, Dictionary<string, RelEntry> drawRels, string drawDir, Func<string, ZipReadEntry> getEntry, Worksheet ws)
    {
        // Find chart reference: <a:graphic><a:graphicData><c:chart r:id="rId1"/>
        var chartRef = FindDescendant(graphicFrame, "chart");
        if (chartRef == null || drawRels == null)
            return;
        var rId = (chartRef.Attrs.GetValueOrDefault("r:id") ?? XmlParser.Attr(chartRef, "r:id")) ?? "";
        if (string.IsNullOrEmpty(rId))
            return;
        var rel = drawRels.GetValueOrDefault(rId);
        if (rel == null)
            return;
        string chartPath = rel.Target.StartsWith("/") ? rel.Target.SliceRange(1) : ResolvePath(drawDir, rel.Target);
        var chartEntry = getEntry(chartPath);
        if (chartEntry == null)
            return;
        var dec = Encoding.UTF8;
        var chartXml = dec.GetString(chartEntry.Data);
        var chartRoot = XmlParser.ParseXml(chartXml);
        // Parse from/to anchors
        ChartPosition from = new ChartPosition
        {
            Col = 0,
            Row = 0
        };
        ChartPosition to = new ChartPosition
        {
            Col = 8,
            Row = 15
        };
        if (tag == "twoCellAnchor")
        {
            var fromNode = XmlParser.Child(anchor, "from");
            var toNode = XmlParser.Child(anchor, "to");
            if (fromNode != null)
            {
                from = new ChartPosition
                {
                    Col = ParseInt(XmlParser.Child(fromNode, "col")?.Text ?? "0", 10),
                    Row = ParseInt(XmlParser.Child(fromNode, "row")?.Text ?? "0", 10)
                };
            }

            if (toNode != null)
            {
                to = new ChartPosition
                {
                    Col = ParseInt(XmlParser.Child(toNode, "col")?.Text ?? "0", 10),
                    Row = ParseInt(XmlParser.Child(toNode, "row")?.Text ?? "0", 10)
                };
            }
        }

        // Find the chart plot area
        var plotArea = FindDescendant(chartRoot, "plotArea");
        if (plotArea == null)
            return;
        // Determine chart type from child elements
        Dictionary<string, string> chartTypeMap = new Dictionary<string, string>
        {
            ["barChart"] = "column",
            ["bar3DChart"] = "column",
            ["lineChart"] = "line",
            ["line3DChart"] = "line",
            ["areaChart"] = "area",
            ["area3DChart"] = "area",
            ["pieChart"] = "pie",
            ["pie3DChart"] = "pie",
            ["doughnutChart"] = "doughnut",
            ["scatterChart"] = "scatter",
            ["bubbleChart"] = "bubble",
            ["radarChart"] = "radar",
            ["stockChart"] = "stock"
        };
        string chartType = "column";
        XmlNode chartGroupNode = default;
        foreach (var plotChild in plotArea.Children)
        {
            var localTag = XmlParser.LocalName(plotChild.Tag);
            if (!string.IsNullOrEmpty(chartTypeMap.GetValueOrDefault(localTag)))
            {
                chartType = chartTypeMap.GetValueOrDefault(localTag);
                chartGroupNode = plotChild;
                // Refine bar → column vs horizontal bar
                if (localTag == "barChart" || localTag == "bar3DChart")
                {
                    var barDir = XmlParser.Child(plotChild, "barDir");
                    var barDirVal = barDir?.Attrs.GetValueOrDefault("val") ?? "";
                    if (barDirVal == "bar")
                        chartType = "bar";
                    // Check grouping for stacked
                    var grouping = XmlParser.Child(plotChild, "grouping");
                    var grpVal = grouping?.Attrs.GetValueOrDefault("val") ?? "";
                    if (grpVal == "stacked")
                        chartType = chartType == "bar" ? "barStacked" : "columnStacked";
                    if (grpVal == "percentStacked")
                        chartType = chartType == "bar" ? "barStacked100" : "columnStacked100";
                }

                // Line with markers
                if (localTag == "lineChart")
                {
                    var marker = FindDescendant(plotChild, "marker");
                    if (marker != null)
                    {
                        var markerVal = XmlParser.Child(marker, "symbol")?.Attrs.GetValueOrDefault("val") ?? "";
                        if ((!string.IsNullOrEmpty(markerVal)) && markerVal != "none")
                            chartType = "lineMarker";
                    }
                }

                if (localTag == "scatterChart")
                {
                    var scatterStyle = XmlParser.Child(plotChild, "scatterStyle");
                    if (scatterStyle?.Attrs.GetValueOrDefault("val")?.Contains("Smooth") == true)
                        chartType = "scatterSmooth";
                }

                if (localTag == "radarChart")
                {
                    var radarStyle = XmlParser.Child(plotChild, "radarStyle");
                    if (radarStyle?.Attrs.GetValueOrDefault("val") == "filled")
                        chartType = "radarFilled";
                }

                break;
            }
        }

        if (chartGroupNode == null)
            return;
        // Parse series
        List<ChartSeries> series = [];
        foreach (var ser in XmlParser.Children(chartGroupNode, "ser"))
        {
            ChartSeries s = new ChartSeries
            {
                Values = ""
            };
            // Series name
            var tx = XmlParser.Child(ser, "tx");
            if (tx != null)
            {
                var strRef = FindDescendant(tx, "strRef");
                if (strRef != null)
                {
                    var f = XmlParser.Child(strRef, "f");
                    if (!string.IsNullOrEmpty(f?.Text))
                        s.Name = f.Text;
                    // Try to get cached value
                    var strCache = XmlParser.Child(strRef, "strCache");
                    if (strCache != null)
                    {
                        var pt = FindDescendant(strCache, "pt");
                        XmlNode v0 = pt != null ? FindDescendant(pt, "v") : null;
                        if (!string.IsNullOrEmpty(v0?.Text))
                            s.Name = v0.Text;
                    }
                }

                var v = FindDescendant(tx, "v");
                if ((!string.IsNullOrEmpty(v?.Text)) && string.IsNullOrEmpty(s.Name))
                    s.Name = v.Text;
            }

            // Values
            var val = XmlParser.Child(ser, "val") != null ? XmlParser.Child(ser, "val") : XmlParser.Child(ser, "yVal");
            if (val != null)
            {
                var numRef = FindDescendant(val, "numRef");
                if (numRef != null)
                {
                    var f = XmlParser.Child(numRef, "f");
                    if (!string.IsNullOrEmpty(f?.Text))
                        s.Values = f.Text;
                }
            }

            // Categories
            var cat = XmlParser.Child(ser, "cat") != null ? XmlParser.Child(ser, "cat") : XmlParser.Child(ser, "xVal");
            if (cat != null)
            {
                var strRef = FindDescendant(cat, "strRef");
                var numRef = FindDescendant(cat, "numRef");
                var @ref = strRef != null ? strRef : numRef;
                if (@ref != null)
                {
                    var f = XmlParser.Child(@ref, "f");
                    if (!string.IsNullOrEmpty(f?.Text))
                        s.Categories = f.Text;
                }
            }

            // Color
            var spPr = XmlParser.Child(ser, "spPr");
            if (spPr != null)
            {
                var solidFill = XmlParser.Child(spPr, "solidFill");
                if (solidFill != null)
                {
                    var srgb = XmlParser.Child(solidFill, "srgbClr");
                    if (!string.IsNullOrEmpty(srgb?.Attrs.GetValueOrDefault("val")))
                        s.Color = "#" + srgb.Attrs.GetValueOrDefault("val");
                }
            }

            if (!string.IsNullOrEmpty(s.Values))
                series.Add(s);
        }

        if (series.Count == 0)
            return;
        // Title
        string title = default;
        var titleNode = XmlParser.Child(chartRoot, "title") != null ? XmlParser.Child(chartRoot, "title") : FindDescendant(chartRoot, "title");
        if (titleNode != null)
        {
            // Look for a:t text within the title
            var aT = FindDescendant(titleNode, "t");
            if (!string.IsNullOrEmpty(aT?.Text))
                title = aT.Text;
        }

        // Axes
        ChartAxis xAxis = default;
        ChartAxis yAxis = default;
        var catAx = FindDescendant(plotArea, "catAx") != null ? FindDescendant(plotArea, "catAx") : FindDescendant(plotArea, "dateAx");
        var valAx = FindDescendant(plotArea, "valAx");
        if (catAx != null)
        {
            xAxis = new ChartAxis();
            var axTitle = FindDescendant(catAx, "title");
            if (axTitle != null)
            {
                var t = FindDescendant(axTitle, "t");
                if (!string.IsNullOrEmpty(t?.Text))
                    xAxis.Title = t.Text;
            }
        }

        if (valAx != null)
        {
            yAxis = new ChartAxis();
            var axTitle = FindDescendant(valAx, "title");
            if (axTitle != null)
            {
                var t = FindDescendant(axTitle, "t");
                if (!string.IsNullOrEmpty(t?.Text))
                    yAxis.Title = t.Text;
            }

            var gridLines = XmlParser.Child(valAx, "majorGridlines");
            if (gridLines != null)
                yAxis.GridLines = true;
        }

        // Legend
        ChartLegend legend = null;
        var legendNode = FindDescendant(chartRoot, "legend");
        if (legendNode != null)
        {
            var legendPos = XmlParser.Child(legendNode, "legendPos");
            var posVal = legendPos?.Attrs.GetValueOrDefault("val");
            legend = !string.IsNullOrEmpty(posVal) ? posVal : true;
        }

        // Vary colors
        var varyColors = XmlParser.Child(chartGroupNode, "varyColors");
        var varyColorsVal = varyColors?.Attrs.GetValueOrDefault("val") != "0";
        Chart chart = new Chart
        {
            Type = chartType,
            Series = series,
            From = from,
            To = to
        };
        if (!string.IsNullOrEmpty(title))
            chart.Title = title;
        if (xAxis != null)
            chart.XAxis = xAxis;
        if (yAxis != null)
            chart.YAxis = yAxis;
        if (legend != null)
            chart.Legend = legend;
        if (varyColorsVal)
            chart.VaryColors = true;
        ws.AddChart(chart);
    }

    // ─── Shape parsing from drawing ──────────────────────────────────────────
    internal static void ParseDrawingShape(XmlNode sp, XmlNode anchor, string tag, Worksheet ws)
    {
        // Parse from/to positions
        ChartPosition from = new ChartPosition
        {
            Col = 0,
            Row = 0
        };
        ChartPosition to = new ChartPosition
        {
            Col = 2,
            Row = 2
        };
        if (tag == "twoCellAnchor")
        {
            var fromNode = XmlParser.Child(anchor, "from");
            var toNode = XmlParser.Child(anchor, "to");
            if (fromNode != null)
            {
                from = new ChartPosition
                {
                    Col = ParseInt(XmlParser.Child(fromNode, "col")?.Text ?? "0", 10),
                    Row = ParseInt(XmlParser.Child(fromNode, "row")?.Text ?? "0", 10)
                };
            }

            if (toNode != null)
            {
                to = new ChartPosition
                {
                    Col = ParseInt(XmlParser.Child(toNode, "col")?.Text ?? "0", 10),
                    Row = ParseInt(XmlParser.Child(toNode, "row")?.Text ?? "0", 10)
                };
            }
        }

        // Shape properties
        var spPr = FindDescendant(sp, "spPr");
        string shapeType = "rect";
        string fillColor = default;
        string lineColor = default;
        double? lineWidth = default;
        double? rotation = default;
        if (spPr != null)
        {
            // Preset geometry
            var prstGeom = FindDescendant(spPr, "prstGeom");
            if (prstGeom != null)
            {
                var prst = prstGeom.Attrs.GetValueOrDefault("prst") ?? "";
                var validTypes = new HashSet<string>(new List<string> { "rect", "roundRect", "ellipse", "triangle", "diamond", "pentagon", "hexagon", "octagon", "star5", "star6", "rightArrow", "leftArrow", "upArrow", "downArrow", "line", "curvedConnector3", "callout1", "callout2", "cloud", "heart", "lightningBolt", "sun", "moon", "smileyFace", "flowChartProcess", "flowChartDecision", "flowChartTerminator", "flowChartDocument" });
                if (validTypes.Contains(prst))
                    shapeType = prst;
            }

            // Fill color
            var solidFill = XmlParser.Child(spPr, "solidFill");
            if (solidFill != null)
            {
                var srgb = XmlParser.Child(solidFill, "srgbClr");
                if (!string.IsNullOrEmpty(srgb?.Attrs.GetValueOrDefault("val")))
                    fillColor = "#" + srgb.Attrs.GetValueOrDefault("val");
                var schemeClr = XmlParser.Child(solidFill, "schemeClr");
                if (!string.IsNullOrEmpty(schemeClr?.Attrs.GetValueOrDefault("val")))
                    fillColor = "theme:" + schemeClr.Attrs.GetValueOrDefault("val");
            }

            // Line
            var ln = XmlParser.Child(spPr, "ln");
            if (ln != null)
            {
                var w = ln.Attrs.GetValueOrDefault("w");
                if (!string.IsNullOrEmpty(w))
                    lineWidth = Round(ParseInt(w, 10) / (double)EMU_PX);
                var lineFill = XmlParser.Child(ln, "solidFill");
                if (lineFill != null)
                {
                    var srgb = XmlParser.Child(lineFill, "srgbClr");
                    if (!string.IsNullOrEmpty(srgb?.Attrs.GetValueOrDefault("val")))
                        lineColor = "#" + srgb.Attrs.GetValueOrDefault("val");
                }
            }

            // Transform - rotation
            var xfrm = FindDescendant(spPr, "xfrm");
            if (!string.IsNullOrEmpty(xfrm?.Attrs.GetValueOrDefault("rot")))
                rotation = ParseInt(xfrm.Attrs.GetValueOrDefault("rot"), 10) / (double)60000;
        }

        // Text body
        string text = default;
        Font font = default;
        var txBody = FindDescendant(sp, "txBody");
        if (txBody != null)
        {
            // Check if this is WordArt (has prstTxWarp/bodyPr with preset transform)
            var bodyPr = XmlParser.Child(txBody, "bodyPr");
            XmlNode prstTxWarp = bodyPr != null ? XmlParser.Child(bodyPr, "prstTxWarp") : null;
            var wordArtPreset = (prstTxWarp?.Attrs.GetValueOrDefault("prst") ?? bodyPr?.Attrs.GetValueOrDefault("prstTxWarp")) ?? "";
            // Collect text from all paragraphs
            List<string> textParts = [];
            foreach (var p in XmlParser.Children(txBody, "p"))
            {
                foreach (var r in XmlParser.Children(p, "r"))
                {
                    var t = XmlParser.Child(r, "t");
                    if (!string.IsNullOrEmpty(t?.Text))
                        textParts.Add(t.Text);
                    // Parse font from run properties
                    if (font == null)
                    {
                        var rPr = XmlParser.Child(r, "rPr");
                        if (rPr != null)
                        {
                            font = new Font();
                            if (!string.IsNullOrEmpty(rPr.Attrs.GetValueOrDefault("sz")))
                                font.Size = ParseInt(rPr.Attrs.GetValueOrDefault("sz"), 10) / (double)100;
                            if (rPr.Attrs.GetValueOrDefault("b") == "1")
                                font.Bold = true;
                            if (rPr.Attrs.GetValueOrDefault("i") == "1")
                                font.Italic = true;
                            var latin = FindDescendant(rPr, "latin");
                            if (!string.IsNullOrEmpty(latin?.Attrs.GetValueOrDefault("typeface")))
                                font.Name = latin.Attrs.GetValueOrDefault("typeface");
                            var solidFill = XmlParser.Child(rPr, "solidFill");
                            if (solidFill != null)
                            {
                                var srgb = XmlParser.Child(solidFill, "srgbClr");
                                if (!string.IsNullOrEmpty(srgb?.Attrs.GetValueOrDefault("val")))
                                    font.Color = "#" + srgb.Attrs.GetValueOrDefault("val");
                            }
                        }
                    }
                }
            }

            text = textParts.JoinText("");
            // If this is a WordArt, add as WordArt instead of shape
            var validWordArtPresets = new HashSet<string>(new List<string> { "textPlain", "textArchUp", "textArchDown", "textCircle", "textWave1", "textWave2", "textInflate", "textDeflate", "textFadeUp", "textFadeDown", "textFadeLeft", "textFadeRight", "textSlantUp", "textSlantDown", "textCascadeUp", "textCascadeDown", "textChevron", "textRingInside", "textRingOutside", "textStop" });
            if ((!string.IsNullOrEmpty(wordArtPreset)) && validWordArtPresets.Contains(wordArtPreset) && (!string.IsNullOrEmpty(text)))
            {
                WordArt wa = new WordArt
                {
                    Text = text,
                    From = from,
                    To = to
                };
                if (wordArtPreset != "textPlain")
                    wa.Preset = wordArtPreset;
                if (font != null)
                    wa.Font = font;
                if (!string.IsNullOrEmpty(fillColor))
                    wa.FillColor = fillColor;
                if (!string.IsNullOrEmpty(lineColor))
                    wa.OutlineColor = lineColor;
                ws.AddWordArt(wa);
                return;
            }
        }

        Shape shape = new Shape
        {
            Type = shapeType,
            From = from,
            To = to
        };
        if (!string.IsNullOrEmpty(text))
            shape.Text = text;
        if (!string.IsNullOrEmpty(fillColor))
            shape.FillColor = fillColor;
        if (!string.IsNullOrEmpty(lineColor))
            shape.LineColor = lineColor;
        if (IsNonzero(lineWidth))
            shape.LineWidth = lineWidth;
        if (font != null)
            shape.Font = font;
        if (IsNonzero(rotation))
            shape.Rotation = rotation;
        ws.AddShape(shape);
    }

    /* ── Sparkline parsing from extLst ───────────────────────────────────────── */
    internal static void ParseSparklineExtensions(XmlNode extLst, Worksheet ws)
    {
        foreach (var ext in XmlParser.Children(extLst, "ext"))
        {
            // Sparkline groups live inside an <ext> with a specific URI
            var sparklineGroups = ext.Children?.Where((c) => c != null && XmlParser.LocalName(c.Tag) == "sparklineGroups").ToList();
            if ((sparklineGroups?.Count ?? 0) == 0)
                continue;
            foreach (var groups in sparklineGroups)
            {
                foreach (var group in XmlParser.Children(groups, "sparklineGroup"))
                {
                    // Group-level attributes
                    var typeAttr = group.Attrs.GetValueOrDefault("type") ?? "line";
                    string spkType = typeAttr == "column" ? "bar" : (typeAttr == "stacked" ? "stacked" : "line");
                    // Group-level colors
                    var colorSeries = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorSeries");
                    var colorHigh = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorHigh");
                    var colorLow = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorLow");
                    var colorFirst = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorFirst");
                    var colorLast = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorLast");
                    var colorNegative = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorNegative");
                    var colorMarkers = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "colorMarkers");
                    // Group-level boolean flags
                    var showHigh = group.Attrs.GetValueOrDefault("high") == "1";
                    var showLow = group.Attrs.GetValueOrDefault("low") == "1";
                    var showFirst = group.Attrs.GetValueOrDefault("first") == "1";
                    var showLast = group.Attrs.GetValueOrDefault("last") == "1";
                    var showNegative = group.Attrs.GetValueOrDefault("negative") == "1";
                    var showMarkers = group.Attrs.GetValueOrDefault("markers") == "1";
                    // Line width
                    var lwAttr = group.Attrs.GetValueOrDefault("lineWeight");
                    double? lineWidth = !string.IsNullOrEmpty(lwAttr) ? ParseFloat(lwAttr) : null;
                    // Min/max axis
                    string minAxisType = group.Attrs.GetValueOrDefault("minAxisType") == "individual" ? "individual" : (group.Attrs.GetValueOrDefault("minAxisType") == "custom" ? "custom" : null);
                    string maxAxisType = group.Attrs.GetValueOrDefault("maxAxisType") == "individual" ? "individual" : (group.Attrs.GetValueOrDefault("maxAxisType") == "custom" ? "custom" : null);
                    // Find <sparklines> container
                    var sparklinesNode = group.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "sparklines");
                    if (sparklinesNode == null)
                        continue;
                    // Each <sparkline> within the group
                    var sparklineNodes = sparklinesNode.Children?.Where((c) => c != null && XmlParser.LocalName(c.Tag) == "sparkline").ToList();
                    if (sparklineNodes == null)
                        continue;
                    foreach (var spk in sparklineNodes)
                    {
                        // <xm:f> = data range, <xm:sqref> = location cell
                        var fNode = spk.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "f");
                        var sqrefNode = spk.Children?.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "sqref");
                        var dataRange = fNode?.Text ?? "";
                        var location = sqrefNode?.Text ?? "";
                        if (string.IsNullOrEmpty(dataRange) || string.IsNullOrEmpty(location))
                            continue;
                        Sparkline sp = new Sparkline
                        {
                            Type = spkType,
                            DataRange = dataRange,
                            Location = location
                        };
                        // Assign colors
                        if (colorSeries != null)
                        {
                            var rgb = colorSeries.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.Color = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorSeries.Attrs.GetValueOrDefault("theme")))
                                sp.Color = ParseOoxmlColor(colorSeries);
                        }

                        if (colorHigh != null)
                        {
                            var rgb = colorHigh.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.HighColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorHigh.Attrs.GetValueOrDefault("theme")))
                                sp.HighColor = ParseOoxmlColor(colorHigh);
                        }

                        if (colorLow != null)
                        {
                            var rgb = colorLow.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.LowColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorLow.Attrs.GetValueOrDefault("theme")))
                                sp.LowColor = ParseOoxmlColor(colorLow);
                        }

                        if (colorFirst != null)
                        {
                            var rgb = colorFirst.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.FirstColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorFirst.Attrs.GetValueOrDefault("theme")))
                                sp.FirstColor = ParseOoxmlColor(colorFirst);
                        }

                        if (colorLast != null)
                        {
                            var rgb = colorLast.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.LastColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorLast.Attrs.GetValueOrDefault("theme")))
                                sp.LastColor = ParseOoxmlColor(colorLast);
                        }

                        if (colorNegative != null)
                        {
                            var rgb = colorNegative.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.NegativeColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorNegative.Attrs.GetValueOrDefault("theme")))
                                sp.NegativeColor = ParseOoxmlColor(colorNegative);
                        }

                        if (colorMarkers != null)
                        {
                            var rgb = colorMarkers.Attrs.GetValueOrDefault("rgb");
                            if (!string.IsNullOrEmpty(rgb))
                                sp.MarkersColor = "#" + rgb.SliceRange(2);
                            if (!string.IsNullOrEmpty(colorMarkers.Attrs.GetValueOrDefault("theme")))
                                sp.MarkersColor = ParseOoxmlColor(colorMarkers);
                        }

                        // Assign flags
                        if (showHigh)
                            sp.ShowHigh = true;
                        if (showLow)
                            sp.ShowLow = true;
                        if (showFirst)
                            sp.ShowFirst = true;
                        if (showLast)
                            sp.ShowLast = true;
                        if (showNegative)
                            sp.ShowNegative = true;
                        if (showMarkers)
                            sp.ShowMarkers = true;
                        if (lineWidth != null)
                            sp.LineWidth = lineWidth;
                        if (!string.IsNullOrEmpty(minAxisType))
                            sp.MinAxisType = minAxisType;
                        if (!string.IsNullOrEmpty(maxAxisType))
                            sp.MaxAxisType = maxAxisType;
                        ws.AddSparkline(sp);
                    }
                }
            }
        }
    }

    internal static DrawingAnchor ParseDrawingAnchorFrom(XmlNode anchor, string tag)
    {
        DrawingAnchor result = new DrawingAnchor();
        if (tag == "twoCellAnchor" || tag == "oneCellAnchor")
        {
            var fromNode = XmlParser.Child(anchor, "from");
            if (fromNode != null)
            {
                result.From = new ChartPosition
                {
                    Col = ParseInt(XmlParser.Child(fromNode, "col")?.Text ?? "0", 10),
                    Row = ParseInt(XmlParser.Child(fromNode, "row")?.Text ?? "0", 10),
                    ColOff = ParseInt(XmlParser.Child(fromNode, "colOff")?.Text ?? "0", 10),
                    RowOff = ParseInt(XmlParser.Child(fromNode, "rowOff")?.Text ?? "0", 10)
                };
            }
        }

        if (tag == "oneCellAnchor")
        {
            var ext2 = FindDescendant(anchor, "ext");
            if (ext2 != null)
            {
                result.Width = ParseInt(ext2.Attrs.GetValueOrDefault("cx") ?? "0", 10);
                result.Height = ParseInt(ext2.Attrs.GetValueOrDefault("cy") ?? "0", 10);
            }
        }

        return result;
    }

    internal static void ParseDrawingImage(XmlNode pic, XmlNode anchor, string tag, DrawingAnchor anchorInfo, Dictionary<string, RelEntry> drawRels, string drawDir, Func<string, ZipReadEntry> getEntry, Worksheet ws)
    {
        var blipFill = FindDescendant(pic, "blipFill");
        XmlNode blip = blipFill != null ? FindDescendant(blipFill, "blip") : null;
        var embedId = (blip?.Attrs.GetValueOrDefault("r:embed") ?? blip?.Attrs.GetValueOrDefault("embed")) ?? "";
        if (string.IsNullOrEmpty(embedId) || drawRels == null)
            return;
        var imgRel = drawRels.GetValueOrDefault(embedId);
        if (imgRel == null)
            return;
        string imgPath = imgRel.Target.StartsWith("/") ? imgRel.Target.SliceRange(1) : ResolvePath(drawDir, imgRel.Target);
        var imgEntry = getEntry(imgPath);
        if (imgEntry == null)
            return;
        var ext = imgPath.SplitParts(".").Pop() ?? "png";
        var format = ExtToFormat(ext);
        var cNvPr = FindDescendant(pic, "cNvPr");
        var altText = !string.IsNullOrEmpty(cNvPr?.Attrs.GetValueOrDefault("descr")) ? cNvPr?.Attrs.GetValueOrDefault("descr") : null;
        Image img = new Image
        {
            Data = imgEntry.Data,
            Format = format
        };
        if (!string.IsNullOrEmpty(altText))
            img.AltText = altText;
        if (tag == "twoCellAnchor")
        {
            var fromNode = XmlParser.Child(anchor, "from");
            var toNode = XmlParser.Child(anchor, "to");
            if (fromNode != null)
                img.From = ParseAnchorPos(fromNode);
            if (toNode != null)
                img.To = ParseAnchorPos(toNode);
        }
        else if (tag == "oneCellAnchor")
        {
            if (anchorInfo.From != null)
                img.From = new ImagePosition
                {
                    Col = anchorInfo.From.Col,
                    Row = anchorInfo.From.Row
                };
            if (IsNonzero(anchorInfo.Width))
                img.Width = Round(anchorInfo.Width.Value / (double)EMU_PX);
            if (IsNonzero(anchorInfo.Height))
                img.Height = Round(anchorInfo.Height.Value / (double)EMU_PX);
        }
        else
        {
            var posNode = XmlParser.Child(anchor, "pos");
            var ext2 = XmlParser.Child(anchor, "ext");
            if (posNode != null)
            {
                img.Position = new Point
                {
                    X = Round(ParseInt(posNode.Attrs.GetValueOrDefault("x") ?? "0", 10) / (double)EMU_PX),
                    Y = Round(ParseInt(posNode.Attrs.GetValueOrDefault("y") ?? "0", 10) / (double)EMU_PX)
                };
            }

            if (ext2 != null)
            {
                img.Width = Round(ParseInt(ext2.Attrs.GetValueOrDefault("cx") ?? "0", 10) / (double)EMU_PX);
                img.Height = Round(ParseInt(ext2.Attrs.GetValueOrDefault("cy") ?? "0", 10) / (double)EMU_PX);
            }
        }

        ws.AddImage(img);
    }

    internal static void ParseDrawingMathEquation(XmlNode oMath, XmlNode anchor, string tag, DrawingAnchor anchorInfo, Worksheet ws)
    {
        var elements = ParseOmmlChildren(oMath);
        if (elements.Count == 0)
            return;
        var from = anchorInfo.From ?? new ChartPosition
        {
            Col = 0,
            Row = 0
        };
        MathEquation eq = new MathEquation
        {
            Elements = elements,
            From = from
        };
        if (IsNonzero(anchorInfo.Width))
            eq.Width = anchorInfo.Width;
        if (IsNonzero(anchorInfo.Height))
            eq.Height = anchorInfo.Height;
        // Try to get font size from first run's rPr
        var firstRPr = FindDescendant(oMath, "rPr");
        if (firstRPr != null)
        {
            var szAttr = firstRPr.Attrs.GetValueOrDefault("sz");
            if (!string.IsNullOrEmpty(szAttr))
                eq.FontSize = ParseInt(szAttr, 10) / (double)100;
            var latin = FindDescendant(firstRPr, "latin");
            if (!string.IsNullOrEmpty(latin?.Attrs.GetValueOrDefault("typeface")))
                eq.FontName = latin.Attrs.GetValueOrDefault("typeface");
        }

        ws.AddMathEquation(eq);
    }

    /* Parse OMML children into MathElement[] */
    internal static List<MathElement> ParseOmmlChildren(XmlNode node)
    {
        List<MathElement> elements = [];
        foreach (var c in node.Children)
        {
            var el = ParseOmmlElement(c);
            if (el != null)
                elements.Add(el);
        }

        return elements;
    }

    internal static MathElement ParseOmmlElement(XmlNode node)
    {
        var tag = XmlParser.LocalName(node.Tag);
        switch (tag)
        {
            case "r":
                {
                    // Run: <m:r><m:t>text</m:t></m:r>
                    var t = FindDescendant(node, "t");
                    return new MathElement
                    {
                        Type = "text",
                        Text = t?.Text ?? ""
                    };
                }

            case "f":
                {
                    // Fraction: <m:f><m:num>...</m:num><m:den>...</m:den></m:f>
                    var num = XmlParser.Child(node, "num");
                    var den = XmlParser.Child(node, "den");
                    return new MathElement
                    {
                        Type = "frac",
                        Base = num != null ? ParseOmmlChildren(num) : new List<MathElement>(),
                        Argument = den != null ? ParseOmmlChildren(den) : new List<MathElement>()
                    };
                }

            case "sSup":
                {
                    var e = XmlParser.Child(node, "e");
                    var sup = XmlParser.Child(node, "sup");
                    return new MathElement
                    {
                        Type = "sup",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>(),
                        Argument = sup != null ? ParseOmmlChildren(sup) : new List<MathElement>()
                    };
                }

            case "sSub":
                {
                    var e = XmlParser.Child(node, "e");
                    var sub = XmlParser.Child(node, "sub");
                    return new MathElement
                    {
                        Type = "sub",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>(),
                        Argument = sub != null ? ParseOmmlChildren(sub) : new List<MathElement>()
                    };
                }

            case "sSubSup":
                {
                    var e = XmlParser.Child(node, "e");
                    var sub = XmlParser.Child(node, "sub");
                    var sup = XmlParser.Child(node, "sup");
                    return new MathElement
                    {
                        Type = "subSup",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>(),
                        Subscript = sub != null ? ParseOmmlChildren(sub) : new List<MathElement>(),
                        Superscript = sup != null ? ParseOmmlChildren(sup) : new List<MathElement>()
                    };
                }

            case "nary":
                {
                    var naryPr = XmlParser.Child(node, "naryPr");
                    XmlNode chrNode = naryPr != null ? XmlParser.Child(naryPr, "chr") : null;
                    var @operator = (chrNode?.Attrs.GetValueOrDefault("m:val") ?? chrNode?.Attrs.GetValueOrDefault("val")) ?? "∑";
                    var sub = XmlParser.Child(node, "sub");
                    var sup = XmlParser.Child(node, "sup");
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "nary",
                        Operator = @operator,
                        Lower = sub != null ? ParseOmmlChildren(sub) : new List<MathElement>(),
                        Upper = sup != null ? ParseOmmlChildren(sup) : new List<MathElement>(),
                        Body = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "rad":
                {
                    var radPr = XmlParser.Child(node, "radPr");
                    XmlNode degHide = radPr != null ? XmlParser.Child(radPr, "degHide") : null;
                    var hideDegree = degHide?.Attrs.GetValueOrDefault("m:val") == "1" || degHide?.Attrs.GetValueOrDefault("val") == "1";
                    var deg = XmlParser.Child(node, "deg");
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "rad",
                        HideDegree = hideDegree,
                        Degree = deg != null ? ParseOmmlChildren(deg) : new List<MathElement>(),
                        Body = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "d":
                {
                    var dPr = XmlParser.Child(node, "dPr");
                    XmlNode begChr = dPr != null ? XmlParser.Child(dPr, "begChr") : null;
                    XmlNode endChr = dPr != null ? XmlParser.Child(dPr, "endChr") : null;
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "delim",
                        Open = (begChr?.Attrs.GetValueOrDefault("m:val") ?? begChr?.Attrs.GetValueOrDefault("val")) ?? "(",
                        Close = (endChr?.Attrs.GetValueOrDefault("m:val") ?? endChr?.Attrs.GetValueOrDefault("val")) ?? ")",
                        Body = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "func":
                {
                    var fName = XmlParser.Child(node, "fName");
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "func",
                        Base = fName != null ? ParseOmmlChildren(fName) : new List<MathElement>(),
                        Argument = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "groupChr":
                {
                    var groupChrPr = XmlParser.Child(node, "groupChrPr");
                    XmlNode chrNode = groupChrPr != null ? XmlParser.Child(groupChrPr, "chr") : null;
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "groupChar",
                        Operator = (chrNode?.Attrs.GetValueOrDefault("m:val") ?? chrNode?.Attrs.GetValueOrDefault("val")) ?? "⏟",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "acc":
                {
                    var accPr = XmlParser.Child(node, "accPr");
                    XmlNode chrNode = accPr != null ? XmlParser.Child(accPr, "chr") : null;
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "accent",
                        Operator = (chrNode?.Attrs.GetValueOrDefault("m:val") ?? chrNode?.Attrs.GetValueOrDefault("val")) ?? "̂",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "bar":
                {
                    var e = XmlParser.Child(node, "e");
                    return new MathElement
                    {
                        Type = "bar",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>()
                    };
                }

            case "limLow":
                {
                    var e = XmlParser.Child(node, "e");
                    var lim = XmlParser.Child(node, "lim");
                    return new MathElement
                    {
                        Type = "limLow",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>(),
                        Argument = lim != null ? ParseOmmlChildren(lim) : new List<MathElement>()
                    };
                }

            case "limUpp":
                {
                    var e = XmlParser.Child(node, "e");
                    var lim = XmlParser.Child(node, "lim");
                    return new MathElement
                    {
                        Type = "limUpp",
                        Base = e != null ? ParseOmmlChildren(e) : new List<MathElement>(),
                        Argument = lim != null ? ParseOmmlChildren(lim) : new List<MathElement>()
                    };
                }

            case "m":
                {
                    // Matrix: <m:m><m:mr><m:e>...</m:e></m:mr></m:m>
                    List<List<MathElement>> rows = [];
                    foreach (var mr in XmlParser.Children(node, "mr"))
                    {
                        List<MathElement> row = [];
                        foreach (var e in XmlParser.Children(mr, "e"))
                        {
                            // Each cell can have multiple children, wrap in a container
                            var cellElements = ParseOmmlChildren(e);
                            if (cellElements.Count == 1)
                                row.Add(cellElements.At(0));
                            else
                                row.Add(new MathElement { Type = "text", Text = cellElements.Select((el) => el.Text ?? "").JoinText("") });
                        }

                        rows.Add(row);
                    }

                    return new MathElement
                    {
                        Type = "matrix",
                        Rows = rows
                    };
                }

            case "eqArr":
                {
                    List<List<MathElement>> rows = [];
                    foreach (var e in XmlParser.Children(node, "e"))
                    {
                        rows.Add(ParseOmmlChildren(e));
                    }

                    return new MathElement
                    {
                        Type = "eqArr",
                        Rows = rows
                    };
                }

            default:
                {
                    return null;
                }
        }
    }

    // ─── Cell images from richData (value metadata) ──────────────────────────────
    internal static void ParseCellImagesFromRichData(Dictionary<string, int> vmCells, Func<string, string> getText, Func<string, ZipReadEntry> getEntry, Worksheet ws)
    {
        // Parse metadata.xml to get value metadata → rich value index mapping
        var metaXml = getText("xl/metadata.xml");
        if (string.IsNullOrEmpty(metaXml))
            return;
        var metaRoot = XmlParser.ParseXml(metaXml);
        // valueMetadata → list of bk nodes, each with rc element
        var valueMeta = XmlParser.Child(metaRoot, "valueMetadata");
        if (valueMeta == null)
            return;
        var vmBks = XmlParser.Children(valueMeta, "bk");
        // futureMetadata → list of bk nodes with rvb i="N"
        var futureMeta = metaRoot.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "futureMetadata");
        List<XmlNode> fmBks = futureMeta != null ? XmlParser.Children(futureMeta, "bk") : [];
        // Parse rdrichvalue.xml
        var rvXml = getText("xl/richData/rdrichvalue.xml");
        if (string.IsNullOrEmpty(rvXml))
            return;
        var rvRoot = XmlParser.ParseXml(rvXml);
        var rvEntries = XmlParser.Children(rvRoot, "rv");
        // Parse richValueRel.xml rels
        var rvRelRelsXml = getText("xl/richData/_rels/richValueRel.xml.rels");
        if (string.IsNullOrEmpty(rvRelRelsXml))
            return;
        var rvRelRels = ParseRels(rvRelRelsXml);
        // Parse richValueRel.xml to get ordered rel rIds
        var rvRelXml = getText("xl/richData/richValueRel.xml");
        if (string.IsNullOrEmpty(rvRelXml))
            return;
        var rvRelRoot = XmlParser.ParseXml(rvRelXml);
        var relEntries = XmlParser.Children(rvRelRoot, "rel");
        // relEntries[i] has r:id → maps to image via rvRelRels
        foreach (var item2 in vmCells)
        {
            var (cellRef, vmIdx) = item2;
            // vm is 1-based
            var vmBk = vmBks.At(vmIdx - 1);
            if (vmBk == null)
                continue;
            // Get rc element → v = futureMetadata index
            var rc = vmBk.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "rc");
            if (rc == null)
                continue;
            var fmIdx = ParseInt(rc.Attrs.GetValueOrDefault("v") ?? "-1", 10);
            if (fmIdx < 0)
                continue;
            // futureMetadata bk → rvb i="N" (rich value index)
            var fmBk = fmBks.At(fmIdx);
            if (fmBk == null)
                continue;
            var rvb = FindDescendant(fmBk, "rvb");
            var rvIdx = ParseInt(rvb?.Attrs.GetValueOrDefault("i") ?? "-1", 10);
            if (rvIdx < 0)
                continue;
            // rv entry → first v = richValueRel index
            var rv = rvEntries.At(rvIdx);
            if (rv == null)
                continue;
            var vNodes = XmlParser.Children(rv, "v");
            var relIdx = ParseInt(vNodes.At(0)?.Text ?? "-1", 10);
            if (relIdx < 0)
                continue;
            // Resolve rel → image path
            var relEntry = relEntries.At(relIdx);
            if (relEntry == null)
                continue;
            var rId = relEntry.Attrs.GetValueOrDefault("r:id") ?? "";
            var imgRel = rvRelRels.GetValueOrDefault(rId);
            if (imgRel == null)
                continue;
            string imgPath = imgRel.Target.StartsWith("/") ? imgRel.Target.SliceRange(1) : $"xl/richData/{Str(imgRel.Target)}";
            var imgEntry = getEntry(imgPath);
            if (imgEntry == null)
                continue;
            var ext = imgPath.SplitParts(".").Pop() ?? "png";
            var format = ExtToFormat(ext);
            ws.AddCellImage(new CellImage { Data = imgEntry.Data, Format = format, Cell = cellRef });
        }
    }

    /* Recursively find a descendant node by local tag name */
    internal static XmlNode FindDescendant(XmlNode node, string tagName)
    {
        foreach (var c in node.Children)
        {
            if (XmlParser.LocalName(c.Tag) == tagName)
                return c;
            var found = FindDescendant(c, tagName);
            if (found != null)
                return found;
        }

        return null;
    }

    internal static string ResolvePath(string @base, string relative)
    {
        var parts = @base.ReplaceMatch(Rx("\\/$", ""), "").SplitParts("/");
        foreach (var seg in relative.SplitParts("/"))
        {
            if (seg == "..")
                parts.Pop();
            else if (seg != ".")
                parts.Add(seg);
        }

        return parts.JoinText("/");
    }
}

// ─── Main reader ──────────────────────────────────────────────────────────────
public record ReadResult
{
    public List<WorkbookSheet> Sheets { get; set; }
    public ParsedStyles Styles { get; set; }
    public string StylesXml { get; set; }
    public List<SharedStringEntry> SharedStrings { get; set; }
    public string SharedXml { get; set; }
    public string WorkbookXml { get; set; }
    public Dictionary<string, RelEntry> WorkbookRels { get; set; }
    public Dictionary<string, string> ContentTypes { get; set; }
    public string ContentTypesXml { get; set; }
    public CoreProperties Core { get; set; }
    public ExtendedProperties Extended { get; set; }
    public string ExtendedUnknownRaw { get; set; }
    public List<CustomProperty> Custom { get; set; }
    public bool HasCustomProps { get; set; }
    /* Named ranges parsed from workbook.xml <definedNames> */
    public List<NamedRange> NamedRanges { get; set; }
    /* Data connections parsed from xl/connections.xml */
    public List<Connection> Connections { get; set; }
    /* Original connections.xml for patching */
    public string ConnectionsXml { get; set; }
    /* Power Query formulas extracted from DataMashup in customXml */
    public List<PowerQuery> PowerQueries { get; set; }
    /* All files from the ZIP that we don't otherwise handle — preserved verbatim */
    public Dictionary<string, byte[]> UnknownParts { get; set; }
    /* All relationship files (we need them to route images/charts/etc) */
    public Dictionary<string, Dictionary<string, RelEntry>> AllRels { get; set; }
}

public static partial class WorkbookReader
{
    public static async Task<ReadResult> ReadWorkbook(byte[] data)
    {
        var zip = await ZipReader.ReadZip(data);
        ZipReadEntry get(string path)
        {
            // Try with and without leading slash
            return zip.GetValueOrDefault(path) ?? zip.GetValueOrDefault(path.ReplaceMatch(Rx("^\\/", ""), ""));
        }

        string getText(string path)
        {
            var e = get(path);
            return e != null ? ZipReader.EntryText(e) : null;
        }

        // Content types
        var ctXml = getText("[Content_Types].xml") ?? "<Types/>";
        var contentTypes = ParseContentTypes(ctXml);
        // Workbook rels
        var wbRelsXml = getText("xl/_rels/workbook.xml.rels") ?? "<Relationships/>";
        var workbookRels = ParseRels(wbRelsXml);
        // Workbook XML
        var wbXml = getText("xl/workbook.xml") ?? "<workbook/>";
        // Styles
        var stylesXml = getText("xl/styles.xml") ?? "<styleSheet/>";
        var styles = ParseStyles(stylesXml);
        // Shared strings
        var ssXml = getText("xl/sharedStrings.xml") ?? "<sst/>";
        List<SharedStringEntry> sharedStrings = ssXml != "<sst/>" ? ParseSharedStrings(ssXml) : [];
        // Properties
        var coreXml = getText("docProps/core.xml") ?? "";
        CoreProperties core = !string.IsNullOrEmpty(coreXml) ? Properties.ParseCoreXml(coreXml) : new CoreProperties();
        var appXml = getText("docProps/app.xml") ?? "";
        ExtendedProperties extended = new ExtendedProperties();
        var extendedUnknownRaw = "";
        if (!string.IsNullOrEmpty(appXml))
        {
            var r = Properties.ParseAppXml(appXml);
            extended = r.Props;
            extendedUnknownRaw = r.UnknownRaw;
        }

        var customXml = getText("docProps/custom.xml") ?? "";
        List<CustomProperty> custom = !string.IsNullOrEmpty(customXml) ? Properties.ParseCustomXml(customXml) : new List<CustomProperty>();
        // Parse sheet list from workbook.xml
        var wbRoot = XmlParser.ParseXml(wbXml);
        var sheetsNode = Find(wbRoot, "sheets");
        List<XmlNode> sheetNodes = sheetsNode != null ? XmlParser.Children(sheetsNode, "sheet") : [];
        // Parse named ranges from workbook.xml <definedNames>
        List<NamedRange> namedRanges = [];
        var definedNamesNode = Find(wbRoot, "definedNames");
        if (definedNamesNode != null)
        {
            foreach (var dn in XmlParser.Children(definedNamesNode, "definedName"))
            {
                var name = dn.Attrs.GetValueOrDefault("name") ?? "";
                var @ref = dn.Text ?? "";
                if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(@ref))
                    continue;
                NamedRange nr = new NamedRange
                {
                    Name = name,
                    Ref = @ref
                };
                if (dn.Attrs.GetValueOrDefault("localSheetId") != null)
                {
                    var idx = ParseInt(dn.Attrs.GetValueOrDefault("localSheetId"), 10);
                    var scopeSheet = sheetNodes.At(idx);
                    if (scopeSheet != null)
                        nr.Scope = scopeSheet.Attrs.GetValueOrDefault("name") ?? null;
                }

                if (!string.IsNullOrEmpty(dn.Attrs.GetValueOrDefault("comment")))
                    nr.Comment = dn.Attrs.GetValueOrDefault("comment");
                namedRanges.Add(nr);
            }
        }

        // All rels files
        var allRels = new Dictionary<string, Dictionary<string, RelEntry>>();
        foreach (var item4 in zip)
        {
            var (path, entry) = item4;
            if (path.Contains("_rels/"))
            {
                allRels[path] = ParseRels(ZipReader.EntryText(entry));
            }
        }

        // Parse each sheet
        List<WorkbookSheet> sheets = [];
        foreach (var sn in sheetNodes)
        {
            var rId = (sn.Attrs.GetValueOrDefault("r:id") ?? sn.Attrs.Values.ToList().Find((v) => v.StartsWith("rId"))) ?? "";
            var sheetId = sn.Attrs.GetValueOrDefault("sheetId") ?? "";
            var name = sn.Attrs.GetValueOrDefault("name") ?? $"Sheet{Str(sheetId)}";
            var rel = workbookRels.GetValueOrDefault(rId);
            if (rel == null)
                continue;
            // Target is relative to xl/
            string target = rel.Target.StartsWith("/") ? rel.Target.SliceRange(1) : $"xl/{Str(rel.Target)}";
            var sheetXml = getText(target) ?? "";
            if (string.IsNullOrEmpty(sheetXml))
                continue;
            var parts6 = ParseWorksheet(sheetXml, name, styles, sharedStrings);
            var ws = parts6.Ws;
            var originalXml = parts6.OriginalXml;
            var sheetUnknown = parts6.UnknownParts;
            var tableRIds = parts6.TableRIds;
            var legacyDrawingRId = parts6.LegacyDrawingRId;
            var ctrlPropRIds = parts6.CtrlPropRIds;
            var drawingRId = parts6.DrawingRId;
            var vmCells = parts6.VmCells;
            ws.SheetIndex = sheets.Count + 1;
            ws.RId = rId;
            // Resolve table references and parse table XML files
            List<string> tablePaths = [];
            List<string> tableXmls = [];
            if (tableRIds.Count != 0)
            {
                // Sheet rels file path: xl/worksheets/_rels/sheet<N>.xml.rels
                var sheetFileName = target.SplitParts("/").Pop() ?? "";
                var sheetDir = target.SubstringRange(0, target.LastIndexOf("/") + 1);
                var sheetRelsPath = $"{Str(sheetDir)}_rels/{Str(sheetFileName)}.rels";
                var sheetRels = allRels.GetValueOrDefault(sheetRelsPath);
                if (sheetRels != null)
                {
                    foreach (var tblRId in tableRIds)
                    {
                        var tblRel = sheetRels.GetValueOrDefault(tblRId);
                        if (tblRel == null)
                            continue;
                        // Resolve relative path (e.g. "../tables/table1.xml" relative to xl/worksheets/)
                        string tblTarget = tblRel.Target.StartsWith("/") ? tblRel.Target.SliceRange(1) : ResolvePath(sheetDir, tblRel.Target);
                        var tblXml = getText(tblTarget);
                        if (!string.IsNullOrEmpty(tblXml))
                        {
                            var table = ParseTableXml(tblXml, styles);
                            if (table != null)
                                ws.AddTable(table);
                            tablePaths.Add(tblTarget);
                            tableXmls.Add(tblXml);
                        }
                    }

                    ws.TableRIds = tableRIds;
                }
            }

            // ── Parse form controls from VML + ctrlProps ──────────────────────────
            if ((!string.IsNullOrEmpty(legacyDrawingRId)) && ctrlPropRIds.Count != 0)
            {
                var sheetFileName = target.SplitParts("/").Pop() ?? "";
                var sheetDir = target.SubstringRange(0, target.LastIndexOf("/") + 1);
                var sheetRelsPath = $"{Str(sheetDir)}_rels/{Str(sheetFileName)}.rels";
                var sheetRels = allRels.GetValueOrDefault(sheetRelsPath);
                if (sheetRels != null)
                {
                    // Find VML file via legacyDrawing rel
                    var vmlRel = sheetRels.GetValueOrDefault(legacyDrawingRId);
                    string vmlPath = vmlRel != null ? (vmlRel.Target.StartsWith("/") ? vmlRel.Target.SliceRange(1) : ResolvePath(sheetDir, vmlRel.Target)) : "";
                    string vmlXml = !string.IsNullOrEmpty(vmlPath) ? getText(vmlPath) : "";
                    // Parse VML shapes that are form controls (ObjectType != "Note")
                    List<VmlControlInfo> vmlControls = [];
                    if (!string.IsNullOrEmpty(vmlXml))
                    {
                        var vmlRoot = XmlParser.ParseXml(vmlXml);
                        foreach (var shape in vmlRoot.Children)
                        {
                            if (XmlParser.LocalName(shape.Tag) != "shape")
                                continue;
                            var cd = shape.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "ClientData");
                            if (cd == null)
                                continue;
                            var objType = cd.Attrs.GetValueOrDefault("ObjectType") ?? "";
                            if (objType == "Note" || string.IsNullOrEmpty(objType))
                                continue;
                            var idStr = (shape.Attrs.GetValueOrDefault("id") ?? "").ReplaceMatch(Rx("\\D", "g"), "");
                            var shapeId = ParseInt(idStr, 10) != 0 ? ParseInt(idStr, 10) : 0;
                            vmlControls.Add(new VmlControlInfo { ObjectType = objType, ShapeXml = XmlParser.NodeToXml(shape), ClientData = cd, ShapeId = shapeId });
                        }
                    }

                    // Parse ctrlProp files and build FormControl objects
                    for (int ci = 0; ci < ctrlPropRIds.Count; ci++)
                    {
                        var cpRel = sheetRels.GetValueOrDefault(ctrlPropRIds.At(ci));
                        if (cpRel == null)
                            continue;
                        string cpPath = cpRel.Target.StartsWith("/") ? cpRel.Target.SliceRange(1) : ResolvePath(sheetDir, cpRel.Target);
                        var cpXml = getText(cpPath) ?? "";
                        // Parse the ctrlProp XML to get objectType and properties
                        XmlNode cpRoot = !string.IsNullOrEmpty(cpXml) ? XmlParser.ParseXml(cpXml) : null;
                        var objType = cpRoot?.Attrs.GetValueOrDefault("objectType") ?? "";
                        var typeName = OBJ_TYPE_TO_CTRL.GetValueOrDefault(objType) ?? "button";
                        // Get anchor from VML ClientData if available
                        var vml = vmlControls.At(ci);
                        var anchor = ParseVmlAnchor(vml?.ClientData);
                        FormControl ctrl = new FormControl
                        {
                            Type = typeName,
                            From = anchor.From,
                            To = anchor.To,
                            CtrlPropXml = !string.IsNullOrEmpty(cpXml) ? cpXml : null,
                            VmlShapeXml = vml?.ShapeXml,
                            ShapeId = vml?.ShapeId
                        };
                        // Parse properties from ctrlProp
                        if (cpRoot != null)
                        {
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("fmlaLink")))
                                ctrl.LinkedCell = cpRoot.Attrs.GetValueOrDefault("fmlaLink");
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("fmlaRange")))
                                ctrl.InputRange = cpRoot.Attrs.GetValueOrDefault("fmlaRange");
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("checked")))
                                ctrl.Checked = CHECKED_REV.GetValueOrDefault(cpRoot.Attrs.GetValueOrDefault("checked")) ?? "unchecked";
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("dropLines")))
                                ctrl.DropLines = ParseInt(cpRoot.Attrs.GetValueOrDefault("dropLines"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("min")))
                                ctrl.Min = ParseInt(cpRoot.Attrs.GetValueOrDefault("min"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("max")))
                                ctrl.Max = ParseInt(cpRoot.Attrs.GetValueOrDefault("max"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("inc")))
                                ctrl.Inc = ParseInt(cpRoot.Attrs.GetValueOrDefault("inc"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("page")))
                                ctrl.Page = ParseInt(cpRoot.Attrs.GetValueOrDefault("page"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("val")))
                                ctrl.Val = ParseInt(cpRoot.Attrs.GetValueOrDefault("val"), 10);
                            if (!string.IsNullOrEmpty(cpRoot.Attrs.GetValueOrDefault("selType")))
                            {
                                Dictionary<string, string> selRev = new Dictionary<string, string>
                                {
                                    ["Single"] = "single",
                                    ["Multi"] = "multi",
                                    ["Extend"] = "extend"
                                };
                                ctrl.SelType = selRev.GetValueOrDefault(cpRoot.Attrs.GetValueOrDefault("selType")) ?? "single";
                            }

                            if (cpRoot.Attrs.GetValueOrDefault("noThreeD") == "1")
                                ctrl.NoThreeD = true;
                        }

                        // Get text and macro from VML ClientData
                        if (vml?.ClientData != null)
                        {
                            var macroNode = vml.ClientData.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "FmlaMacro");
                            if (macroNode != null)
                                ctrl.Macro = macroNode.Text ?? "";
                        }

                        ws.AddFormControl(ctrl);
                    }

                    ws.LegacyDrawingRId = legacyDrawingRId;
                    ws.CtrlPropRIds = ctrlPropRIds;
                }
            }

            // ── Parse images from drawing XML ────────────────────────────────────
            if (!string.IsNullOrEmpty(drawingRId))
            {
                var sheetFileName = target.SplitParts("/").Pop() ?? "";
                var sheetDir = target.SubstringRange(0, target.LastIndexOf("/") + 1);
                var sheetRelsPath = $"{Str(sheetDir)}_rels/{Str(sheetFileName)}.rels";
                var sheetRels = allRels.GetValueOrDefault(sheetRelsPath);
                if (sheetRels != null)
                {
                    var drawRel = sheetRels.GetValueOrDefault(drawingRId);
                    if (drawRel != null)
                    {
                        string drawPath = drawRel.Target.StartsWith("/") ? drawRel.Target.SliceRange(1) : ResolvePath(sheetDir, drawRel.Target);
                        var drawXml = getText(drawPath);
                        if (!string.IsNullOrEmpty(drawXml))
                        {
                            // Parse drawing rels for image references
                            var drawDir = drawPath.SubstringRange(0, drawPath.LastIndexOf("/") + 1);
                            var drawFileName = drawPath.SplitParts("/").Pop() ?? "";
                            var drawRelsPath = $"{Str(drawDir)}_rels/{Str(drawFileName)}.rels";
                            var drawRels = allRels.GetValueOrDefault(drawRelsPath);
                            ParseDrawingObjects(drawXml, drawRels, drawDir, get, ws);
                        }
                    }
                }
            }

            // ── Parse cell images from richData (vm references) ──────────────────
            if (vmCells.Count > 0)
            {
                ParseCellImagesFromRichData(vmCells, getText, get, ws);
            }

            sheets.Add(new WorkbookSheet { Ws = ws, SheetId = sheetId, RId = rId, OriginalXml = originalXml, UnknownParts = sheetUnknown, TablePaths = tablePaths, TableXmls = tableXmls });
        }

        // ── Parse connections.xml ──────────────────────────────────────────────────
        var connectionsXml = getText("xl/connections.xml") ?? "";
        List<Connection> connections = [];
        if (!string.IsNullOrEmpty(connectionsXml))
        {
            var connRoot = XmlParser.ParseXml(connectionsXml);
            foreach (var cn in XmlParser.Children(connRoot, "connection"))
            {
                var id = ParseInt(cn.Attrs.GetValueOrDefault("id") ?? "0", 10);
                var name = cn.Attrs.GetValueOrDefault("name") ?? "";
                var typeNum = ParseInt(cn.Attrs.GetValueOrDefault("type") ?? "0", 10);
                var type = ConnTypeFromNum(typeNum);
                if (string.IsNullOrEmpty(name) || string.IsNullOrEmpty(type))
                    continue;
                Connection conn = new Connection
                {
                    Id = id,
                    Name = name,
                    Type = type
                };
                if (!string.IsNullOrEmpty(cn.Attrs.GetValueOrDefault("description")))
                    conn.Description = cn.Attrs.GetValueOrDefault("description");
                if (cn.Attrs.GetValueOrDefault("refreshOnLoad") == "1")
                    conn.RefreshOnLoad = true;
                if (cn.Attrs.GetValueOrDefault("background") == "1")
                    conn.Background = true;
                if (cn.Attrs.GetValueOrDefault("saveData") == "1")
                    conn.SaveData = true;
                if (cn.Attrs.GetValueOrDefault("keepAlive") == "1")
                    conn.KeepAlive = true;
                if (!string.IsNullOrEmpty(cn.Attrs.GetValueOrDefault("interval")))
                    conn.Interval = ParseInt(cn.Attrs.GetValueOrDefault("interval"), 10);
                var dbPr = XmlParser.Child(cn, "dbPr");
                if (dbPr != null)
                {
                    if (!string.IsNullOrEmpty(dbPr.Attrs.GetValueOrDefault("connection")))
                        conn.ConnectionString = dbPr.Attrs.GetValueOrDefault("connection");
                    if (!string.IsNullOrEmpty(dbPr.Attrs.GetValueOrDefault("command")))
                        conn.Command = dbPr.Attrs.GetValueOrDefault("command");
                    if (!string.IsNullOrEmpty(dbPr.Attrs.GetValueOrDefault("commandType")))
                        conn.CommandType = CmdTypeFromNum(ParseInt(dbPr.Attrs.GetValueOrDefault("commandType"), 10));
                }

                // Preserve raw XML for lossless round-trip
                conn.RawXml = XmlParser.NodeToXml(cn);
                connections.Add(conn);
            }
        }

        // ── Extract Power Query M formulas from DataMashup ────────────────────────
        List<PowerQuery> powerQueries = [];
        foreach (var item7 in zip)
        {
            var (path, entry) = item7;
            if (!path.StartsWith("customXml/item") || path.Contains("Props") || path.Contains("_rels"))
                continue;
            try
            {
                var pqs = await ParseDataMashup(entry.Data);
                if (pqs.Count != 0)
                {
                    powerQueries.AddRange(pqs.ToArray());
                    break;
                }
            }
            catch
            {
            }
        }

        // Collect truly unknown parts (not sheets, styles, strings, rels, content-types, props)
        var handledPrefixes = new HashSet<string>(new List<string> { "xl/workbook.xml", "xl/styles.xml", "xl/sharedStrings.xml", "xl/worksheets/", "docProps/", "[Content_Types].xml", "_rels/", "xl/_rels/", "xl/connections.xml" });
        var unknownParts = new Dictionary<string, byte[]>();
        foreach (var item9 in zip)
        {
            var (path, entry) = item9;
            if (path.EndsWith("_rels/") || path == "[Content_Types].xml")
                continue;
            var isHandled = ((List<string>)[.. handledPrefixes]).Any((p) => path.StartsWith(p));
            if (!isHandled)
            {
                unknownParts[path] = entry.Data;
            }
        }

        // Restore print areas from named ranges into worksheets
        List<NamedRange> nonPrintAreaRanges = [];
        foreach (var nr in namedRanges)
        {
            if (nr.Name == "_xlnm.Print_Area" && (!string.IsNullOrEmpty(nr.Scope)))
            {
                var ws = sheets.Find((s) => s.Ws.Name == nr.Scope);
                if (ws != null)
                    ws.Ws.PrintArea = nr.Ref;
            }
            else
            {
                nonPrintAreaRanges.Add(nr);
            }
        }

        return new ReadResult
        {
            Sheets = sheets,
            Styles = styles,
            StylesXml = stylesXml,
            SharedStrings = sharedStrings,
            SharedXml = ssXml,
            WorkbookXml = wbXml,
            WorkbookRels = workbookRels,
            ContentTypes = contentTypes,
            ContentTypesXml = ctXml,
            Core = core,
            Extended = extended,
            ExtendedUnknownRaw = extendedUnknownRaw,
            Custom = custom,
            HasCustomProps = custom.Count > 0,
            NamedRanges = nonPrintAreaRanges,
            Connections = connections,
            ConnectionsXml = connectionsXml,
            PowerQueries = powerQueries,
            UnknownParts = unknownParts,
            AllRels = allRels
        };
    }

    // ─── VML anchor parser ────────────────────────────────────────────────────────
    internal static ParseVmlAnchorResult ParseVmlAnchor(XmlNode clientData = null)
    {
        var defaultAnchor = new ParseVmlAnchorResult
        {
            From = new FormControlAnchor
            {
                Col = 0,
                Row = 0
            },
            To = new FormControlAnchor
            {
                Col = 2,
                Row = 2
            }
        };
        if (clientData == null)
            return defaultAnchor;
        var anchorNode = clientData.Children.Find((c) => c != null && XmlParser.LocalName(c.Tag) == "Anchor");
        if (anchorNode == null)
            return defaultAnchor;
        var text = anchorNode.Text ?? "";
        var parts = text.SplitParts(",").Select((s) => ParseInt(s.Trim(), 10)).ToList();
        if (parts.Count < 8 || parts.Any(x => double.IsNaN(x)))
            return defaultAnchor;
        return new ParseVmlAnchorResult
        {
            From = new FormControlAnchor
            {
                Col = parts.At(0),
                ColOff = parts.At(1),
                Row = parts.At(2),
                RowOff = parts.At(3)
            },
            To = new FormControlAnchor
            {
                Col = parts.At(4),
                ColOff = parts.At(5),
                Row = parts.At(6),
                RowOff = parts.At(7)
            }
        };
    }

    // ── Connection/command type mappings ──────────────────────────────────────────
    internal static Dictionary<int, string> CONN_TYPE_MAP = new Dictionary<int, string>
    {
        [1] = "odbc",
        [2] = "dao",
        [3] = "file",
        [4] = "web",
        [5] = "oledb",
        [6] = "text",
        [7] = "dsp"
    };
    internal static Dictionary<string, int> CONN_TYPE_REV = CONN_TYPE_MAP.ToDictionary(x => x.Value, x => x.Key);
    internal static string ConnTypeFromNum(int n)
    {
        return CONN_TYPE_MAP.GetValueOrDefault(n);
    }

    public static int ConnTypeToNum(string t)
    {
        return CONN_TYPE_REV.GetValueOrDefault(t);
    }

    internal static Dictionary<int, string> CMD_TYPE_MAP = new Dictionary<int, string>
    {
        [1] = "sql",
        [2] = "table",
        [3] = "default",
        [4] = "web",
        [5] = "oledb"
    };
    internal static Dictionary<string, int> CMD_TYPE_REV = CMD_TYPE_MAP.ToDictionary(x => x.Value, x => x.Key);
    internal static string CmdTypeFromNum(int n)
    {
        return CMD_TYPE_MAP.GetValueOrDefault(n);
    }

    public static int CmdTypeToNum(string t)
    {
        return CMD_TYPE_REV.GetValueOrDefault(t);
    }

    // ── DataMashup parser (Power Query M formulas) ────────────────────────────────
    /*
     * Parse a DataMashup binary blob from customXml to extract Power Query M formulas.
     *
     * DataMashup binary format:
     *   [0..3]  version (uint32 LE)
     *   [4..7]  package length (uint32 LE)
     *   [8..8+len) embedded OPC (ZIP) package containing M formula files
     *   [8+len..) permissions blob
     *
     * Inside the embedded ZIP, formulas are at paths like:
     *   Formulas/Section1.m/Item/Formula/Section1.m
     */
    internal static async Task<List<PowerQuery>> ParseDataMashup(byte[] data)
    {
        if (data.Length < 12)
            return [];
        // Check for DataMashup: version 0, then a uint32 length, then PK signature
        var version = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(0));
        if (version != 0)
            return [];
        var pkgLen = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(4));
        if (pkgLen < 4 || 8 + pkgLen > data.Length)
            return [];
        var pkgBytes = data.SliceRange(8, 8 + pkgLen);
        // Verify PK signature
        if (pkgBytes[0] != 80 || pkgBytes[1] != 75)
            return [];
        var innerZip = await ZipReader.ReadZip(pkgBytes);
        List<PowerQuery> queries = [];
        foreach (var item15 in innerZip)
        {
            var (path, entry) = item15;
            // Formula files: Formulas/Section1.m/Item/Formula/Section1.m
            // The path contains "Formula" and ends with .m
            if (!path.Contains("/Formula/") || !path.EndsWith(".m"))
                continue;
            var formula = ZipReader.EntryText(entry);
            if (string.IsNullOrEmpty(formula))
                continue;
            // Extract query name from the formula: shared <Name> = ...
            // Or from the path: Formulas/<Name>/Item/Formula/<Name>.m
            var pathMatch = path.MatchGroups(Rx("Formulas\\/([^/]+)\\/", ""));
            string nameFromPath = pathMatch != null ? pathMatch.At(1) : null;
            // Parse "shared" queries from section files — each "shared <Name> = <expr>;" line
            var sharedRe = Rx("shared\\s+(?:#\"([^\"]+)\"|(\\w+))\\s*=", "g");
            var foundNames = new HashSet<string>();
            foreach (var m in sharedRe.MatchRows(formula))
            {
                var qName = m.At(1) ?? m.At(2);
                foundNames.Add(qName);
            }

            if (foundNames.Count > 0)
            {
                // Parse individual query expressions from the section
                var sectionRe = Rx("shared\\s+(?:#\"([^\"]+)\"|(\\w+))\\s*=\\s*([\\s\\S]*?)(?=,\\s*shared\\s|\\]\\s*$)", "g");
                foreach (var sm in sectionRe.MatchRows(formula))
                {
                    var qName = sm.At(1) ?? sm.At(2);
                    var qFormula = sm.At(3).ReplaceMatch(Rx(",\\s*$", ""), "").Trim();
                    queries.Add(new PowerQuery { Name = qName, Formula = qFormula });
                }

                // If regex didn't capture individual formulas, store the whole section
                if (queries.Count == 0)
                {
                    queries.Add(new PowerQuery { Name = nameFromPath ?? "Section1", Formula = formula });
                }
            }
            else if (!string.IsNullOrEmpty(nameFromPath))
            {
                // Simple formula file
                queries.Add(new PowerQuery { Name = nameFromPath, Formula = formula });
            }
        }

        return queries;
    }
}



public record DrawingAnchor
{
    public ChartPosition From { get; set; }
    public double? Width { get; set; }
    public double? Height { get; set; }
}

public record WorkbookSheet
{
    public Worksheet Ws { get; set; }
    public string SheetId { get; set; }
    public string RId { get; set; }
    public string OriginalXml { get; set; }
    public List<string> UnknownParts { get; set; }
    public List<string> TablePaths { get; set; }
    public List<string> TableXmls { get; set; }
}

public record VmlControlInfo
{
    public string ObjectType { get; set; }
    public string ShapeXml { get; set; }
    public XmlNode ClientData { get; set; }
    public int ShapeId { get; set; }
}

public record ParseVmlAnchorResult
{
    public FormControlAnchor From { get; set; }
    public FormControlAnchor To { get; set; }
}
