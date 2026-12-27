// Corresponds to src/features/HtmlModule.ts
using static ExcelForge.Conversions;
using static ExcelForge.HtmlModule;

namespace ExcelForge;

public record HtmlExportOptions
{
    /* Convenience preset. `interactive` enables table styles, filters, sticky headers, and empty-tail trimming. */
    public string Mode { get; set; }
    /* Include inline CSS styles (default true) */
    public bool? IncludeStyles { get; set; }
    /* Full HTML document or just the <table> (default true) */
    public bool? FullDocument { get; set; }
    /* Document/page title */
    public string Title { get; set; }
    /* CSS class prefix */
    public string ClassPrefix { get; set; }
    /* Include conditional formatting visualization */
    public bool? IncludeConditionalFormatting { get; set; }
    /* Render built-in Excel table styles, including banded rows */
    public bool? IncludeTableStyles { get; set; }
    /* Render interactive Excel-style AutoFilter controls */
    public bool? IncludeAutoFilters { get; set; }
    /* Explicit filter ranges (for example `A1:D200`). Overrides detected worksheet/table ranges. */
    public List<string> FilterRanges { get; set; }
    /* Keep filter/header rows visible while scrolling */
    public bool? StickyHeaders { get; set; }
    /* Remove trailing rows that contain formatting but no values (useful for pre-sized Excel tables) */
    public bool? TrimEmptyRows { get; set; }
    /* Remove trailing columns that contain formatting but no values */
    public bool? TrimEmptyColumns { get; set; }
    /* Include chart placeholders */
    public bool? IncludeCharts { get; set; }
    /* Include sparkline visualization (as inline SVG) */
    public bool? IncludeSparklines { get; set; }
    /* Include column widths from worksheet */
    public bool? IncludeColumnWidths { get; set; }
    /* Skip hidden rows/columns */
    public bool? SkipHidden { get; set; }
    /* Only export the print area */
    public bool? PrintAreaOnly { get; set; }
    /* Sheet name for multi-sheet context */
    public string SheetName { get; set; }
    /* Evaluate formulas before export so calculated cells have values (default false) */
    public bool? EvaluateFormulas { get; set; }
}

public record WorkbookHtmlExportOptions : HtmlExportOptions
{
    /* Export all sheets (default) or specific sheets by name */
    public List<string> Sheets { get; set; }
    /* Include sheet navigation tabs */
    public bool? IncludeTabs { get; set; }
}

public static partial class HtmlModule
{
    /* ─── Theme color defaults (Office standard) ──────────────────────────────── */
    internal static List<string> THEME_COLORS = new List<string>
    {
        "#000000",
        "#FFFFFF",
        "#44546A",
        "#E7E6E6",
        "#4472C4",
        "#ED7D31",
        "#A5A5A5",
        "#FFC000",
        "#5B9BD5",
        "#70AD47"
    };
    internal static string ColorToCSS(string c)
    {
        if (string.IsNullOrEmpty(c))
            return "";
        if (c.StartsWith("#"))
            return c;
        if (c.StartsWith("theme:"))
        {
            var match = c.MatchGroups(Rx("^theme:(\\d+)(?::tint:([-+]?\\d*\\.?\\d+))?$", ""));
            int idx = match != null ? ParseInt(match.At(1), 10) : 0;
            var @base = THEME_COLORS.At(idx) ?? "#000000";
            double tint = !string.IsNullOrEmpty(match?.At(2)) ? ParseFloat(match.At(2)) : 0;
            if (!IsNonzero(tint))
                return @base;
            var parts1 = ParseColor(@base);
            var r = parts1.At(0);
            var g = parts1.At(1);
            var b = parts1.At(2);
            int adjust(double value)
            {
                return Round(tint > 0 ? value + (255 - value) * tint : value * (1 + tint));
            }

            return $"#{new List<int> { adjust(r), adjust(g), adjust(b) }.Select((v) => Round(v).ToString("x2")).JoinText("")}";
        }

        if (c.Length == 8 && !c.StartsWith("#"))
            return "#" + c.SliceRange(2);
        return "#" + c;
    }

    internal static List<int> ParseColor(string c)
    {
        var hex = c.ReplaceMatch("#", "");
        return new List<int>
        {
            ParseInt(hex.SliceRange(0, 2), 16),
            ParseInt(hex.SliceRange(2, 4), 16),
            ParseInt(hex.SliceRange(4, 6), 16)
        };
    }

    internal static string InterpolateColor(string c1, string c2, double t)
    {
        var parts2 = ParseColor(!string.IsNullOrEmpty(ColorToCSS(c1)) ? ColorToCSS(c1) : "#FFFFFF");
        var r1 = parts2.At(0);
        var g1 = parts2.At(1);
        var b1 = parts2.At(2);
        var parts3 = ParseColor(!string.IsNullOrEmpty(ColorToCSS(c2)) ? ColorToCSS(c2) : "#000000");
        var r2 = parts3.At(0);
        var g2 = parts3.At(1);
        var b2 = parts3.At(2);
        var r = Round(r1 + (r2 - r1) * t);
        var g = Round(g1 + (g2 - g1) * t);
        var b = Round(b1 + (b2 - b1) * t);
        return $"#{Radix(r, 16).PadLeft(2, "0"[0])}{Radix(g, 16).PadLeft(2, "0"[0])}{Radix(b, 16).PadLeft(2, "0"[0])}";
    }

    /* ─── CSS builders ─────────────────────────────────────────────────────────── */
    internal static string FontToCSS(Font f)
    {
        List<string> parts = [];
        if (f.Bold == true)
            parts.Add("font-weight:bold");
        if (f.Italic == true)
            parts.Add("font-style:italic");
        List<string> decs = [];
        if ((!string.IsNullOrEmpty(f.Underline)) && f.Underline != "none")
            decs.Add("underline");
        if (f.Strike == true)
            decs.Add("line-through");
        if (decs.Count != 0)
            parts.Add($"text-decoration:{decs.JoinText(" ")}");
        if (IsNonzero(f.Size))
            parts.Add($"font-size:{Str(f.Size)}pt");
        if (!string.IsNullOrEmpty(f.Color))
            parts.Add($"color:{ColorToCSS(f.Color)}");
        if (!string.IsNullOrEmpty(f.Name))
            parts.Add($"font-family:'{Str(f.Name)}',sans-serif");
        if (f.VertAlign == "superscript")
            parts.Add("vertical-align:super;font-size:smaller");
        else if (f.VertAlign == "subscript")
            parts.Add("vertical-align:sub;font-size:smaller");
        return parts.JoinText(";");
    }

    internal static string FillToCSS(Fill fill)
    {
        if (fill.Type == "pattern")
        {
            var pf = (PatternFill)fill;
            // Differential formats frequently omit patternType and store their color
            // in bgColor. Excel still treats those fills as solid conditional formats.
            var color = pf.FgColor ?? pf.BgColor;
            if ((!string.IsNullOrEmpty(color)) && pf.Pattern != "none")
                return $"background-color:{ColorToCSS(color)}";
        }

        if (fill.Type == "gradient")
        {
            var gf = (GradientFill)fill;
            if (gf.Stops != null && gf.Stops.Count >= 2)
            {
                var stops = gf.Stops.Select((s) => $"{ColorToCSS(s.Color)} {Str(Round(s.Position * 100))}%").JoinText(",");
                var deg = gf.Degree ?? 0;
                return $"background:linear-gradient({Str(deg)}deg,{Str(stops)})";
            }
        }

        return "";
    }

    internal static string BorderSideCSS(BorderSide side)
    {
        if (side == null || string.IsNullOrEmpty(side.Style))
            return "";
        Dictionary<string, string> widthMap = new Dictionary<string, string>
        {
            ["thin"] = "1px",
            ["medium"] = "2px",
            ["thick"] = "3px",
            ["dashed"] = "1px",
            ["dotted"] = "1px",
            ["double"] = "3px",
            ["hair"] = "1px",
            ["mediumDashed"] = "2px",
            ["dashDot"] = "1px",
            ["mediumDashDot"] = "2px",
            ["dashDotDot"] = "1px",
            ["mediumDashDotDot"] = "2px",
            ["slantDashDot"] = "2px"
        };
        Dictionary<string, string> styleMap = new Dictionary<string, string>
        {
            ["thin"] = "solid",
            ["medium"] = "solid",
            ["thick"] = "solid",
            ["dashed"] = "dashed",
            ["dotted"] = "dotted",
            ["double"] = "double",
            ["hair"] = "solid",
            ["mediumDashed"] = "dashed",
            ["dashDot"] = "dashed",
            ["mediumDashDot"] = "dashed",
            ["dashDotDot"] = "dotted",
            ["mediumDashDotDot"] = "dotted",
            ["slantDashDot"] = "dashed"
        };
        var w = widthMap.GetValueOrDefault(side.Style) ?? "1px";
        var s = styleMap.GetValueOrDefault(side.Style) ?? "solid";
        string c = !string.IsNullOrEmpty(side.Color) ? ColorToCSS(side.Color) : "#000";
        return $"{Str(w)} {Str(s)} {Str(c)}";
    }

    internal static string AlignmentCSS(Alignment a)
    {
        List<string> parts = [];
        if (!string.IsNullOrEmpty(a.Horizontal))
        {
            Dictionary<string, string> hMap = new Dictionary<string, string>
            {
                ["left"] = "left",
                ["center"] = "center",
                ["right"] = "right",
                ["fill"] = "justify",
                ["justify"] = "justify",
                ["distributed"] = "justify"
            };
            parts.Add($"text-align:{Str(hMap.GetValueOrDefault(a.Horizontal) ?? a.Horizontal)}");
        }

        if (!string.IsNullOrEmpty(a.Vertical))
        {
            Dictionary<string, string> vMap = new Dictionary<string, string>
            {
                ["top"] = "top",
                ["center"] = "middle",
                ["bottom"] = "bottom",
                ["distributed"] = "middle"
            };
            parts.Add($"vertical-align:{Str(vMap.GetValueOrDefault(a.Vertical) ?? "bottom")}");
        }

        if (a.WrapText == true)
            parts.Add("white-space:normal;word-wrap:break-word");
        if ((a.Indent ?? 0) != 0)
            parts.Add($"padding-left:{Str(a.Indent * 8)}px");
        return parts.JoinText(";");
    }

    internal static string RotatedCellContentHtml(string value, Alignment alignment)
    {
        var rotation = alignment?.TextRotation;
        if (string.IsNullOrEmpty(value) || !IsNonzero(rotation))
            return value;
        string whiteSpace = alignment?.WrapText == true ? "white-space:normal;word-wrap:break-word" : "white-space:nowrap";
        // Rotating the <td> also rotates its background and its table layout box.
        // Keep all cell styling on the cell and rotate only an inline content layer.
        // writing-mode participates in layout, so a 90-degree label also gives an
        // auto-height row enough height for the text instead of overflowing it.
        if (rotation == 90)
        {
            return $"<span class=\"xl-cell-content xl-text-rotation-90\" style=\"display:inline-block;vertical-align:middle;writing-mode:vertical-rl;text-orientation:mixed;transform:rotate(180deg);{Str(whiteSpace)}\">{Str(value)}</span>";
        }

        if (rotation == 255)
        {
            return $"<span class=\"xl-cell-content xl-text-rotation-stacked\" style=\"display:inline-block;vertical-align:middle;writing-mode:vertical-rl;text-orientation:upright;{Str(whiteSpace)}\">{Str(value)}</span>";
        }

        return $"<span class=\"xl-cell-content xl-text-rotation\" style=\"display:inline-block;vertical-align:middle;transform:rotate(-{Str(rotation)}deg);transform-origin:center;{Str(whiteSpace)}\">{Str(value)}</span>";
    }

    internal static double PointsToCssPixels(double points)
    {
        return Round(points * (96 / (double)72) * 100) / (double)100;
    }

    internal static string StyleToCSS(CellStyle s)
    {
        List<string> parts = [];
        if (s.Font != null)
            parts.Add(FontToCSS(s.Font));
        if (s.Fill != null)
            parts.Add(FillToCSS(s.Fill));
        if (s.Alignment != null)
            parts.Add(AlignmentCSS(s.Alignment));
        if (s.Border != null)
        {
            if (s.Border.Top != null)
                parts.Add($"border-top:{BorderSideCSS(s.Border.Top)}");
            if (s.Border.Bottom != null)
                parts.Add($"border-bottom:{BorderSideCSS(s.Border.Bottom)}");
            if (s.Border.Left != null)
                parts.Add($"border-left:{BorderSideCSS(s.Border.Left)}");
            if (s.Border.Right != null)
                parts.Add($"border-right:{BorderSideCSS(s.Border.Right)}");
        }

        return parts.Where(part => !string.IsNullOrEmpty(part)).JoinText(";");
    }

    /* ─── Number formatting ────────────────────────────────────────────────────── */
    internal static string FormatNumber(CellValue value, string fmt)
    {
        if (value == null)
            return "";
        if (string.IsNullOrEmpty(fmt) || fmt == "General")
            return Str(value);
        // Shared-string dates/times must stay strings. parseFloat("00:07:01") used
        // to turn valid time text into 0 and then accidentally format it as money.
        if (value is not CellValue.Number(var num) || !double.IsFinite(num))
            return Str(value);
        var cleanFmt = fmt.ReplaceMatch(Rx("\\[\\$-[^\\]]+\\]", "g"), "").ReplaceMatch(Rx("\\\\(.)", "g"), "$1").ReplaceMatch(Rx("\"([^\"]*)\"", "g"), "$1");
        // Date/time patterns must be detected before currency: locale markers such
        // as [$-F400] contain a dollar sign but are not currency formats.
        if (Rx("[ymdhis]", "i").IsMatch(cleanFmt) && Rx("[dmyhs]", "i").IsMatch(cleanFmt))
            return FormatDate(num, fmt);
        // Percentage
        if (cleanFmt.Contains("%"))
        {
            var decimals = (cleanFmt.MatchGroups(Rx("0\\.(0+)%", "")) ?? []).At(1)?.Length ?? 0;
            return ToFixed(num * 100, decimals) + "%";
        }

        // Currency / Accounting
        var currMatch = cleanFmt.MatchGroups(Rx("[$€£¥]|CHF", ""));
        if (currMatch != null)
        {
            var sym = currMatch.At(0).ReplaceMatch(Rx("\"", "g"), "");
            var decimals = (cleanFmt.MatchGroups(Rx("\\.(0+)", "")) ?? []).At(1)?.Length ?? 2;
            var formatted = ToFixed(Math.Abs(num), decimals).ReplaceMatch(Rx("\\B(?=(\\d{3})+(?!\\d))", "g"), ",");
            if (cleanFmt.IndexOf(currMatch.At(0)) < cleanFmt.IndexOf("0"))
            {
                return Str(num < 0 ? "-" : "") + sym + formatted;
            }

            return Str(num < 0 ? "-" : "") + formatted + " " + sym;
        }

        // Thousands separator
        if (cleanFmt.Contains("#,##0") || cleanFmt.Contains("#,###"))
        {
            var decimals = (cleanFmt.MatchGroups(Rx("\\.(0+)", "")) ?? []).At(1)?.Length ?? 0;
            return ToFixed(num, decimals).ReplaceMatch(Rx("\\B(?=(\\d{3})+(?!\\d))", "g"), ",");
        }

        // Fixed decimals
        var fixedMatch = cleanFmt.MatchGroups(Rx("^0\\.(0+)$", ""));
        if (fixedMatch != null)
            return ToFixed(num, fixedMatch.At(1).Length);
        // Fraction
        if (cleanFmt.Contains("?/?") || cleanFmt.Contains("??/??"))
            return FormatFraction(num);
        // Scientific
        if (Rx("0\\.0+E\\+0+", "i").IsMatch(fmt))
        {
            var decimals = (fmt.MatchGroups(Rx("0\\.(0+)", "")) ?? []).At(1)?.Length ?? 2;
            return ToExponential(num, decimals).ToUpperInvariant();
        }

        return Str(value);
    }

    internal static string FormatDate(double serial, string fmt)
    {
        var epoch = UtcMilliseconds(1899, 11, 30);
        var d = MakeDate(epoch + serial * 86400000);
        var Y = d.ToUniversalTime().Year;
        var M = d.ToUniversalTime().Month - 1 + 1;
        var D = d.ToUniversalTime().Day;
        var h = d.ToUniversalTime().Hour;
        var minute = d.ToUniversalTime().Minute;
        var second = d.ToUniversalTime().Second;
        var hasAmPm = Rx("AM\\/PM", "i").IsMatch(fmt);
        string amPm = h >= 12 ? "PM" : "AM";
        if (hasAmPm)
            h = h % 12 != 0 ? h % 12 : 12;
        var cleaned = fmt.ReplaceMatch(Rx("\\[\\$-[^\\]]+\\]", "g"), "").ReplaceMatch(Rx("\\\\(.)", "g"), "$1").ReplaceMatch(Rx("\"([^\"]*)\"", "g"), "$1");
        return cleaned.ReplaceMatch(Rx("AM\\/PM|yyyy|mmmm|mmm|yy|mm|dd|hh|ss|m|d|h|s", "gi"), (string token, int offset) =>
        {
            var lower = token.ToLowerInvariant();
            if (lower == "am/pm")
                return amPm;
            if (lower == "yyyy")
                return Str(Y);
            if (lower == "yy")
                return Str(Y).SliceRange(-2);
            if (lower == "mmmm")
                return d.ToUniversalTime().ToString("MMMM", Invariant);
            if (lower == "mmm")
                return d.ToUniversalTime().ToString("MMM", Invariant);
            if (lower == "dd")
                return Str(D).PadLeft(2, "0"[0]);
            if (lower == "d")
                return Str(D);
            if (lower == "hh")
                return Str(h).PadLeft(2, "0"[0]);
            if (lower == "h")
                return Str(h);
            if (lower == "ss")
                return Str(second).PadLeft(2, "0"[0]);
            if (lower == "s")
                return Str(second);
            var before = cleaned.SliceRange(0, offset);
            var after = cleaned.SliceRange(offset + token.Length);
            var isMinute = Rx("h[^a-z]*$", "i").IsMatch(before) || Rx("^[^a-z]*s", "i").IsMatch(after) || !Rx("[yd]", "i").IsMatch(cleaned) && Rx("[hs]", "i").IsMatch(cleaned);
            double value = isMinute ? minute : M;
            return lower == "mm" ? Str(value).PadLeft(2, "0"[0]) : Str(value);
        });
    }

    internal static string FormatFraction(double num)
    {
        var whole = (int)Math.Floor((double)Math.Abs(num));
        var frac = Math.Abs(num) - whole;
        if (frac < 0.0001)
            return Str(num < 0 ? -whole : whole);
        var bestN = 0;
        var bestD = 1;
        double bestErr = 1;
        for (int d = 1; d <= 100; d++)
        {
            var n = Round(frac * d);
            var err = Math.Abs(frac - n / (double)d);
            if (err < bestErr)
            {
                bestN = n;
                bestD = d;
                bestErr = err;
            }

            if (err < 0.0001)
                break;
        }

        string sign = num < 0 ? "-" : "";
        return whole > 0 ? $"{Str(sign)}{Str(whole)} {Str(bestN)}/{Str(bestD)}" : $"{Str(sign)}{Str(bestN)}/{Str(bestD)}";
    }
}

/* ─── Conditional formatting helpers ───────────────────────────────────────── */
public record HtmlRange
{
    public int StartRow { get; set; }
    public int StartCol { get; set; }
    public int EndRow { get; set; }
    public int EndCol { get; set; }
}

public static partial class HtmlModule
{
    internal static HtmlRange ParseHtmlRange(string @ref)
    {
        var local = (@ref.Contains("!") ? @ref.SliceRange(@ref.LastIndexOf("!") + 1) : @ref).ReplaceMatch(Rx("\\$", "g"), "").ReplaceMatch(Rx("^'|'$", "g"), "");
        var m = local.MatchGroups(Rx("^([A-Z]+)(\\d+)(?::([A-Z]+)(\\d+))?$", "i"));
        if (m == null)
            return null;
        return new HtmlRange
        {
            StartCol = ColLetterToIdx(m.At(1).ToUpperInvariant()),
            StartRow = ParseInt(m.At(2), 10),
            EndCol = ColLetterToIdx((m.At(3) ?? m.At(1)).ToUpperInvariant()),
            EndRow = ParseInt(m.At(4) ?? m.At(2), 10)
        };
    }

    internal static List<HtmlRange> RangesForSqref(string sqref)
    {
        return sqref.SplitParts(Rx("\\s+", "")).Select(ParseHtmlRange).Where((r) => r != null).ToList();
    }

    internal static bool RangeContains(HtmlRange range, int row, int col)
    {
        return row >= range.StartRow && row <= range.EndRow && col >= range.StartCol && col <= range.EndCol;
    }

    internal static bool CompareValues(CellValue left, string @operator, CellValue right, CellValue right2 = null)
    {
        int a = left is CellValue.Number(var l) && right is CellValue.Number(var r)
            ? l.CompareTo(r) : string.CompareOrdinal(Str(left ?? ""), Str(right ?? ""));
        const int b = 0;
        int comparison2 = left is CellValue.Number(var x) && right is CellValue.Number && right2 is CellValue.Number(var upper)
            ? x.CompareTo(upper) : string.CompareOrdinal(Str(left ?? ""), Str(right2 ?? ""));
        switch (@operator)
        {
            case "notEqual":
            case "<>":
                {
                    return a != b;
                }

            case "greaterThan":
            case ">":
                {
                    return a > b;
                }

            case "greaterThanOrEqual":
            case ">=":
                {
                    return a >= b;
                }

            case "lessThan":
            case "<":
                {
                    return a < b;
                }

            case "lessThanOrEqual":
            case "<=":
                {
                    return a <= b;
                }

            case "between":
                {
                    return a >= b && comparison2 <= 0;
                }

            case "notBetween":
                {
                    return !(a >= b && comparison2 <= 0);
                }

            case "equal":
            case "=":
            default:
                {
                    return a == b;
                }
        }
    }

    internal static List<string> SplitFormulaArgs(string input)
    {
        List<string> args = [];
        var start = 0;
        var depth = 0;
        var quoted = false;
        for (int i = 0; i < input.Length; i++)
        {
            var ch = input.CharAt(i);
            if (ch == "\"")
                quoted = !quoted;
            else if (!quoted && ch == "(")
                depth++;
            else if (!quoted && ch == ")")
                depth--;
            else if (!quoted && depth == 0 && (ch == "," || ch == ";"))
            {
                args.Add(input.SliceRange(start, i).Trim());
                start = i + 1;
            }
        }

        args.Add(input.SliceRange(start).Trim());
        return args;
    }

    internal static FindComparisonResult FindComparison(string input)
    {
        var depth = 0;
        var quoted = false;
        for (int i = 0; i < input.Length; i++)
        {
            var ch = input.CharAt(i);
            if (ch == "\"")
                quoted = !quoted;
            else if (!quoted && ch == "(")
                depth++;
            else if (!quoted && ch == ")")
                depth--;
            if (quoted || depth != 0)
                continue;
            var two = input.SliceRange(i, i + 2);
            if (two == "<>" || two == ">=" || two == "<=")
            {
                return new FindComparisonResult
                {
                    Left = input.SliceRange(0, i),
                    Op = two,
                    Right = input.SliceRange(i + 2)
                };
            }

            if (ch == "=" || ch == ">" || ch == "<")
            {
                return new FindComparisonResult
                {
                    Left = input.SliceRange(0, i),
                    Op = ch,
                    Right = input.SliceRange(i + 1)
                };
            }
        }

        return null;
    }

    internal static CellValue ResolveFormulaCell(Worksheet ws, string @ref, int row, int col, HtmlRange anchor)
    {
        var m = @ref.MatchGroups(Rx("^(\\$?)([A-Z]+)(\\$?)(\\d+)$", "i"));
        if (m == null)
            return null;
        var baseCol = ColLetterToIdx(m.At(2).ToUpperInvariant());
        var baseRow = ParseInt(m.At(4), 10);
        int targetCol = !string.IsNullOrEmpty(m.At(1)) ? baseCol : baseCol + col - anchor.StartCol;
        int targetRow = !string.IsNullOrEmpty(m.At(3)) ? baseRow : baseRow + row - anchor.StartRow;
        return ws.GetCell(targetRow, targetCol).Value;
    }

    internal static CellValue FormulaOperand(string input, Worksheet ws, int row, int col, HtmlRange anchor)
    {
        var token = input.Trim();
        if (Rx("^\"[\\s\\S]*\"$", "").IsMatch(token))
            return token.SliceRange(1, -1).ReplaceMatch(Rx("\"\"", "g"), "\"");
        if (Rx("^(TRUE|FALSE)$", "i").IsMatch(token))
            return Rx("^TRUE$", "i").IsMatch(token);
        if (Rx("^-?\\d+(?:\\.\\d+)?$", "").IsMatch(token))
            return ToNumber(token);
        if (Rx("^\\$?[A-Z]+\\$?\\d+$", "i").IsMatch(token))
            return ResolveFormulaCell(ws, token, row, col, anchor);
        var len = token.MatchGroups(Rx("^LEN\\((.*)\\)$", "i"));
        if (len != null)
            return Str(FormulaOperand(len.At(1), ws, row, col, anchor) ?? "").Length;
        var search = token.MatchGroups(Rx("^SEARCH\\((.*)\\)$", "i"));
        if (search != null)
        {
            var parts4 = SplitFormulaArgs(search.At(1)).Select((x) => FormulaOperand(x, ws, row, col, anchor)).ToList();
            var needle = parts4.At(0);
            var haystack = parts4.At(1);
            var idx = Str(haystack ?? "").ToLowerInvariant().IndexOf(Str(needle ?? "").ToLowerInvariant());
            return idx >= 0 ? idx + 1 : null;
        }

        return token;
    }

    internal static bool EvaluateFormulaExpression(string input, Worksheet ws, int row, int col, HtmlRange anchor)
    {
        var expression = input.Trim().ReplaceMatch(Rx("^=", ""), "");
        var fn = expression.MatchGroups(Rx("^(AND|OR|NOT|ISBLANK|ISNUMBER|ISTEXT)\\(([\\s\\S]*)\\)$", "i"));
        if (fn != null)
        {
            var name = fn.At(1).ToUpperInvariant();
            var args = SplitFormulaArgs(fn.At(2));
            if (name == "AND")
                return args.All((arg) => EvaluateFormulaExpression(arg, ws, row, col, anchor));
            if (name == "OR")
                return args.Any((arg) => EvaluateFormulaExpression(arg, ws, row, col, anchor));
            if (name == "NOT")
                return !EvaluateFormulaExpression(args.At(0) ?? "", ws, row, col, anchor);
            var value = FormulaOperand(args.At(0) ?? "", ws, row, col, anchor);
            if (name == "ISBLANK")
                return value == null || value is CellValue.Text("");
            if (name == "ISNUMBER")
                return value is CellValue.Number(var num) && double.IsFinite(num);
            return value is CellValue.Text;
        }

        var comparison = FindComparison(expression);
        if (comparison != null)
        {
            return CompareValues(FormulaOperand(comparison.Left, ws, row, col, anchor), comparison.Op, FormulaOperand(comparison.Right, ws, row, col, anchor));
        }

        return CellValue.IsTrue(FormulaOperand(expression, ws, row, col, anchor));
    }

    internal static bool ConditionalFormatApplies(ConditionalFormat cf, Worksheet ws, int row, int col, List<CellValue> allValues)
    {
        var ranges = RangesForSqref(cf.Sqref);
        var anchor = ranges.Find((range) => RangeContains(range, row, col));
        if (anchor == null)
            return false;
        var value = ws.GetCell(row, col).Value;
        var text = Str(value ?? "");
        switch (cf.Type)
        {
            case "expression":
                {
                    return !string.IsNullOrEmpty(cf.Formula) ? EvaluateFormulaExpression(cf.Formula, ws, row, col, anchor) : false;
                }

            case "cellIs":
                {
                    CellValue parse(string v)
                    {
                        return v == null ? null : (Rx("^-?\\d+(?:\\.\\d+)?$", "").IsMatch(v) ? ToNumber(v) : v.ReplaceMatch(Rx("^\"|\"$", "g"), ""));
                    }

                    return CompareValues(value, cf.Operator, parse(cf.Formula), parse(cf.Formula2));
                }

            case "containsText":
                {
                    return text.Contains(cf.Text ?? "");
                }

            case "notContainsText":
                {
                    return !text.Contains(cf.Text ?? "");
                }

            case "beginsWith":
                {
                    return text.StartsWith(cf.Text ?? "");
                }

            case "endsWith":
                {
                    return text.EndsWith(cf.Text ?? "");
                }

            case "containsBlanks":
                {
                    return value == null || value is CellValue.Text("");
                }

            case "notContainsBlanks":
                {
                    return value != null && value is not CellValue.Text("");
                }

            case "containsErrors":
                {
                    return Rx("^#(?:NULL!|DIV\\/0!|VALUE!|REF!|NAME\\?|NUM!|N\\/A)", "").IsMatch(text);
                }

            case "notContainsErrors":
                {
                    return !Rx("^#(?:NULL!|DIV\\/0!|VALUE!|REF!|NAME\\?|NUM!|N\\/A)", "").IsMatch(text);
                }

            case "duplicateValues":
                {
                    return allValues.Where((v) => Str(v ?? "") == text).ToList().Count > 1;
                }

            case "uniqueValues":
                {
                    return allValues.Where((v) => Str(v ?? "") == text).ToList().Count == 1;
                }

            case "aboveAverage":
                {
                    var nums = allValues.OfType<CellValue.Number>().Select(n => n.Value).Where(double.IsFinite).ToList();
                    double avg = nums.Count != 0 ? nums.Aggregate(0d, (a, b) => a + b) / (double)nums.Count : 0;
                    return value is CellValue.Number(var number) && (cf.AboveAverage == false ? number < avg : number > avg);
                }

            case "top10":
                {
                    if (value is not CellValue.Number(var number))
                        return false;
                    var nums = allValues.OfType<CellValue.Number>().Select(n => n.Value).Where(double.IsFinite).ToList().Sorted((a, b) => b - a);
                    int count = cf.Percent == true ? (int)Math.Ceiling((double)(nums.Count * (cf.Rank ?? 10) / (double)100)) : cf.Rank ?? 10;
                    return nums.SliceRange(0, count).Contains(number);
                }

            case "colorScale":
            case "dataBar":
            case "iconSet":
                {
                    return value is CellValue.Number;
                }

            default:
                {
                    return false;
                }
        }
    }

    internal static string EvaluateConditionalFormats(ConditionalFormat cf, double value, List<double> allValues)
    {
        if (cf.ColorScale != null)
        {
            var sorted = ((List<double>)[.. allValues]).Sorted((a, b) => a - b);
            var min = sorted.At(0);
            var max = sorted.At(sorted.Count - 1);
            var range = IsNonzero(max - min) ? max - min : 1;
            var t = (value - min) / (double)range;
            var cs = cf.ColorScale;
            if (cs.Color.Count == 2)
                return $"background-color:{InterpolateColor(cs.Color.At(0), cs.Color.At(1), t)}";
            if (cs.Color.Count >= 3)
            {
                if (t <= 0.5)
                    return $"background-color:{InterpolateColor(cs.Color.At(0), cs.Color.At(1), t * 2)}";
                return $"background-color:{InterpolateColor(cs.Color.At(1), cs.Color.At(2), (t - 0.5) * 2)}";
            }
        }

        if (cf.DataBar != null)
        {
            var sorted = ((List<double>)[.. allValues]).Sorted((a, b) => a - b);
            var min = sorted.At(0);
            var max = sorted.At(sorted.Count - 1);
            var pct = Round((value - min) / (double)(IsNonzero(max - min) ? max - min : 1) * 100);
            var color = !string.IsNullOrEmpty(ColorToCSS(cf.DataBar.Color)) ? ColorToCSS(cf.DataBar.Color) : "#638EC6";
            return $"background:linear-gradient(90deg,{Str(color)} {Str(pct)}%,transparent {Str(pct)}%)";
        }

        if (cf.IconSet != null)
        {
            var sorted = ((List<double>)[.. allValues]).Sorted((a, b) => a - b);
            var min = sorted.At(0);
            var max = sorted.At(sorted.Count - 1);
            var t = (value - min) / (double)(IsNonzero(max - min) ? max - min : 1);
            Dictionary<string, List<string>> ICON_MAP = new Dictionary<string, List<string>>
            {
                ["3Arrows"] = new List<string>
                {
                    "↓",
                    "→",
                    "↑"
                },
                ["3ArrowsGray"] = new List<string>
                {
                    "⇩",
                    "⇨",
                    "⇧"
                },
                ["3TrafficLights1"] = new List<string>
                {
                    "🔴",
                    "🟡",
                    "🟢"
                },
                ["3TrafficLights2"] = new List<string>
                {
                    "🔴",
                    "🟡",
                    "🟢"
                },
                ["3Signs"] = new List<string>
                {
                    "⛔",
                    "⚠️",
                    "✅"
                },
                ["3Symbols"] = new List<string>
                {
                    "✖",
                    "!",
                    "✔"
                },
                ["3Symbols2"] = new List<string>
                {
                    "✖",
                    "!",
                    "✔"
                },
                ["3Flags"] = new List<string>
                {
                    "🏴",
                    "🏳",
                    "🏁"
                },
                ["3Stars"] = new List<string>
                {
                    "☆",
                    "★",
                    "★"
                },
                ["4Arrows"] = new List<string>
                {
                    "↓",
                    "↘",
                    "↗",
                    "↑"
                },
                ["4ArrowsGray"] = new List<string>
                {
                    "⇩",
                    "⇘",
                    "⇗",
                    "⇧"
                },
                ["4Rating"] = new List<string>
                {
                    "◔",
                    "◑",
                    "◕",
                    "●"
                },
                ["4RedToBlack"] = new List<string>
                {
                    "⬤",
                    "⬤",
                    "⬤",
                    "⬤"
                },
                ["4TrafficLights"] = new List<string>
                {
                    "⬤",
                    "⬤",
                    "⬤",
                    "⬤"
                },
                ["5Arrows"] = new List<string>
                {
                    "↓",
                    "↘",
                    "→",
                    "↗",
                    "↑"
                },
                ["5ArrowsGray"] = new List<string>
                {
                    "⇩",
                    "⇘",
                    "⇨",
                    "⇗",
                    "⇧"
                },
                ["5Quarters"] = new List<string>
                {
                    "○",
                    "◔",
                    "◑",
                    "◕",
                    "●"
                },
                ["5Rating"] = new List<string>
                {
                    "◔",
                    "◔",
                    "◑",
                    "◕",
                    "●"
                }
            };
            var icons = ICON_MAP.GetValueOrDefault(cf.IconSet.IconSet ?? "3TrafficLights1") ?? new List<string>
            {
                "🔴",
                "🟡",
                "🟢"
            };
            var idx = Math.Min((int)Math.Floor((double)(t * icons.Count)), icons.Count - 1);
            return $"data-icon=\"{icons.At(idx)}\"";
        }

        return "";
    }
}

/* ─── Excel table styling ─────────────────────────────────────────────────── */
public record TablePalette
{
    public string Header { get; set; }
    public string HeaderText { get; set; }
    public string Stripe { get; set; }
    public string Border { get; set; }
    public string Total { get; set; }
}

public static partial class HtmlModule
{
    internal static Dictionary<string, TablePalette> TABLE_STYLE_PALETTES = new Dictionary<string, TablePalette>
    {
        ["TableStyleMedium1"] = new TablePalette
        {
            Header = "#000000",
            HeaderText = "#FFFFFF",
            Stripe = "#E7E6E6",
            Border = "#A6A6A6",
            Total = "#D9D9D9"
        },
        ["TableStyleMedium2"] = new TablePalette
        {
            Header = "#4472C4",
            HeaderText = "#FFFFFF",
            Stripe = "#D9E2F3",
            Border = "#8EAADB",
            Total = "#B4C6E7"
        },
        ["TableStyleMedium3"] = new TablePalette
        {
            Header = "#ED7D31",
            HeaderText = "#FFFFFF",
            Stripe = "#FCE4D6",
            Border = "#F4B183",
            Total = "#F8CBAD"
        },
        ["TableStyleMedium4"] = new TablePalette
        {
            Header = "#A5A5A5",
            HeaderText = "#FFFFFF",
            Stripe = "#E7E6E6",
            Border = "#BFBFBF",
            Total = "#D9D9D9"
        },
        ["TableStyleMedium5"] = new TablePalette
        {
            Header = "#FFC000",
            HeaderText = "#000000",
            Stripe = "#FFF2CC",
            Border = "#FFD966",
            Total = "#FFE699"
        },
        ["TableStyleMedium6"] = new TablePalette
        {
            Header = "#5B9BD5",
            HeaderText = "#FFFFFF",
            Stripe = "#DDEBF7",
            Border = "#9DC3E6",
            Total = "#BDD7EE"
        },
        ["TableStyleMedium7"] = new TablePalette
        {
            Header = "#70AD47",
            HeaderText = "#FFFFFF",
            Stripe = "#E2F0D9",
            Border = "#A9D18E",
            Total = "#C6E0B4"
        },
        ["TableStyleMedium8"] = new TablePalette
        {
            Header = "#264478",
            HeaderText = "#FFFFFF",
            Stripe = "#D9E2F3",
            Border = "#8EAADB",
            Total = "#B4C6E7"
        },
        ["TableStyleMedium9"] = new TablePalette
        {
            Header = "#A64D79",
            HeaderText = "#FFFFFF",
            Stripe = "#EADCF8",
            Border = "#C9A0DC",
            Total = "#D9B8EA"
        }
    };
    internal static TablePalette PaletteForTable(Table table)
    {
        if ((!string.IsNullOrEmpty(table.Style)) && TABLE_STYLE_PALETTES.GetValueOrDefault(table.Style) != null)
            return TABLE_STYLE_PALETTES.GetValueOrDefault(table.Style);
        var style = table.Style ?? "";
        if (Rx("TableStyleDark", "i").IsMatch(style))
            return new TablePalette
            {
                Header = "#203864",
                HeaderText = "#FFFFFF",
                Stripe = "#D9E2F3",
                Border = "#7F8FA6",
                Total = "#B4C6E7"
            };
        if (Rx("TableStyleLight", "i").IsMatch(style))
            return new TablePalette
            {
                Header = "#FFFFFF",
                HeaderText = "#203864",
                Stripe = "#F2F2F2",
                Border = "#B4C6E7",
                Total = "#D9E2F3"
            };
        return TABLE_STYLE_PALETTES["TableStyleMedium2"];
    }

    internal static TableForCellResult TableForCell(List<Table> tables, int row, int col)
    {
        foreach (var table in tables)
        {
            var range = ParseHtmlRange(table.Ref);
            if (range != null && RangeContains(range, row, col))
                return new TableForCellResult
                {
                    Table = table,
                    Range = range
                };
        }

        return null;
    }

    internal static string TableStyleToCSS(Table table, HtmlRange range, int row, int col)
    {
        var palette = PaletteForTable(table);
        var parts = new List<string>
        {
            $"border-color:{Str(palette.Border)}"};
        var isHeader = row == range.StartRow;
        var isTotal = table.TotalsRow == true && row == range.EndRow;
        if (isHeader)
        {
            parts.AddItems($"background-color:{Str(palette.Header)}", $"color:{Str(palette.HeaderText)}", "font-weight:bold", "vertical-align:middle");
        }
        else if (isTotal)
        {
            parts.AddItems($"background-color:{Str(palette.Total)}", "font-weight:bold", $"border-top:2px solid {Str(palette.Header)}");
        }
        else
        {
            var dataRow = row - range.StartRow;
            if (table.ShowRowStripes == true && dataRow % 2 == 1)
                parts.Add($"background-color:{Str(palette.Stripe)}");
            if (table.ShowColumnStripes == true && (col - range.StartCol) % 2 == 1)
                parts.Add($"background-color:{Str(palette.Stripe)}");
        }

        if (table.ShowFirstColumn == true && col == range.StartCol)
            parts.Add("font-weight:bold");
        if (table.ShowLastColumn == true && col == range.EndCol)
            parts.Add("font-weight:bold");
        return parts.JoinText(";");
    }

    internal static string NumberFormatForStyle(CellStyle style)
    {
        if (!string.IsNullOrEmpty(style?.NumberFormat?.FormatCode))
            return style.NumberFormat.FormatCode;
        Dictionary<int, string> builtin = new Dictionary<int, string>
        {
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
            [45] = "mm:ss",
            [46] = "[h]:mm:ss",
            [49] = "@"
        };
        return style?.NumFmtId == null ? null : builtin.GetValueOrDefault(style.NumFmtId.Value);
    }

    /* ─── Sparkline SVG ────────────────────────────────────────────────────────── */
    internal static string SparklineToSvg(Sparkline sparkline, List<double> values)
    {
        if (values.Count == 0)
            return "";
        double W = 100;
        double H = 20;
        var min = values.Min();
        var max = values.Max();
        var range = IsNonzero(max - min) ? max - min : 1;
        var color = !string.IsNullOrEmpty(ColorToCSS(sparkline.Color)) ? ColorToCSS(sparkline.Color) : "#4472C4";
        var maxIdx = values.IndexOf(values.Max());
        var minIdx = values.IndexOf(values.Min());
        if (sparkline.Type == "bar" || sparkline.Type == "stacked")
        {
            var bw = W / (double)values.Count;
            var bars = values.Select((v, i) =>
            {
                double barH = sparkline.Type == "stacked" ? (v >= 0 ? H / (double)2 : H / (double)2) : Math.Max(1, (v - min) / (double)range * H);
                double y = sparkline.Type == "stacked" ? (v >= 0 ? H / (double)2 - barH : H / (double)2) : H - barH;
                var fill = color;
                if (v < 0 && (!string.IsNullOrEmpty(sparkline.NegativeColor)))
                    fill = ColorToCSS(sparkline.NegativeColor);
                else if (sparkline.ShowHigh == true && i == maxIdx && (!string.IsNullOrEmpty(sparkline.HighColor)))
                    fill = ColorToCSS(sparkline.HighColor);
                else if (sparkline.ShowLow == true && i == minIdx && (!string.IsNullOrEmpty(sparkline.LowColor)))
                    fill = ColorToCSS(sparkline.LowColor);
                else if (sparkline.ShowFirst == true && i == 0 && (!string.IsNullOrEmpty(sparkline.FirstColor)))
                    fill = ColorToCSS(sparkline.FirstColor);
                else if (sparkline.ShowLast == true && i == values.Count - 1 && (!string.IsNullOrEmpty(sparkline.LastColor)))
                    fill = ColorToCSS(sparkline.LastColor);
                return $"<rect x=\"{Str(i * bw + bw * 0.1)}\" y=\"{Str(y)}\" width=\"{Str(bw * 0.8)}\" height=\"{Str(barH)}\" fill=\"{Str(fill)}\" rx=\"1\"/>";
            }).JoinText("");
            return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"display:inline-block;vertical-align:middle\">{Str(bars)}</svg>";
        }

        // Line sparkline
        var strokeW = sparkline.LineWidth ?? 1.5;
        var pts = values.Select((v, i) => $"{Str(i / (double)(values.Count - 1 != 0 ? values.Count - 1 : 1) * W)},{Str(H - (v - min) / (double)range * H)}").JoinText(" ");
        var markers = "";
        if (sparkline.ShowMarkers == true)
        {
            markers = values.Select((v, i) =>
            {
                var x = i / (double)(values.Count - 1 != 0 ? values.Count - 1 : 1) * W;
                var y = H - (v - min) / (double)range * H;
                return $"<circle cx=\"{Str(x)}\" cy=\"{Str(y)}\" r=\"1.5\" fill=\"{Str(!string.IsNullOrEmpty(ColorToCSS(sparkline.MarkersColor)) ? ColorToCSS(sparkline.MarkersColor) : color)}\"/>";
            }).JoinText("");
        }

        // Special point markers
        List<string> specialMarkers = [];
        void addMarker(int idx, string clr)
        {
            var x = idx / (double)(values.Count - 1 != 0 ? values.Count - 1 : 1) * W;
            var y = H - (values.At(idx) - min) / (double)range * H;
            specialMarkers.Add($"<circle cx=\"{Str(x)}\" cy=\"{Str(y)}\" r=\"2.5\" fill=\"{Str(clr)}\" stroke=\"white\" stroke-width=\"0.5\"/>");
        }

        if (sparkline.ShowHigh == true && (!string.IsNullOrEmpty(sparkline.HighColor)))
            addMarker(maxIdx, ColorToCSS(sparkline.HighColor));
        if (sparkline.ShowLow == true && (!string.IsNullOrEmpty(sparkline.LowColor)))
            addMarker(minIdx, ColorToCSS(sparkline.LowColor));
        if (sparkline.ShowFirst == true && (!string.IsNullOrEmpty(sparkline.FirstColor)))
            addMarker(0, ColorToCSS(sparkline.FirstColor));
        if (sparkline.ShowLast == true && (!string.IsNullOrEmpty(sparkline.LastColor)))
            addMarker(values.Count - 1, ColorToCSS(sparkline.LastColor));
        // Negative markers
        if (sparkline.ShowNegative == true && (!string.IsNullOrEmpty(sparkline.NegativeColor)))
        {
            values.ForEach((v, i) =>
            {
                if (v < 0)
                {
                    var x = i / (double)(values.Count - 1 != 0 ? values.Count - 1 : 1) * W;
                    var y = H - (v - min) / (double)range * H;
                    specialMarkers.Add($"<circle cx=\"{Str(x)}\" cy=\"{Str(y)}\" r=\"2\" fill=\"{ColorToCSS(sparkline.NegativeColor)}\"/>");
                }
            });
        }

        return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"display:inline-block;vertical-align:middle\"><polyline points=\"{Str(pts)}\" fill=\"none\" stroke=\"{Str(color)}\" stroke-width=\"{Str(strokeW)}\"/>{Str(markers)}{specialMarkers.JoinText("")}</svg>";
    }

    /* ─── Chart SVG rendering ──────────────────────────────────────────────────── */
    internal static List<string> CHART_PALETTE = new List<string>
    {
        "#4472C4",
        "#ED7D31",
        "#A5A5A5",
        "#FFC000",
        "#5B9BD5",
        "#70AD47",
        "#264478",
        "#9B57A0",
        "#636363",
        "#EB7E3A"
    };
    internal static List<double?> ResolveChartSeriesData(Worksheet ws, string @ref)
    {
        List<double?> vals = [];
        string part = @ref.Contains("!") ? @ref.SplitParts("!").At(1) : @ref;
        var clean = part.ReplaceMatch(Rx("\\$", "g"), "");
        var m = clean.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
        if (m == null)
            return vals;
        var c1 = ColLetterToIdx(m.At(1));
        var r1 = ParseInt(m.At(2), 10);
        var c2 = ColLetterToIdx(m.At(3));
        var r2 = ParseInt(m.At(4), 10);
        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                var cell = ws.GetCell(r, c);
                vals.Add(cell?.Value is CellValue.Number(var number) ? number : null);
            }
        }

        return vals;
    }

    internal static List<string> ResolveChartCategories(Worksheet ws, string @ref)
    {
        List<string> cats = [];
        string part = @ref.Contains("!") ? @ref.SplitParts("!").At(1) : @ref;
        var clean = part.ReplaceMatch(Rx("\\$", "g"), "");
        var m = clean.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
        if (m == null)
            return cats;
        var c1 = ColLetterToIdx(m.At(1));
        var r1 = ParseInt(m.At(2), 10);
        var c2 = ColLetterToIdx(m.At(3));
        var r2 = ParseInt(m.At(4), 10);
        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                var cell = ws.GetCell(r, c);
                cats.Add(cell.Value != null ? Str(cell.Value) : "");
            }
        }

        return cats;
    }

    internal static string ChartToSvg(Chart chart, Worksheet ws)
    {
        double W = 520;
        double H = 340;
        var PAD_T = 45;
        var PAD_B = 55;
        var PAD_L = 65;
        var PAD_R = 20;
        var plotW = W - PAD_L - PAD_R;
        var plotH = H - PAD_T - PAD_B;
        var title = chart.Title ?? "";
        var type = chart.Type;
        // Resolve all series data
        List<HtmlSeries> allSeries = [];
        List<string> categories = [];
        for (int si = 0; si < chart.Series.Count; si++)
        {
            var s = chart.Series.At(si);
            var rawVals = ResolveChartSeriesData(ws, s.Values);
            var vals = rawVals.Select((v) => v ?? 0).ToList();
            if ((!string.IsNullOrEmpty(s.Categories)) && categories.Count == 0)
                categories = ResolveChartCategories(ws, s.Categories);
            allSeries.Add(new HtmlSeries { Name = s.Name ?? $"Series {Str(si + 1)}", Values = vals, Color = !string.IsNullOrEmpty(s.Color) ? ColorToCSS(s.Color) : CHART_PALETTE.At(si % CHART_PALETTE.Count) });
        }

        if (allSeries.Count == 0 || allSeries.At(0).Values.Count == 0)
        {
            return $"<div style=\"display:inline-block;width:{Str(W)}px;height:{Str(H)}px;border:1px solid #ccc;background:#f9f9f9;text-align:center;line-height:{Str(H)}px;color:#666;font-size:14px\" data-chart-type=\"{Str(type)}\">[Chart: {Helpers.EscapeXml(!string.IsNullOrEmpty(title) ? title : type)} — no data]</div>";
        }

        var numCats = allSeries.Select((s) => s.Values.Count).Max();
        if (categories.Count == 0)
            categories = Enumerable.Range(0, numCats).Select((_, i) => Str(i + 1)).ToList();
        // Pie / Doughnut
        if (type == "pie" || type == "doughnut")
            return PieChartSvg(chart, allSeries, categories, W, H);
        // Radar
        if (type == "radar" || type == "radarFilled")
            return RadarChartSvg(chart, allSeries, categories, W, H);
        // Scatter / Bubble
        if (type == "scatter" || type == "scatterSmooth" || type == "bubble")
            return ScatterChartSvg(chart, allSeries, ws, W, H);
        // Bar/Column/Line/Area — shared axis charts
        var allVals = allSeries.SelectMany((s) => s.Values).ToList();
        var yMin = chart.YAxis?.Min ?? Math.Min(0, allVals.Min());
        var yMax = chart.YAxis?.Max ?? allVals.Max();
        if (yMax == yMin)
            yMax = yMin + 1;
        var yRange = yMax - yMin;
        // Y-axis tick lines
        var numTicks = 5;
        List<string> gridLines = [];
        List<string> yLabels = [];
        for (int i = 0; i <= numTicks; i++)
        {
            var val = yMin + yRange * i / (double)numTicks;
            var y = PAD_T + plotH - plotH * (val - yMin) / (double)yRange;
            gridLines.Add($"<line x1=\"{Str(PAD_L)}\" y1=\"{Str(y)}\" x2=\"{Str(W - PAD_R)}\" y2=\"{Str(y)}\" stroke=\"#e0e0e0\" stroke-width=\"1\"/>");
            string label = Math.Abs(val) >= 1000 ? ToFixed(val / (double)1000, 1) + "k" : (double.IsInteger(val) ? Str(val) : ToFixed(val, 1));
            yLabels.Add($"<text x=\"{Str(PAD_L - 8)}\" y=\"{Str(y + 4)}\" text-anchor=\"end\" font-size=\"10\" fill=\"#666\">{Str(label)}</text>");
        }

        // Zero line
        var zeroY = PAD_T + plotH - plotH * (0 - yMin) / (double)yRange;
        var dataSvg = "";
        var isBar = type == "bar" || type == "barStacked" || type == "barStacked100";
        var isColumn = type == "column" || type == "columnStacked" || type == "columnStacked100";
        var isArea = type == "area" || type == "areaStacked";
        var isLine = type == "line" || type == "lineStacked" || type == "lineMarker";
        var isStacked = type.Contains("Stacked");
        var is100 = type.Contains("100");
        if (isBar)
        {
            // Horizontal bars
            var barGroupH = plotH / (double)numCats;
            double barH = isStacked ? barGroupH * 0.7 : barGroupH * 0.7 / (double)allSeries.Count;
            for (int ci = 0; ci < numCats; ci++)
            {
                if (isStacked)
                {
                    double xAcc = 0;
                    double total = is100 ? (IsNonzero(allSeries.Aggregate(0d, (s, ser) => s + Math.Abs(ser.Values.At(ci)))) ? allSeries.Aggregate(0d, (s, ser) => s + Math.Abs(ser.Values.At(ci))) : 1) : 1;
                    for (int si = 0; si < allSeries.Count; si++)
                    {
                        var val = allSeries.At(si).Values.At(ci);
                        if (is100)
                            val = val / (double)total * (yMax - yMin);
                        var barW = Math.Abs(val) / (double)yRange * plotW;
                        var x = PAD_L + xAcc / (double)yRange * plotW;
                        var y = PAD_T + ci * barGroupH + barGroupH * 0.15;
                        dataSvg += $"<rect x=\"{Str(x)}\" y=\"{Str(y)}\" width=\"{Str(barW)}\" height=\"{Str(barH)}\" fill=\"{Str(allSeries.At(si).Color)}\" rx=\"2\"><title>{Str(allSeries.At(si).Name)}: {Str(allSeries.At(si).Values.At(ci))}</title></rect>";
                        xAcc += Math.Abs(val);
                    }
                }
                else
                {
                    for (int si = 0; si < allSeries.Count; si++)
                    {
                        var val = allSeries.At(si).Values.At(ci);
                        var barW = Math.Abs(val - yMin) / (double)yRange * plotW;
                        var y = PAD_T + ci * barGroupH + barGroupH * 0.15 + si * barH;
                        dataSvg += $"<rect x=\"{Str(PAD_L)}\" y=\"{Str(y)}\" width=\"{Str(barW)}\" height=\"{Str(barH)}\" fill=\"{Str(allSeries.At(si).Color)}\" rx=\"2\"><title>{Str(allSeries.At(si).Name)}: {Str(val)}</title></rect>";
                    }
                }
            }

            // Category labels on Y axis
            for (int ci = 0; ci < numCats; ci++)
            {
                var y = PAD_T + ci * barGroupH + barGroupH / (double)2 + 4;
                yLabels.Add($"<text x=\"{Str(PAD_L - 8)}\" y=\"{Str(y)}\" text-anchor=\"end\" font-size=\"10\" fill=\"#666\">{Helpers.EscapeXml(categories.At(ci) ?? "")}</text>");
            }
        }
        else if (isColumn || !isLine && !isArea)
        {
            // Vertical columns (default)
            var groupW = plotW / (double)numCats;
            double barW = isStacked ? groupW * 0.6 : groupW * 0.6 / (double)allSeries.Count;
            for (int ci = 0; ci < numCats; ci++)
            {
                if (isStacked)
                {
                    double yAcc = 0;
                    double total = is100 ? (IsNonzero(allSeries.Aggregate(0d, (s, ser) => s + Math.Abs(ser.Values.At(ci)))) ? allSeries.Aggregate(0d, (s, ser) => s + Math.Abs(ser.Values.At(ci))) : 1) : 1;
                    for (int si = 0; si < allSeries.Count; si++)
                    {
                        var val = allSeries.At(si).Values.At(ci);
                        if (is100)
                            val = val / (double)total * yRange;
                        var bh = Math.Abs(val) / (double)yRange * plotH;
                        var x = PAD_L + ci * groupW + groupW * 0.2;
                        var y = zeroY - yAcc - bh;
                        dataSvg += $"<rect x=\"{Str(x)}\" y=\"{Str(y)}\" width=\"{Str(barW)}\" height=\"{Str(bh)}\" fill=\"{Str(allSeries.At(si).Color)}\" rx=\"2\"><title>{Str(allSeries.At(si).Name)}: {Str(allSeries.At(si).Values.At(ci))}</title></rect>";
                        yAcc += bh;
                    }
                }
                else
                {
                    for (int si = 0; si < allSeries.Count; si++)
                    {
                        var val = allSeries.At(si).Values.At(ci);
                        var bh = Math.Abs(val - yMin) / (double)yRange * plotH;
                        var x = PAD_L + ci * groupW + groupW * 0.2 + si * barW;
                        var y = PAD_T + plotH - bh;
                        dataSvg += $"<rect x=\"{Str(x)}\" y=\"{Str(y)}\" width=\"{Str(barW)}\" height=\"{Str(bh)}\" fill=\"{Str(allSeries.At(si).Color)}\" rx=\"2\"><title>{Str(allSeries.At(si).Name)}: {Str(val)}</title></rect>";
                    }
                }
            }
        }

        if (isArea)
        {
            for (int si = 0; si < allSeries.Count; si++)
            {
                List<string> pts = [];
                for (int ci = 0; ci < numCats; ci++)
                {
                    var val = allSeries.At(si).Values.At(ci);
                    var x = PAD_L + ci / (double)(numCats - 1 != 0 ? numCats - 1 : 1) * plotW;
                    var y = PAD_T + plotH - (val - yMin) / (double)yRange * plotH;
                    pts.Add($"{Str(x)},{Str(y)}");
                }

                var firstX = PAD_L;
                var lastX = PAD_L + (numCats - 1) / (double)(numCats - 1 != 0 ? numCats - 1 : 1) * plotW;
                var areaPath = $"M{Str(firstX)},{Str(zeroY)} L{pts.JoinText(" L")} L{Str(lastX)},{Str(zeroY)} Z";
                dataSvg += $"<path d=\"{Str(areaPath)}\" fill=\"{Str(allSeries.At(si).Color)}\" fill-opacity=\"0.3\"/>";
                dataSvg += $"<polyline points=\"{pts.JoinText(" ")}\" fill=\"none\" stroke=\"{Str(allSeries.At(si).Color)}\" stroke-width=\"2\"/>";
            }
        }

        if (isLine)
        {
            for (int si = 0; si < allSeries.Count; si++)
            {
                List<string> pts = [];
                for (int ci = 0; ci < numCats; ci++)
                {
                    var val = allSeries.At(si).Values.At(ci);
                    var x = PAD_L + ci / (double)(numCats - 1 != 0 ? numCats - 1 : 1) * plotW;
                    var y = PAD_T + plotH - (val - yMin) / (double)yRange * plotH;
                    pts.Add($"{Str(x)},{Str(y)}");
                }

                dataSvg += $"<polyline points=\"{pts.JoinText(" ")}\" fill=\"none\" stroke=\"{Str(allSeries.At(si).Color)}\" stroke-width=\"2.5\"/>";
                // Markers
                if (type == "lineMarker" || allSeries.At(si).Values.Count <= 20)
                {
                    for (int ci = 0; ci < numCats; ci++)
                    {
                        var val = allSeries.At(si).Values.At(ci);
                        var x = PAD_L + ci / (double)(numCats - 1 != 0 ? numCats - 1 : 1) * plotW;
                        var y = PAD_T + plotH - (val - yMin) / (double)yRange * plotH;
                        dataSvg += $"<circle cx=\"{Str(x)}\" cy=\"{Str(y)}\" r=\"3.5\" fill=\"{Str(allSeries.At(si).Color)}\" stroke=\"white\" stroke-width=\"1.5\"><title>{Str(allSeries.At(si).Name)}: {Str(val)}</title></circle>";
                    }
                }
            }
        }

        // X-axis category labels (for column/line/area)
        var catLabels = "";
        if (!isBar)
        {
            int step = numCats > 20 ? (int)Math.Ceiling((double)(numCats / (double)15)) : 1;
            for (int ci = 0; ci < numCats; ci += step)
            {
                double x = isColumn || !isLine && !isArea ? PAD_L + ci * (plotW / (double)numCats) + plotW / (double)numCats / (double)2 : PAD_L + ci / (double)(numCats - 1 != 0 ? numCats - 1 : 1) * plotW;
                catLabels += $"<text x=\"{Str(x)}\" y=\"{Str(PAD_T + plotH + 18)}\" text-anchor=\"middle\" font-size=\"10\" fill=\"#666\" transform=\"rotate(-30 {Str(x)} {Str(PAD_T + plotH + 18)})\">{Helpers.EscapeXml((categories.At(ci) ?? "").SliceRange(0, 12))}</text>";
            }
        }

        // Legend
        var legendSvg = "";
        if (chart.Legend?.Visible != false && allSeries.Count > 1)
        {
            var ly = H - 12;
            var totalWidth = allSeries.Aggregate(0d, (s, ser) => s + ser.Name.Length * 7 + 25);
            var lx = (W - totalWidth) / (double)2;
            foreach (var ser in allSeries)
            {
                legendSvg += $"<rect x=\"{Str(lx)}\" y=\"{Str(ly - 8)}\" width=\"12\" height=\"12\" rx=\"2\" fill=\"{Str(ser.Color)}\"/>";
                legendSvg += $"<text x=\"{Str(lx + 16)}\" y=\"{Str(ly + 2)}\" font-size=\"10\" fill=\"#444\">{Helpers.EscapeXml(ser.Name)}</text>";
                lx += ser.Name.Length * 7 + 25;
            }
        }

        // Axis titles
        var axisTitles = "";
        if (!string.IsNullOrEmpty(chart.XAxis?.Title))
        {
            axisTitles += $"<text x=\"{Str(W / (double)2)}\" y=\"{Str(H - 2)}\" text-anchor=\"middle\" font-size=\"11\" fill=\"#444\">{Helpers.EscapeXml(chart.XAxis.Title)}</text>";
        }

        if (!string.IsNullOrEmpty(chart.YAxis?.Title))
        {
            axisTitles += $"<text x=\"14\" y=\"{Str(PAD_T + plotH / (double)2)}\" text-anchor=\"middle\" font-size=\"11\" fill=\"#444\" transform=\"rotate(-90 14 {Str(PAD_T + plotH / (double)2)})\">{Helpers.EscapeXml(chart.YAxis.Title)}</text>";
        }

        string titleSvg = !string.IsNullOrEmpty(title) ? $"<text x=\"{Str(W / (double)2)}\" y=\"22\" text-anchor=\"middle\" font-size=\"14\" font-weight=\"600\" fill=\"#333\">{Helpers.EscapeXml(title)}</text>" : "";
        var plotBorder = $"<rect x=\"{Str(PAD_L)}\" y=\"{Str(PAD_T)}\" width=\"{Str(plotW)}\" height=\"{Str(plotH)}\" fill=\"none\" stroke=\"#ccc\" stroke-width=\"0.5\"/>";
        return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"background:white;border:1px solid #e0e0e0;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin:4px\">\n{Str(titleSvg)}\n{gridLines.JoinText("\n")}\n{Str(plotBorder)}\n{Str(dataSvg)}\n{Str(catLabels)}\n{yLabels.JoinText("\n")}\n{Str(legendSvg)}\n{Str(axisTitles)}\n</svg>";
    }

    internal static string PieChartSvg(Chart chart, List<HtmlSeries> allSeries, List<string> categories, double W, double H)
    {
        var cx = W / (double)2;
        var cy = H / (double)2 + 10;
        var outerR = Math.Min(W, H) / (double)2 - 40;
        double innerR = chart.Type == "doughnut" ? outerR * 0.5 : 0;
        var vals = allSeries.At(0).Values;
        var total = IsNonzero(vals.Aggregate(0d, (s, v) => s + Math.Abs(v))) ? vals.Aggregate(0d, (s, v) => s + Math.Abs(v)) : 1;
        var title = chart.Title ?? "";
        var angle = -Math.PI / (double)2;
        List<string> slices = [];
        List<string> labels = [];
        for (int i = 0; i < vals.Count; i++)
        {
            var pct = Math.Abs(vals.At(i)) / (double)total;
            var sweep = pct * Math.PI * 2;
            var midAngle = angle + sweep / (double)2;
            int large = sweep > Math.PI ? 1 : 0;
            var x1o = cx + outerR * Math.Cos(angle);
            var y1o = cy + outerR * Math.Sin(angle);
            var x2o = cx + outerR * Math.Cos(angle + sweep);
            var y2o = cy + outerR * Math.Sin(angle + sweep);
            string path = default;
            if (innerR > 0)
            {
                var x1i = cx + innerR * Math.Cos(angle);
                var y1i = cy + innerR * Math.Sin(angle);
                var x2i = cx + innerR * Math.Cos(angle + sweep);
                var y2i = cy + innerR * Math.Sin(angle + sweep);
                path = $"M{Str(x1o)},{Str(y1o)} A{Str(outerR)},{Str(outerR)} 0 {Str(large)} 1 {Str(x2o)},{Str(y2o)} L{Str(x2i)},{Str(y2i)} A{Str(innerR)},{Str(innerR)} 0 {Str(large)} 0 {Str(x1i)},{Str(y1i)} Z";
            }
            else
            {
                path = vals.Count == 1 ? $"M{Str(cx - outerR)},{Str(cy)} A{Str(outerR)},{Str(outerR)} 0 1 1 {Str(cx + outerR)},{Str(cy)} A{Str(outerR)},{Str(outerR)} 0 1 1 {Str(cx - outerR)},{Str(cy)} Z" : $"M{Str(cx)},{Str(cy)} L{Str(x1o)},{Str(y1o)} A{Str(outerR)},{Str(outerR)} 0 {Str(large)} 1 {Str(x2o)},{Str(y2o)} Z";
            }

            var color = CHART_PALETTE.At(i % CHART_PALETTE.Count);
            slices.Add($"<path d=\"{Str(path)}\" fill=\"{Str(color)}\" stroke=\"white\" stroke-width=\"1.5\"><title>{Helpers.EscapeXml(categories.At(i) ?? "")}: {Str(vals.At(i))} ({ToFixed(pct * 100, 1)}%)</title></path>");
            // Label outside
            if (pct > 0.04)
            {
                var lr = outerR + 16;
                var lx = cx + lr * Math.Cos(midAngle);
                var ly = cy + lr * Math.Sin(midAngle);
                string anchor = midAngle > Math.PI / (double)2 && midAngle < Math.PI * 1.5 ? "end" : "start";
                labels.Add($"<text x=\"{Str(lx)}\" y=\"{Str(ly + 4)}\" text-anchor=\"{Str(anchor)}\" font-size=\"10\" fill=\"#444\">{Helpers.EscapeXml((categories.At(i) ?? "").SliceRange(0, 10))} {ToFixed(pct * 100, 0)}%</text>");
            }

            angle += sweep;
        }

        // Legend
        var legendSvg = "";
        if (chart.Legend?.Visible != false)
        {
            var lx = W - 10;
            for (int i = 0; i < Math.Min(vals.Count, 10); i++)
            {
                var ly = 40 + i * 18;
                legendSvg += $"<rect x=\"{Str(lx - 80)}\" y=\"{Str(ly - 8)}\" width=\"10\" height=\"10\" rx=\"2\" fill=\"{CHART_PALETTE.At(i % CHART_PALETTE.Count)}\"/>";
                legendSvg += $"<text x=\"{Str(lx - 65)}\" y=\"{Str(ly + 2)}\" font-size=\"10\" fill=\"#444\">{Helpers.EscapeXml((categories.At(i) ?? "").SliceRange(0, 10))}</text>";
            }
        }

        string titleSvg = !string.IsNullOrEmpty(title) ? $"<text x=\"{Str(W / (double)2)}\" y=\"22\" text-anchor=\"middle\" font-size=\"14\" font-weight=\"600\" fill=\"#333\">{Helpers.EscapeXml(title)}</text>" : "";
        return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"background:white;border:1px solid #e0e0e0;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin:4px\">\n{Str(titleSvg)}\n{slices.JoinText("\n")}\n{labels.JoinText("\n")}\n{Str(legendSvg)}\n</svg>";
    }

    internal static string RadarChartSvg(Chart chart, List<HtmlSeries> allSeries, List<string> categories, double W, double H)
    {
        var cx = W / (double)2;
        var cy = H / (double)2 + 10;
        var R = Math.Min(W, H) / (double)2 - 50;
        var n = categories.Count != 0 ? categories.Count : 1;
        var isFilled = chart.Type == "radarFilled";
        var allVals = allSeries.SelectMany((s) => s.Values).ToList();
        var maxVal = Math.Max(allVals.Max(), 1);
        // Grid rings
        List<string> rings = [];
        for (int ring = 1; ring <= 4; ring++)
        {
            var r = R * ring / (double)4;
            var pts = Enumerable.Range(0, n).Select((_, i) =>
            {
                var a = -Math.PI / (double)2 + 2 * Math.PI * i / (double)n;
                return $"{Str(cx + r * Math.Cos(a))},{Str(cy + r * Math.Sin(a))}";
            }).ToList();
            rings.Add($"<polygon points=\"{pts.JoinText(" ")}\" fill=\"none\" stroke=\"#e0e0e0\" stroke-width=\"0.5\"/>");
        }

        // Axes
        List<string> axes = [];
        for (int i = 0; i < n; i++)
        {
            var a = -Math.PI / (double)2 + 2 * Math.PI * i / (double)n;
            var x = cx + R * Math.Cos(a);
            var y = cy + R * Math.Sin(a);
            axes.Add($"<line x1=\"{Str(cx)}\" y1=\"{Str(cy)}\" x2=\"{Str(x)}\" y2=\"{Str(y)}\" stroke=\"#ccc\" stroke-width=\"0.5\"/>");
            var lx = cx + (R + 14) * Math.Cos(a);
            var ly = cy + (R + 14) * Math.Sin(a);
            axes.Add($"<text x=\"{Str(lx)}\" y=\"{Str(ly + 4)}\" text-anchor=\"middle\" font-size=\"9\" fill=\"#666\">{Helpers.EscapeXml((categories.At(i) ?? "").SliceRange(0, 8))}</text>");
        }

        // Series polygons
        List<string> seriesSvg = [];
        foreach (var ser in allSeries)
        {
            var pts = ser.Values.Select((v, i) =>
            {
                var a = -Math.PI / (double)2 + 2 * Math.PI * i / (double)n;
                var r = v / (double)maxVal * R;
                return $"{Str(cx + r * Math.Cos(a))},{Str(cy + r * Math.Sin(a))}";
            }).ToList();
            if (isFilled)
            {
                seriesSvg.Add($"<polygon points=\"{pts.JoinText(" ")}\" fill=\"{Str(ser.Color)}\" fill-opacity=\"0.2\" stroke=\"{Str(ser.Color)}\" stroke-width=\"2\"/>");
            }
            else
            {
                seriesSvg.Add($"<polygon points=\"{pts.JoinText(" ")}\" fill=\"none\" stroke=\"{Str(ser.Color)}\" stroke-width=\"2\"/>");
            }

            // Dots
            ser.Values.ForEach((v, i) =>
            {
                var a = -Math.PI / (double)2 + 2 * Math.PI * i / (double)n;
                var r = v / (double)maxVal * R;
                seriesSvg.Add($"<circle cx=\"{Str(cx + r * Math.Cos(a))}\" cy=\"{Str(cy + r * Math.Sin(a))}\" r=\"3\" fill=\"{Str(ser.Color)}\" stroke=\"white\" stroke-width=\"1\"><title>{Str(ser.Name)}: {Str(v)}</title></circle>");
            });
        }

        string titleSvg = !string.IsNullOrEmpty(chart.Title) ? $"<text x=\"{Str(W / (double)2)}\" y=\"20\" text-anchor=\"middle\" font-size=\"14\" font-weight=\"600\" fill=\"#333\">{Helpers.EscapeXml(chart.Title)}</text>" : "";
        return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"background:white;border:1px solid #e0e0e0;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin:4px\">\n{Str(titleSvg)}\n{rings.JoinText("\n")}\n{axes.JoinText("\n")}\n{seriesSvg.JoinText("\n")}\n</svg>";
    }

    internal static string ScatterChartSvg(Chart chart, List<HtmlSeries> allSeries, Worksheet ws, double W, double H)
    {
        var PAD_T = 45;
        var PAD_B = 40;
        var PAD_L = 60;
        var PAD_R = 20;
        var plotW = W - PAD_L - PAD_R;
        var plotH = H - PAD_T - PAD_B;
        // For scatter, we need X from categories and Y from values
        List<double?> catSeries = !string.IsNullOrEmpty(chart.Series.At(0)?.Categories) ? ResolveChartSeriesData(ws, chart.Series.At(0).Categories) : [];
        List<PointInfo> points = [];
        foreach (var ser in allSeries)
        {
            for (int i = 0; i < ser.Values.Count; i++)
            {
                points.Add(new PointInfo { X = catSeries.At(i) ?? i, Y = ser.Values.At(i), Name = ser.Name, Color = ser.Color });
            }
        }

        if (points.Count == 0)
            return "";
        var xMin = points.Select((p) => p.X).Min();
        var xMax = points.Select((p) => p.X).Max();
        var yMin = Math.Min(0, points.Min(p => p.Y));
        var yMax = points.Select((p) => p.Y).Max();
        var xRange = IsNonzero(xMax - xMin) ? xMax - xMin : 1;
        var yRange = IsNonzero(yMax - yMin) ? yMax - yMin : 1;
        List<string> gridLines = [];
        for (int i = 0; i <= 4; i++)
        {
            var y = PAD_T + plotH - plotH * i / (double)4;
            gridLines.Add($"<line x1=\"{Str(PAD_L)}\" y1=\"{Str(y)}\" x2=\"{Str(W - PAD_R)}\" y2=\"{Str(y)}\" stroke=\"#e0e0e0\" stroke-width=\"0.5\"/>");
            var val = yMin + yRange * i / (double)4;
            gridLines.Add($"<text x=\"{Str(PAD_L - 8)}\" y=\"{Str(y + 4)}\" text-anchor=\"end\" font-size=\"10\" fill=\"#666\">{ToFixed(val, 0)}</text>");
        }

        var dotsSvg = points.Select((p) =>
        {
            var x = PAD_L + (p.X - xMin) / (double)xRange * plotW;
            var y = PAD_T + plotH - (p.Y - yMin) / (double)yRange * plotH;
            double r = chart.Type == "bubble" ? Math.Max(4, Math.Min(20, Math.Sqrt(Math.Abs(p.Y)) * 2)) : 4;
            return $"<circle cx=\"{Str(x)}\" cy=\"{Str(y)}\" r=\"{Str(r)}\" fill=\"{Str(p.Color)}\" fill-opacity=\"{Str(chart.Type == "bubble" ? "0.6" : "1")}\" stroke=\"white\" stroke-width=\"1\"><title>{Str(p.Name)}: ({Str(p.X)}, {Str(p.Y)})</title></circle>";
        }).JoinText("\n");
        // Smooth line through points if scatterSmooth
        var lineSvg = "";
        if (chart.Type == "scatterSmooth")
        {
            foreach (var ser in allSeries)
            {
                var pts = ser.Values.Select((v, i) =>
                {
                    var xVal = catSeries.At(i) ?? i;
                    var x = PAD_L + (xVal - xMin) / (double)xRange * plotW;
                    var y = PAD_T + plotH - (v - yMin) / (double)yRange * plotH;
                    return $"{Str(x)},{Str(y)}";
                }).ToList();
                lineSvg += $"<polyline points=\"{pts.JoinText(" ")}\" fill=\"none\" stroke=\"{Str(ser.Color)}\" stroke-width=\"2\"/>";
            }
        }

        string titleSvg = !string.IsNullOrEmpty(chart.Title) ? $"<text x=\"{Str(W / (double)2)}\" y=\"22\" text-anchor=\"middle\" font-size=\"14\" font-weight=\"600\" fill=\"#333\">{Helpers.EscapeXml(chart.Title)}</text>" : "";
        return $"<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(W)}\" height=\"{Str(H)}\" viewBox=\"0 0 {Str(W)} {Str(H)}\" style=\"background:white;border:1px solid #e0e0e0;border-radius:6px;box-shadow:0 1px 4px rgba(0,0,0,.08);margin:4px\">\n{Str(titleSvg)}\n{gridLines.JoinText("\n")}\n<rect x=\"{Str(PAD_L)}\" y=\"{Str(PAD_T)}\" width=\"{Str(plotW)}\" height=\"{Str(plotH)}\" fill=\"none\" stroke=\"#ccc\" stroke-width=\"0.5\"/>\n{Str(lineSvg)}\n{Str(dotsSvg)}\n</svg>";
    }

    internal static string ChartToHtml(Chart chart, Worksheet ws)
    {
        return $"<div class=\"xl-chart\" data-from-col=\"{Str(chart.From.Col)}\" data-from-row=\"{Str(chart.From.Row)}\" data-to-col=\"{Str(chart.To.Col)}\" data-to-row=\"{Str(chart.To.Row)}\" style=\"position:absolute;z-index:4\">{ChartToSvg(chart, ws)}</div>";
    }

    /* ─── Shape rendering (SVG with positioning) ──────────────────────────────── */
    internal static string ShapeSvgPath(string type, double w, double h)
    {
        switch (type)
        {
            case "rect":
                {
                    return $"<rect x=\"0\" y=\"0\" width=\"{Str(w)}\" height=\"{Str(h)}\"/>";
                }

            case "roundRect":
                {
                    return $"<rect x=\"0\" y=\"0\" width=\"{Str(w)}\" height=\"{Str(h)}\" rx=\"{Str(Math.Min(w, h) * 0.15)}\"/>";
                }

            case "ellipse":
                {
                    return $"<ellipse cx=\"{Str(w / (double)2)}\" cy=\"{Str(h / (double)2)}\" rx=\"{Str(w / (double)2)}\" ry=\"{Str(h / (double)2)}\"/>";
                }

            case "triangle":
                {
                    return $"<polygon points=\"{Str(w / (double)2)},0 {Str(w)},{Str(h)} 0,{Str(h)}\"/>";
                }

            case "diamond":
                {
                    return $"<polygon points=\"{Str(w / (double)2)},0 {Str(w)},{Str(h / (double)2)} {Str(w / (double)2)},{Str(h)} 0,{Str(h / (double)2)}\"/>";
                }

            case "pentagon":
                {
                    var pts = Enumerable.Range(0, 5).Select((_, i) =>
                    {
                        var a = -Math.PI / (double)2 + 2 * Math.PI * i / (double)5;
                        return $"{Str(w / (double)2 + w / (double)2 * Math.Cos(a))},{Str(h / (double)2 + h / (double)2 * Math.Sin(a))}";
                    }).ToList();
                    return $"<polygon points=\"{pts.JoinText(" ")}\"/>";
                }

            case "hexagon":
                {
                    var pts = Enumerable.Range(0, 6).Select((_, i) =>
                    {
                        var a = -Math.PI / (double)6 + 2 * Math.PI * i / (double)6;
                        return $"{Str(w / (double)2 + w / (double)2 * Math.Cos(a))},{Str(h / (double)2 + h / (double)2 * Math.Sin(a))}";
                    }).ToList();
                    return $"<polygon points=\"{pts.JoinText(" ")}\"/>";
                }

            case "octagon":
                {
                    var pts = Enumerable.Range(0, 8).Select((_, i) =>
                    {
                        var a = -Math.PI / (double)8 + 2 * Math.PI * i / (double)8;
                        return $"{Str(w / (double)2 + w / (double)2 * Math.Cos(a))},{Str(h / (double)2 + h / (double)2 * Math.Sin(a))}";
                    }).ToList();
                    return $"<polygon points=\"{pts.JoinText(" ")}\"/>";
                }

            case "star5":
            case "star6":
                {
                    int n = type == "star5" ? 5 : 6;
                    List<string> pts = [];
                    for (int i = 0; i < n * 2; i++)
                    {
                        var a = -Math.PI / (double)2 + Math.PI * i / (double)n;
                        double r = i % 2 == 0 ? Math.Min(w, h) / (double)2 : Math.Min(w, h) / (double)4.5;
                        pts.Add($"{Str(w / (double)2 + r * Math.Cos(a))},{Str(h / (double)2 + r * Math.Sin(a))}");
                    }

                    return $"<polygon points=\"{pts.JoinText(" ")}\"/>";
                }

            case "rightArrow":
                {
                    return $"<polygon points=\"0,{Str(h * 0.25)} {Str(w * 0.65)},{Str(h * 0.25)} {Str(w * 0.65)},0 {Str(w)},{Str(h / (double)2)} {Str(w * 0.65)},{Str(h)} {Str(w * 0.65)},{Str(h * 0.75)} 0,{Str(h * 0.75)}\"/>";
                }

            case "leftArrow":
                {
                    return $"<polygon points=\"{Str(w)},{Str(h * 0.25)} {Str(w * 0.35)},{Str(h * 0.25)} {Str(w * 0.35)},0 0,{Str(h / (double)2)} {Str(w * 0.35)},{Str(h)} {Str(w * 0.35)},{Str(h * 0.75)} {Str(w)},{Str(h * 0.75)}\"/>";
                }

            case "upArrow":
                {
                    return $"<polygon points=\"{Str(w * 0.25)},{Str(h)} {Str(w * 0.25)},{Str(h * 0.35)} 0,{Str(h * 0.35)} {Str(w / (double)2)},0 {Str(w)},{Str(h * 0.35)} {Str(w * 0.75)},{Str(h * 0.35)} {Str(w * 0.75)},{Str(h)}\"/>";
                }

            case "downArrow":
                {
                    return $"<polygon points=\"{Str(w * 0.25)},0 {Str(w * 0.75)},0 {Str(w * 0.75)},{Str(h * 0.65)} {Str(w)},{Str(h * 0.65)} {Str(w / (double)2)},{Str(h)} 0,{Str(h * 0.65)} {Str(w * 0.25)},{Str(h * 0.65)}\"/>";
                }

            case "heart":
                {
                    var hw = w / (double)2;
                    var hh = h;
                    return $"<path d=\"M{Str(hw)},{Str(hh * 0.35)} C{Str(hw)},{Str(hh * 0.15)} {Str(hw * 0.5)},0 {Str(hw * 0.25)},0 C0,0 0,{Str(hh * 0.35)} 0,{Str(hh * 0.35)} C0,{Str(hh * 0.6)} {Str(hw * 0.5)},{Str(hh * 0.8)} {Str(hw)},{Str(hh)} C{Str(hw * 1.5)},{Str(hh * 0.8)} {Str(w)},{Str(hh * 0.6)} {Str(w)},{Str(hh * 0.35)} C{Str(w)},{Str(hh * 0.35)} {Str(w)},0 {Str(hw * 1.75)},0 C{Str(hw * 1.5)},0 {Str(hw)},{Str(hh * 0.15)} {Str(hw)},{Str(hh * 0.35)} Z\"/>";
                }

            case "lightningBolt":
                {
                    return $"<polygon points=\"{Str(w * 0.55)},0 {Str(w * 0.2)},{Str(h * 0.45)} {Str(w * 0.45)},{Str(h * 0.45)} {Str(w * 0.15)},{Str(h)} {Str(w * 0.8)},{Str(h * 0.4)} {Str(w * 0.55)},{Str(h * 0.4)}\"/>";
                }

            case "sun":
                {
                    return $"<circle cx=\"{Str(w / (double)2)}\" cy=\"{Str(h / (double)2)}\" r=\"{Str(Math.Min(w, h) * 0.3)}\"/>";
                }

            case "moon":
                {
                    return $"<path d=\"M{Str(w * 0.6)},{Str(h * 0.1)} A{Str(w * 0.4)},{Str(h * 0.4)} 0 1 0 {Str(w * 0.6)},{Str(h * 0.9)} A{Str(w * 0.3)},{Str(h * 0.35)} 0 1 1 {Str(w * 0.6)},{Str(h * 0.1)} Z\"/>";
                }

            case "smileyFace":
                {
                    return $"<circle cx=\"{Str(w / (double)2)}\" cy=\"{Str(h / (double)2)}\" r=\"{Str(Math.Min(w, h) * 0.45)}\"/>" + $"<circle cx=\"{Str(w * 0.35)}\" cy=\"{Str(h * 0.38)}\" r=\"{Str(Math.Min(w, h) * 0.04)}\" fill=\"white\"/>" + $"<circle cx=\"{Str(w * 0.65)}\" cy=\"{Str(h * 0.38)}\" r=\"{Str(Math.Min(w, h) * 0.04)}\" fill=\"white\"/>" + $"<path d=\"M{Str(w * 0.3)},{Str(h * 0.58)} Q{Str(w / (double)2)},{Str(h * 0.78)} {Str(w * 0.7)},{Str(h * 0.58)}\" fill=\"none\" stroke=\"white\" stroke-width=\"2\"/>";
                }

            case "cloud":
                {
                    return $"<ellipse cx=\"{Str(w * 0.35)}\" cy=\"{Str(h * 0.55)}\" rx=\"{Str(w * 0.25)}\" ry=\"{Str(h * 0.25)}\"/>" + $"<ellipse cx=\"{Str(w * 0.55)}\" cy=\"{Str(h * 0.35)}\" rx=\"{Str(w * 0.22)}\" ry=\"{Str(h * 0.22)}\"/>" + $"<ellipse cx=\"{Str(w * 0.7)}\" cy=\"{Str(h * 0.5)}\" rx=\"{Str(w * 0.2)}\" ry=\"{Str(h * 0.2)}\"/>" + $"<rect x=\"{Str(w * 0.15)}\" y=\"{Str(h * 0.5)}\" width=\"{Str(w * 0.7)}\" height=\"{Str(h * 0.25)}\" rx=\"4\"/>";
                }

            case "callout1":
                {
                    return $"<path d=\"M0,0 L{Str(w)},0 L{Str(w)},{Str(h * 0.7)} L{Str(w * 0.4)},{Str(h * 0.7)} L{Str(w * 0.25)},{Str(h)} L{Str(w * 0.3)},{Str(h * 0.7)} L0,{Str(h * 0.7)} Z\"/>";
                }

            case "callout2":
                {
                    return $"<path d=\"M{Str(w * 0.1)},0 L{Str(w * 0.9)},0 Q{Str(w)},0 {Str(w)},{Str(h * 0.1)} L{Str(w)},{Str(h * 0.6)} Q{Str(w)},{Str(h * 0.7)} {Str(w * 0.9)},{Str(h * 0.7)} L{Str(w * 0.4)},{Str(h * 0.7)} L{Str(w * 0.25)},{Str(h)} L{Str(w * 0.3)},{Str(h * 0.7)} L{Str(w * 0.1)},{Str(h * 0.7)} Q0,{Str(h * 0.7)} 0,{Str(h * 0.6)} L0,{Str(h * 0.1)} Q0,0 {Str(w * 0.1)},0 Z\"/>";
                }

            case "flowChartProcess":
                {
                    return $"<rect x=\"0\" y=\"0\" width=\"{Str(w)}\" height=\"{Str(h)}\" rx=\"2\"/>";
                }

            case "flowChartDecision":
                {
                    return $"<polygon points=\"{Str(w / (double)2)},0 {Str(w)},{Str(h / (double)2)} {Str(w / (double)2)},{Str(h)} 0,{Str(h / (double)2)}\"/>";
                }

            case "flowChartTerminator":
                {
                    return $"<rect x=\"0\" y=\"0\" width=\"{Str(w)}\" height=\"{Str(h)}\" rx=\"{Str(h / (double)2)}\"/>";
                }

            case "flowChartDocument":
                {
                    return $"<path d=\"M0,0 L{Str(w)},0 L{Str(w)},{Str(h * 0.8)} Q{Str(w * 0.75)},{Str(h * 0.65)} {Str(w * 0.5)},{Str(h * 0.8)} Q{Str(w * 0.25)},{Str(h * 0.95)} 0,{Str(h * 0.8)} Z\"/>";
                }

            case "line":
                {
                    return $"<line x1=\"0\" y1=\"{Str(h / (double)2)}\" x2=\"{Str(w)}\" y2=\"{Str(h / (double)2)}\" stroke-width=\"2\"/>";
                }

            case "curvedConnector3":
                {
                    return $"<path d=\"M0,{Str(h / (double)2)} C{Str(w * 0.3)},{Str(h * 0.1)} {Str(w * 0.7)},{Str(h * 0.9)} {Str(w)},{Str(h / (double)2)}\" fill=\"none\" stroke-width=\"2\"/>";
                }

            default:
                {
                    return $"<rect x=\"0\" y=\"0\" width=\"{Str(w)}\" height=\"{Str(h)}\" rx=\"4\"/>";
                }
        }
    }

    internal static string ShapeToHtml(Shape shape)
    {
        string toHex(string c)
        {
            var h7 = c.ReplaceMatch(Rx("^#", ""), "");
            if (h7.Length == 8)
                h7 = h7.SubstringRange(2);
            return "#" + h7;
        }

        string bg = !string.IsNullOrEmpty(shape.FillColor) ? toHex(shape.FillColor) : "#4472C4";
        string border = !string.IsNullOrEmpty(shape.LineColor) ? toHex(shape.LineColor) : "#2F5496";
        var lw = shape.LineWidth ?? 2;
        double w = 160;
        double h = 80;
        string rotation = IsNonzero(shape.Rotation) ? $" transform=\"rotate({Str(shape.Rotation)} {Str(w / (double)2)} {Str(h / (double)2)})\"" : "";
        string textEl = !string.IsNullOrEmpty(shape.Text) ? $"<text x=\"{Str(w / (double)2)}\" y=\"{Str(h / (double)2 + 5)}\" text-anchor=\"middle\" fill=\"white\" font-size=\"13\" font-weight=\"600\"{Str(!string.IsNullOrEmpty(shape.Font?.Name) ? $" font-family=\"'{Helpers.EscapeXml(shape.Font.Name)}'\"" : "")}>{Helpers.EscapeXml(shape.Text)}</text>" : "";
        var isLine = shape.Type == "line" || shape.Type == "curvedConnector3";
        string fillAttr = isLine ? $"fill=\"none\" stroke=\"{Str(bg)}\"" : $"fill=\"{Str(bg)}\" stroke=\"{Str(border)}\" stroke-width=\"{Str(lw)}\"";
        return $"<div class=\"xl-shape\" data-from-col=\"{Str(shape.From.Col)}\" data-from-row=\"{Str(shape.From.Row)}\" data-to-col=\"{Str(shape.To.Col)}\" data-to-row=\"{Str(shape.To.Row)}\" style=\"position:absolute;z-index:2\">\n<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{Str(w)}\" height=\"{Str(h)}\" viewBox=\"0 0 {Str(w)} {Str(h)}\"{Str(rotation)}>\n<g {Str(fillAttr)}>{ShapeSvgPath(shape.Type, w, h)}</g>\n{Str(textEl)}\n</svg></div>";
    }

    /* ─── WordArt rendering (positioned) ───────────────────────────────────────── */
    internal static string WordArtToHtml(WordArt wa)
    {
        string toHex(string c)
        {
            var h = c.ReplaceMatch(Rx("^#", ""), "");
            if (h.Length == 8)
                h = h.SubstringRange(2);
            return "#" + h;
        }

        string color = !string.IsNullOrEmpty(wa.FillColor) ? toHex(wa.FillColor) : "#333";
        string outline = !string.IsNullOrEmpty(wa.OutlineColor) ? toHex(wa.OutlineColor) : "";
        var family = wa.Font?.Name ?? "Impact";
        var size = wa.Font?.Size ?? 36;
        string bold = wa.Font?.Bold != false ? "font-weight:bold;" : "";
        string italic = wa.Font?.Italic == true ? "font-style:italic;" : "";
        string textStroke = !string.IsNullOrEmpty(outline) ? $"-webkit-text-stroke:1px {Str(outline)};paint-order:stroke fill;" : "";
        var presetStyle = WordArtPresetCSS(wa.Preset);
        return $"<div class=\"xl-wordart\" data-from-col=\"{Str(wa.From.Col)}\" data-from-row=\"{Str(wa.From.Row)}\" data-to-col=\"{Str(wa.To.Col)}\" data-to-row=\"{Str(wa.To.Row)}\" style=\"position:absolute;z-index:2;font-family:'{Helpers.EscapeXml(family)}',sans-serif;font-size:{Str(size)}px;{Str(bold)}{Str(italic)}color:{Str(color)};{Str(textStroke)}text-shadow:2px 2px 4px rgba(0,0,0,.3);{Str(presetStyle)}padding:8px 16px;white-space:nowrap;line-height:1.2\">{Helpers.EscapeXml(wa.Text)}</div>";
    }

    internal static string WordArtPresetCSS(string preset = null)
    {
        if (string.IsNullOrEmpty(preset) || preset == "textPlain")
            return "";
        Dictionary<string, string> presets = new Dictionary<string, string>
        {
            ["textArchUp"] = "letter-spacing:4px;",
            ["textArchDown"] = "letter-spacing:4px;transform:scaleY(-1);",
            ["textCircle"] = "letter-spacing:6px;",
            ["textWave1"] = "letter-spacing:2px;font-style:italic;transform:skewX(-5deg);",
            ["textWave2"] = "letter-spacing:2px;font-style:italic;transform:skewX(5deg);",
            ["textInflate"] = "letter-spacing:3px;transform:scaleY(1.3);",
            ["textDeflate"] = "letter-spacing:1px;transform:scaleY(0.7);",
            ["textSlantUp"] = "transform:perspective(300px) rotateY(-8deg) rotateX(3deg);",
            ["textSlantDown"] = "transform:perspective(300px) rotateY(8deg) rotateX(-3deg);",
            ["textFadeUp"] = "transform:perspective(200px) rotateX(-8deg);",
            ["textFadeDown"] = "transform:perspective(200px) rotateX(8deg);",
            ["textFadeLeft"] = "transform:perspective(200px) rotateY(8deg);",
            ["textFadeRight"] = "transform:perspective(200px) rotateY(-8deg);",
            ["textCascadeUp"] = "letter-spacing:3px;transform:rotate(-5deg) scaleX(1.1);",
            ["textCascadeDown"] = "letter-spacing:3px;transform:rotate(5deg) scaleX(1.1);",
            ["textChevron"] = "letter-spacing:5px;transform:scaleX(1.15);",
            ["textRingInside"] = "letter-spacing:8px;",
            ["textRingOutside"] = "letter-spacing:6px;",
            ["textStop"] = "letter-spacing:2px;transform:scaleY(0.85) scaleX(1.1);"
        };
        return presets.GetValueOrDefault(preset) ?? "";
    }

    /* ─── Image rendering ──────────────────────────────────────────────────────── */
    internal static string ToBase64(byte[] bytes)
    {
        var b64 = "";
        for (int i = 0; i < bytes.Length; i += 3)
        {
            var b0 = bytes[i];
            var b1 = bytes.At(i + 1);
            var b2 = bytes.At(i + 2);
            var n = b0 << 16 | b1 << 8 | b2;
            var chars = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
            b64 += chars.CharAt(n >> 18 & 63) + chars.CharAt(n >> 12 & 63);
            b64 += i + 1 < bytes.Length ? chars.CharAt(n >> 6 & 63) : "=";
            b64 += i + 2 < bytes.Length ? chars.CharAt(n & 63) : "=";
        }

        return b64;
    }

    internal static string ImageDataUri(byte[] data, string format = null)
    {
        var mime = FormatToMime(format);
        string b64 = ToBase64(data);
        return $"data:{Str(mime)};base64,{Str(b64)}";
    }

    /* Render a floating image at its cell anchor position */
    internal static string ImageToPositionedHtml(Image img)
    {
        var src = ImageDataUri(img.Data, img.Format);
        string alt = !string.IsNullOrEmpty(img.AltText) ? $" alt=\"{Helpers.EscapeXml(img.AltText)}\"" : "";
        string w = IsNonzero(img.Width) ? $"width:{Str(img.Width)}px;" : "max-width:400px;";
        string h = IsNonzero(img.Height) ? $"height:{Str(img.Height)}px;" : "max-height:300px;";
        // Position via data attributes — resolved to CSS in the overlay container
        var fromCol = img.From?.Col ?? 0;
        var fromRow = img.From?.Row ?? 0;
        return $"<img src=\"{Str(src)}\"{Str(alt)} class=\"xl-img\" data-from-col=\"{Str(fromCol)}\" data-from-row=\"{Str(fromRow)}\" style=\"{Str(w)}{Str(h)}border:1px solid #ddd;border-radius:4px\"/>";
    }

    /* Render a cell image inline (for in-cell pictures) */
    internal static string CellImageToHtml(CellImage ci)
    {
        var src = ImageDataUri(ci.Data, ci.Format);
        string alt = !string.IsNullOrEmpty(ci.AltText) ? $" alt=\"{Helpers.EscapeXml(ci.AltText)}\"" : "";
        return $"<img src=\"{Str(src)}\"{Str(alt)} style=\"max-width:100%;max-height:100%;object-fit:contain\"/>";
    }

    internal static string FormatToMime(string fmt = null)
    {
        switch (fmt)
        {
            case "jpeg":
            case "jpg":
                {
                    return "image/jpeg";
                }

            case "gif":
                {
                    return "image/gif";
                }

            case "svg":
                {
                    return "image/svg+xml";
                }

            case "webp":
                {
                    return "image/webp";
                }

            case "bmp":
                {
                    return "image/bmp";
                }

            default:
                {
                    return "image/png";
                }
        }
    }

    /* ─── Math equation rendering (MathML) ────────────────────────────────────── */
    internal static string MathElementToMathML(MathElement el)
    {
        switch (el.Type)
        {
            case "text":
                {
                    var text = Helpers.EscapeXml(el.Text ?? "");
                    // If the text is a known function name or plain text, use <mo> or <mi>
                    if (el.Font == "normal" || Rx("^[a-zA-Z]{2,}$", "").IsMatch(el.Text ?? ""))
                        return $"<mi mathvariant=\"normal\">{Str(text)}</mi>";
                    if (Rx("^[0-9.]+$", "").IsMatch(el.Text ?? ""))
                        return $"<mn>{Str(text)}</mn>";
                    if ((!string.IsNullOrEmpty(el.Text)) && el.Text.Length == 1 && Rx("[+\\-*/=<>±×÷≤≥≠∞∈∉∪∩⊂⊃∧∨¬→←↔∀∃∑∏∫]", "").IsMatch(el.Text))
                        return $"<mo>{Str(text)}</mo>";
                    return $"<mi>{Str(text)}</mi>";
                }

            case "frac":
                {
                    return $"<mfrac><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow></mfrac>";
                }

            case "sup":
                {
                    return $"<msup><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow></msup>";
                }

            case "sub":
                {
                    return $"<msub><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow></msub>";
                }

            case "subSup":
                {
                    return $"<msubsup><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Subscript ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Superscript ?? []).Select(MathElementToMathML).JoinText("")}</mrow></msubsup>";
                }

            case "nary":
                {
                    return $"<munderover><mo>{Helpers.EscapeXml(el.Operator ?? "∑")}</mo><mrow>{(el.Lower ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Upper ?? []).Select(MathElementToMathML).JoinText("")}</mrow></munderover><mrow>{(el.Body ?? []).Select(MathElementToMathML).JoinText("")}</mrow>";
                }

            case "rad":
                {
                    if (el.HideDegree != true && (el.Degree?.Count ?? 0) != 0)
                        return $"<mroot><mrow>{(el.Body ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{el.Degree.Select(MathElementToMathML).JoinText("")}</mrow></mroot>";
                    return $"<msqrt><mrow>{(el.Body ?? []).Select(MathElementToMathML).JoinText("")}</mrow></msqrt>";
                }

            case "delim":
                {
                    return $"<mrow><mo>{Helpers.EscapeXml(el.Open ?? "(")}</mo>{(el.Body ?? []).Select(MathElementToMathML).JoinText("")}<mo>{Helpers.EscapeXml(el.Close ?? ")")}</mo></mrow>";
                }

            case "func":
                {
                    return $"<mrow><mi mathvariant=\"normal\">{(el.Base ?? []).Select((e) => Helpers.EscapeXml(e.Text ?? "")).JoinText("")}</mi><mo>&#x2061;</mo>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow>";
                }

            case "groupChar":
                {
                    return $"<munder><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mo>{Helpers.EscapeXml(el.Operator ?? "⏟")}</mo></munder>";
                }

            case "accent":
                {
                    return $"<mover accent=\"true\"><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mo>{Helpers.EscapeXml(el.Operator ?? "̂")}</mo></mover>";
                }

            case "bar":
                {
                    return $"<mover><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mo>¯</mo></mover>";
                }

            case "limLow":
                {
                    return $"<munder><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow></munder>";
                }

            case "limUpp":
                {
                    return $"<mover><mrow>{(el.Base ?? []).Select(MathElementToMathML).JoinText("")}</mrow><mrow>{(el.Argument ?? []).Select(MathElementToMathML).JoinText("")}</mrow></mover>";
                }

            case "eqArr":
                {
                    return $"<mtable>{(el.Rows ?? []).Select((row) => $"<mtr><mtd>{row.Select(MathElementToMathML).JoinText("")}</mtd></mtr>").JoinText("")}</mtable>";
                }

            case "matrix":
                {
                    return $"<mrow><mo>(</mo><mtable>{(el.Rows ?? []).Select((row) => $"<mtr>{row.Select((c) => $"<mtd>{MathElementToMathML(c)}</mtd>").JoinText("")}</mtr>").JoinText("")}</mtable><mo>)</mo></mrow>";
                }

            default:
                {
                    return !string.IsNullOrEmpty(el.Text) ? $"<mi>{Helpers.EscapeXml(el.Text)}</mi>" : "<mrow></mrow>";
                }
        }
    }

    internal static string MathEquationToMathML(MathEquation eq)
    {
        var size = eq.FontSize ?? 11;
        var font = eq.FontName ?? "Cambria Math";
        return $"<div class=\"xl-math\" data-from-col=\"{Str(eq.From.Col)}\" data-from-row=\"{Str(eq.From.Row)}\" style=\"position:absolute;z-index:2;font-family:'{Helpers.EscapeXml(font)}',serif;font-size:{Str(size)}pt;padding:4px;background:white\"><math xmlns=\"http://www.w3.org/1998/Math/MathML\" display=\"block\"><mrow>{eq.Elements.Select(MathElementToMathML).JoinText("")}</mrow></math></div>";
    }

    /* ─── Form control rendering (positioned with size from anchors) ───────────── */
    internal static string FormControlToPositionedHtml(FormControl fc)
    {
        var fromCol = fc.From.Col;
        var fromRow = fc.From.Row;
        var toCol = fc.To?.Col;
        var toRow = fc.To?.Row;
        string toAttrs = toCol != null && toRow != null ? $" data-to-col=\"{Str(toCol)}\" data-to-row=\"{Str(toRow)}\"" : "";
        string linked = !string.IsNullOrEmpty(fc.LinkedCell) ? $" data-linked-cell=\"{Helpers.EscapeXml(fc.LinkedCell)}\"" : "";
        string inputRange = !string.IsNullOrEmpty(fc.InputRange) ? $" data-input-range=\"{Helpers.EscapeXml(fc.InputRange)}\"" : "";
        string macro = !string.IsNullOrEmpty(fc.Macro) ? $" data-macro=\"{Helpers.EscapeXml(fc.Macro)}\"" : "";
        var inner = "";
        switch (fc.Type)
        {
            case "button":
            case "dialog":
                {
                    inner = $"<button style=\"width:100%;height:100%;padding:4px 12px;font-size:13px;border:1px outset #ccc;background:linear-gradient(180deg,#f8f8f8,#e0e0e0);cursor:pointer;border-radius:3px;white-space:nowrap\"{Str(macro)}>{Helpers.EscapeXml(fc.Text ?? "Button")}</button>";
                    break;
                }

            case "checkBox":
                {
                    string @checked = fc.Checked == "checked" ? " checked" : "";
                    string indeterminate = fc.Checked == "mixed" ? " data-indeterminate=\"true\"" : "";
                    inner = $"<label style=\"font-size:13px;display:inline-flex;align-items:center;gap:4px;width:100%;height:100%;padding:2px 4px;cursor:pointer\"><input type=\"checkbox\"{Str(@checked)}{Str(indeterminate)}{Str(linked)}/> {Helpers.EscapeXml(fc.Text ?? "Checkbox")}</label>";
                    break;
                }

            case "optionButton":
                {
                    string @checked = fc.Checked == "checked" ? " checked" : "";
                    inner = $"<label style=\"font-size:13px;display:inline-flex;align-items:center;gap:4px;width:100%;height:100%;padding:2px 4px;cursor:pointer\"><input type=\"radio\" name=\"group\"{Str(@checked)}{Str(linked)}/> {Helpers.EscapeXml(fc.Text ?? "Option")}</label>";
                    break;
                }

            case "comboBox":
                {
                    var lines = fc.DropLines ?? 8;
                    inner = $"<select style=\"width:100%;height:100%;padding:2px 4px;font-size:13px;border:1px solid #aaa;background:white\"{Str(linked)}{Str(inputRange)} size=\"1\" data-drop-lines=\"{Str(lines)}\"><option>{Helpers.EscapeXml(fc.Text ?? "Select...")}</option></select>";
                    break;
                }

            case "listBox":
                {
                    var size = fc.DropLines ?? 5;
                    var sel = fc.SelType ?? "single";
                    string multi = sel == "multi" || sel == "extend" ? " multiple" : "";
                    inner = $"<select style=\"width:100%;height:100%;padding:2px;font-size:13px;border:1px solid #aaa;background:white\"{Str(linked)}{Str(inputRange)} size=\"{Str(size)}\"{Str(multi)}><option>{Helpers.EscapeXml(fc.Text ?? "Item")}</option></select>";
                    break;
                }

            case "spinner":
                {
                    var min = fc.Min ?? 0;
                    var max = fc.Max ?? 100;
                    var step = fc.Inc ?? 1;
                    var val = fc.Val ?? min;
                    inner = $"<input type=\"number\" value=\"{Str(val)}\" min=\"{Str(min)}\" max=\"{Str(max)}\" step=\"{Str(step)}\" style=\"width:100%;height:100%;padding:2px 4px;font-size:13px;border:1px solid #aaa\"{Str(linked)}/>";
                    break;
                }

            case "scrollBar":
                {
                    var min = fc.Min ?? 0;
                    var max = fc.Max ?? 100;
                    var step = fc.Inc ?? 1;
                    var val = fc.Val ?? min;
                    inner = $"<input type=\"range\" value=\"{Str(val)}\" min=\"{Str(min)}\" max=\"{Str(max)}\" step=\"{Str(step)}\" style=\"width:100%;height:100%\"{Str(linked)}/>";
                    break;
                }

            case "label":
                {
                    inner = $"<span style=\"font-size:13px;display:flex;align-items:center;width:100%;height:100%;padding:2px 4px\">{Helpers.EscapeXml(fc.Text ?? "Label")}</span>";
                    break;
                }

            case "groupBox":
                {
                    inner = $"<fieldset style=\"width:100%;height:100%;padding:8px;border:1px solid #999;font-size:13px;margin:0;box-sizing:border-box\"><legend>{Helpers.EscapeXml(fc.Text ?? "Group")}</legend></fieldset>";
                    break;
                }

            default:
                {
                    inner = $"<span style=\"font-size:13px\">[{Helpers.EscapeXml(fc.Type)}]</span>";
                    break;
                }
        }

        return $"<div class=\"xl-fc\" data-from-col=\"{Str(fromCol)}\" data-from-row=\"{Str(fromRow)}\"{Str(toAttrs)} style=\"position:absolute;overflow:hidden\">{Str(inner)}</div>";
    }

    /* ─── Column letter → 0-based index ───────────────────────────────────────── */
    internal static int ColLetterToIdx(string letter)
    {
        var idx = 0;
        for (int i = 0; i < letter.Length; i++)
        {
            idx = idx * 26 + ((int)letter[i] - 64);
        }

        return idx;
    }

    /* ─── Sparkline data resolver ──────────────────────────────────────────────── */
    internal static List<double> ResolveSparklineData(Worksheet ws, string dataRange)
    {
        List<double> vals = [];
        // Try to parse common range formats like "Sheet1!A2:A10" or "A2:A10"
        string @ref = dataRange.Contains("!") ? dataRange.SplitParts("!").At(1) : dataRange;
        var m = @ref.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
        if (m != null)
        {
            var c1 = ColLetterToIdx(m.At(1));
            var r1 = ParseInt(m.At(2), 10);
            var c2 = ColLetterToIdx(m.At(3));
            var r2 = ParseInt(m.At(4), 10);
            for (int r = r1; r <= r2; r++)
            {
                for (int c = c1; c <= c2; c++)
                {
                    var cell = ws.GetCell(r, c);
                    if (cell?.Value is CellValue.Number(var number))
                        vals.Add(number);
                }
            }
        }

        return vals;
    }

    internal static string FILTER_SCRIPT = "<script>\n(function(){\n  var active = new Map();\n  var popup = null;\n  function closePopup(){ if (popup) popup.remove(); popup = null; }\n  function cellValue(row, col){\n    var cell = row.querySelector('[data-xl-col=\"' + col + '\"]');\n    return cell ? (cell.getAttribute('data-xl-filter-value') || '') : '';\n  }\n  function applyFilters(){\n    var tables = new Set();\n    active.forEach(function(state){ tables.add(state.table); });\n    document.querySelectorAll('table.xl-grid').forEach(function(table){\n      Array.from(table.rows).forEach(function(row){ row.hidden = false; });\n    });\n    tables.forEach(function(table){\n      Array.from(table.rows).forEach(function(row){\n        var rowNo = parseInt(row.getAttribute('data-xl-row') || '0', 10);\n        var visible = true;\n        active.forEach(function(state){\n          if (state.table !== table || rowNo <= state.startRow || rowNo > state.endRow) return;\n          if (!state.values.has(cellValue(row, state.col))) visible = false;\n        });\n        row.hidden = !visible;\n      });\n    });\n    document.querySelectorAll('.xl-filter-button').forEach(function(button){\n      var key = button.getAttribute('data-xl-filter-id') + ':' + button.getAttribute('data-xl-filter-col');\n      button.classList.toggle('active', active.has(key));\n    });\n  }\n  function openPopup(button){\n    closePopup();\n    var table = button.closest('table');\n    if (!table) return;\n    var col = parseInt(button.getAttribute('data-xl-filter-col') || '0', 10);\n    var startRow = parseInt(button.getAttribute('data-xl-filter-start-row') || '0', 10);\n    var endRow = parseInt(button.getAttribute('data-xl-filter-end-row') || '0', 10);\n    var key = button.getAttribute('data-xl-filter-id') + ':' + col;\n    var values = Array.from(new Set(Array.from(table.rows)\n      .filter(function(row){ var n = parseInt(row.getAttribute('data-xl-row') || '0', 10); return n > startRow && n <= endRow; })\n      .map(function(row){ return cellValue(row, col); })))\n      .sort(function(a,b){ return a.localeCompare(b, undefined, {numeric:true, sensitivity:'base'}); });\n    var selected = active.has(key) ? new Set(active.get(key).values) : new Set(values);\n    popup = document.createElement('div');\n    popup.className = 'xl-filter-menu';\n    popup.setAttribute('role', 'dialog');\n    var title = document.createElement('div'); title.className = 'xl-filter-title'; title.textContent = 'Filter values';\n    var search = document.createElement('input'); search.className = 'xl-filter-search'; search.type = 'search'; search.placeholder = 'Search';\n    var allLabel = document.createElement('label'); allLabel.className = 'xl-filter-all';\n    var allBox = document.createElement('input'); allBox.type = 'checkbox'; allBox.checked = selected.size === values.length;\n    allLabel.append(allBox, document.createTextNode(' Select all'));\n    var list = document.createElement('div'); list.className = 'xl-filter-values';\n    values.forEach(function(value){\n      var label = document.createElement('label'); label.dataset.search = value.toLowerCase();\n      var box = document.createElement('input'); box.type = 'checkbox'; box.checked = selected.has(value); box.value = value;\n      var caption = value === '' ? '(Blanks)' : value;\n      label.append(box, document.createTextNode(' ' + caption)); list.append(label);\n    });\n    search.addEventListener('input', function(){\n      var q = search.value.toLowerCase();\n      list.querySelectorAll('label').forEach(function(label){ label.hidden = !label.dataset.search.includes(q); });\n    });\n    allBox.addEventListener('change', function(){ list.querySelectorAll('input').forEach(function(box){ if (!box.closest('label').hidden) box.checked = allBox.checked; }); });\n    list.addEventListener('change', function(){ allBox.checked = Array.from(list.querySelectorAll('input')).every(function(box){ return box.checked; }); });\n    var actions = document.createElement('div'); actions.className = 'xl-filter-actions';\n    var clear = document.createElement('button'); clear.type = 'button'; clear.textContent = 'Clear';\n    var apply = document.createElement('button'); apply.type = 'button'; apply.className = 'primary'; apply.textContent = 'Apply';\n    clear.addEventListener('click', function(){ active.delete(key); applyFilters(); closePopup(); });\n    apply.addEventListener('click', function(){\n      var checked = new Set(Array.from(list.querySelectorAll('input:checked')).map(function(box){ return box.value; }));\n      if (checked.size === values.length) active.delete(key);\n      else active.set(key, {table:table, col:col, startRow:startRow, endRow:endRow, values:checked});\n      applyFilters(); closePopup();\n    });\n    actions.append(clear, apply); popup.append(title, search, allLabel, list, actions); document.body.append(popup);\n    var rect = button.getBoundingClientRect();\n    var left = Math.min(rect.left, window.innerWidth - popup.offsetWidth - 8);\n    popup.style.left = Math.max(8, left) + 'px'; popup.style.top = Math.min(rect.bottom + 3, window.innerHeight - popup.offsetHeight - 8) + 'px';\n    search.focus();\n  }\n  document.addEventListener('click', function(event){\n    var button = event.target.closest && event.target.closest('.xl-filter-button');\n    if (button) { event.preventDefault(); event.stopPropagation(); openPopup(button); return; }\n    if (popup && !popup.contains(event.target)) closePopup();\n  });\n  document.addEventListener('keydown', function(event){ if (event.key === 'Escape') closePopup(); });\n})();\n</script>";
    /* ─── Main worksheet export ────────────────────────────────────────────────── */
    /*
     * Convert a worksheet to an HTML table string with rich formatting.
     */
    public static string WorksheetToHtml(Worksheet ws, HtmlExportOptions options = null)
    {
        options ??= new HtmlExportOptions();
        var mode = options.Mode;
        var includeCellStyles = options.IncludeStyles ?? mode != "basic";
        var includeConditionalFormatting = options.IncludeConditionalFormatting ?? mode != "basic";
        var includeTableStyles = options.IncludeTableStyles ?? mode == "styled" || mode == "interactive";
        var includeAutoFilters = options.IncludeAutoFilters ?? mode == "interactive" || (options.FilterRanges?.Count ?? 0) != 0;
        var stickyHeaders = options.StickyHeaders ?? mode == "interactive";
        var trimEmptyRows = options.TrimEmptyRows ?? mode == "interactive";
        var trimEmptyColumns = options.TrimEmptyColumns ?? mode == "interactive";
        // Evaluate formulas if requested
        if (options.EvaluateFormulas == true)
        {
            new FormulaEngine().CalculateSheet(ws);
        }

        var range = ws.GetUsedRange();
        if (range == null)
        {
            return options.FullDocument != false ? $"<!DOCTYPE html><html><head><title>{Helpers.EscapeXml(options.Title ?? "")}</title></head><body><p>Empty worksheet</p></body></html>" : "<table></table>";
        }

        var parts5 = range;
        var startRow = parts5.StartRow;
        var startCol = parts5.StartCol;
        var endRow = parts5.EndRow;
        var endCol = parts5.EndCol;
        if (trimEmptyRows || trimEmptyColumns)
        {
            var lastContentRow = startRow;
            var lastContentCol = startCol;
            foreach (var item6 in ws.ReadAllCells())
            {
                var row = item6.Row;
                var col = item6.Col;
                var cell = item6.Cell;
                if (cell.Value != null && cell.Value is not CellValue.Text("") || (!string.IsNullOrEmpty(cell.Formula)) || (!string.IsNullOrEmpty(cell.ArrayFormula)) || (cell.RichText?.Count ?? 0) != 0)
                {
                    lastContentRow = Math.Max(lastContentRow, row);
                    lastContentCol = Math.Max(lastContentCol, col);
                }
            }

            if (trimEmptyRows)
                endRow = Math.Min(endRow, lastContentRow);
            if (trimEmptyColumns)
                endCol = Math.Min(endCol, lastContentCol);
        }

        // Print area restriction
        if (options.PrintAreaOnly == true && (!string.IsNullOrEmpty(ws.PrintArea)))
        {
            var pa = ws.PrintArea;
            var m = pa.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
            if (m != null)
            {
                startCol = ColLetterToIdx(m.At(1));
                startRow = ParseInt(m.At(2), 10);
                endCol = ColLetterToIdx(m.At(3));
                endRow = ParseInt(m.At(4), 10);
            }
        }

        var merges = ws.GetMerges();
        var tables = ws.GetTables();
        List<ConditionalFormat> conditionalFormats = includeConditionalFormatting ? ((List<ConditionalFormat>)[.. ws.GetConditionalFormats()]).Sorted((a, b) => (b.Priority ?? 9999) - (a.Priority ?? 9999)) : [];
        List<Sparkline> sparklines = options.IncludeSparklines != false ? ws.GetSparklines() : [];
        var detectedFilterRefs = options.FilterRanges ?? ((List<string>)[..(!string.IsNullOrEmpty(ws.AutoFilter?.Ref) ? new List<string>
        {
            ws.AutoFilter.Ref
        }

        : []), ..tables.Select((table) => table.Ref).ToList()]);
        List<FilterRangeInfo> filterRanges = includeAutoFilters ? ((List<string>)[.. new HashSet<string>(detectedFilterRefs)]).Select((@ref, index) => new FilterRangeInfo { Ref = @ref, Range = ParseHtmlRange(@ref), Id = $"{Str((options.SheetName ?? ws.Name) ?? "sheet")}-{Str(index)}".ReplaceMatch(Rx("[^A-Za-z0-9_-]", "g"), "_") }).Where((item) => item.Range != null).ToList() : [];
        var filterHeaderMap = new Dictionary<string, FilterHeaderMapInfo>();
        foreach (var item in filterRanges)
        {
            for (int c = item.Range.StartCol; c <= item.Range.EndCol; c++)
            {
                var tableInfo = TableForCell(tables, item.Range.StartRow, c);
                var tableColumn = tableInfo?.Table.Columns.At(c - tableInfo.Range.StartCol);
                if (tableColumn?.FilterButton == false)
                    continue;
                filterHeaderMap[$"{Str(item.Range.StartRow)},{Str(c)}"] = new FilterHeaderMapInfo
                {
                    Id = item.Id,
                    Range = item.Range
                };
            }
        }

        // Build sparkline map: "row,col" → Sparkline
        var sparklineMap = new Dictionary<string, Sparkline>();
        foreach (var sp in sparklines)
        {
            var m = sp.Location.MatchGroups(Rx("^([A-Z]+)(\\d+)$", ""));
            if (m != null)
                sparklineMap[$"{Str(ParseInt(m.At(2), 10))},{Str(ColLetterToIdx(m.At(1)))}"] = sp;
        }

        // Collect numeric values per CF sqref for relative evaluation
        var cfValueMap = new Dictionary<ConditionalFormat, List<CellValue>>();
        foreach (var cf in conditionalFormats)
        {
            List<CellValue> vals = [];
            foreach (var cfRange in RangesForSqref(cf.Sqref))
            {
                var boundedEndRow = Math.Min(cfRange.EndRow, endRow);
                for (int r = cfRange.StartRow; r <= boundedEndRow; r++)
                {
                    for (int c = cfRange.StartCol; c <= cfRange.EndCol; c++)
                    {
                        vals.Add(ws.GetCell(r, c).Value);
                    }
                }
            }

            cfValueMap[cf] = vals;
        }

        // Build merge map
        var mergeMap = new Dictionary<string, MergedCellSpan>();
        foreach (var m in merges)
        {
            var rs = m.EndRow - m.StartRow + 1;
            var cs = m.EndCol - m.StartCol + 1;
            mergeMap[$"{Str(m.StartRow)},{Str(m.StartCol)}"] = new MergedCellSpan
            {
                RowSpan = rs,
                ColSpan = cs
            };
            for (int r = m.StartRow; r <= m.EndRow; r++)
            {
                for (int c = m.StartCol; c <= m.EndCol; c++)
                {
                    if (r != m.StartRow || c != m.StartCol)
                        mergeMap[$"{Str(r)},{Str(c)}"] = new MergedCellSpan();
                }
            }
        }

        // Column widths
        List<string> colWidths = [];
        if (options.IncludeColumnWidths != false)
        {
            for (int c = startCol; c <= endCol; c++)
            {
                var def = ws.GetColumn(c);
                if (options.SkipHidden == true && def?.Hidden == true)
                    continue;
                double? w = IsNonzero(def?.Width) ? Round(def.Width.Value * 7.5) : null;
                colWidths.Add(IsNonzero(w) ? $"<col style=\"width:{Str(w)}px\">" : "<col>");
            }
        }

        // Build cell image map: "B2" → CellImage
        var cellImageMap = new Dictionary<string, CellImage>();
        var cellImages = ws?.GetCellImages();
        if (cellImages != null)
        {
            foreach (var ci in cellImages)
            {
                cellImageMap[ci.Cell] = ci;
            }
        }

        List<string> rows = [];
        for (int r = startRow; r <= endRow; r++)
        {
            var rowDef = ws.GetRow(r);
            if (options.SkipHidden == true && rowDef?.Hidden == true)
                continue;
            var sticky = stickyHeaders && filterHeaderMap.Keys.Any((key) => key.StartsWith($"{Str(r)},"));
            var rowAttrs = new List<string>
            {
                $"data-xl-row=\"{Str(r)}\""};
            // OOXML stores row heights in points; CSS pixels are based on 96 dpi.
            if (IsNonzero(rowDef?.Height))
                rowAttrs.Add($"style=\"height:{Str(PointsToCssPixels(rowDef.Height.Value))}px\"");
            if (sticky)
                rowAttrs.Add("class=\"xl-sticky-header\"");
            List<string> cells = [];
            for (int c = startCol; c <= endCol; c++)
            {
                var colDef = ws.GetColumn(c);
                if (options.SkipHidden == true && colDef?.Hidden == true)
                    continue;
                var key = $"{Str(r)},{Str(c)}";
                var merge = mergeMap.GetValueOrDefault(key);
                if (merge?.RowSpan == 0)
                    continue;
                var cell = ws.GetCell(r, c);
                var tableInfo = TableForCell(tables, r, c);
                var tableColumnStyle = tableInfo?.Table.Columns.At(c - tableInfo.Range.StartCol)?.Style;
                var val = "";
                // Cell image (in-cell picture) takes priority
                var cellRef = $"{Helpers.ColIndexToLetter(c)}{Str(r)}";
                var ci = cellImageMap.GetValueOrDefault(cellRef);
                if (ci != null)
                {
                    val = CellImageToHtml(ci);
                }
                else if (cell.RichText != null)
                {
                    val = cell.RichText.Select((run) =>
                    {
                        string s = run.Font != null ? FontToCSS(run.Font) : "";
                        return !string.IsNullOrEmpty(s) ? $"<span style=\"{Str(s)}\">{Helpers.EscapeXml(run.Text)}</span>" : Helpers.EscapeXml(run.Text);
                    }).JoinText("");
                }
                else if (cell.Value != null)
                {
                    var formatted = FormatNumber(cell.Value, NumberFormatForStyle(cell.Style) ?? NumberFormatForStyle(tableColumnStyle));
                    val = Helpers.EscapeXml(formatted);
                }

                // Hyperlink
                if (cell.Hyperlink != null)
                {
                    var href = Helpers.EscapeXml(cell.Hyperlink.Href ?? "");
                    string tip = !string.IsNullOrEmpty(cell.Hyperlink.Tooltip) ? $" title=\"{Helpers.EscapeXml(cell.Hyperlink.Tooltip)}\"" : "";
                    val = $"<a href=\"{Str(href)}\"{Str(tip)} style=\"color:#0563C1;text-decoration:underline\">{Str(val)}</a>";
                }

                // Comment tooltip
                if (cell.Comment != null)
                {
                    string commentText = cell.Comment.RichText != null ? cell.Comment.RichText.Select((run) => run.Text).JoinText("") : cell.Comment.Text;
                    val = $"<span title=\"{Helpers.EscapeXml(commentText)}\" style=\"cursor:help\">{Str(val)}</span>";
                }

                List<string> attrs = [];
                if (merge != null)
                {
                    if (merge.RowSpan > 1)
                        attrs.Add($"rowspan=\"{Str(merge.RowSpan)}\"");
                    if (merge.ColSpan > 1)
                        attrs.Add($"colspan=\"{Str(merge.ColSpan)}\"");
                }

                // Cell style + conditional formatting
                List<string> cssParts = [];
                if (includeTableStyles && tableInfo != null)
                    cssParts.Add(TableStyleToCSS(tableInfo.Table, tableInfo.Range, r, c));
                if (includeTableStyles && tableColumnStyle != null)
                    cssParts.Add(StyleToCSS(tableColumnStyle));
                if (includeCellStyles && cell.Style != null)
                    cssParts.Add(StyleToCSS(cell.Style));
                // Conditional formatting evaluation
                var iconAttr = "";
                foreach (var cf in conditionalFormats)
                {
                    var allVals = cfValueMap.GetValueOrDefault(cf) ?? [];
                    if (!ConditionalFormatApplies(cf, ws, r, c, allVals))
                        continue;
                    if (cf.Style != null)
                        cssParts.Add(StyleToCSS(cf.Style));
                    if (cell.Value is CellValue.Number(var number))
                    {
                        var numericVals = allVals.OfType<CellValue.Number>().Select(n => n.Value).Where(double.IsFinite).ToList();
                        var result = EvaluateConditionalFormats(cf, number, numericVals);
                        if (result.StartsWith("data-icon="))
                        {
                            iconAttr = $" {Str(result)}";
                        }
                        else if (!string.IsNullOrEmpty(result))
                        {
                            cssParts.Add(result);
                        }
                    }
                }

                var css8 = cssParts.Where(part => !string.IsNullOrEmpty(part)).JoinText(";");
                if (!string.IsNullOrEmpty(css8))
                    attrs.Add($"style=\"{Str(css8)}\"");
                attrs.Add($"data-cell=\"{Helpers.ColIndexToLetter(c)}{Str(r)}\"");
                attrs.Add($"data-xl-col=\"{Str(c)}\"");
                attrs.Add($"data-xl-filter-value=\"{Helpers.EscapeXml(Str(cell.Value ?? ""))}\"");
                Alignment cellAlignment = includeCellStyles ? cell.Style?.Alignment : null;
                Alignment tableAlignment = includeTableStyles ? tableColumnStyle?.Alignment : null;
                Alignment rotationAlignment = cellAlignment?.TextRotation != null ? cellAlignment : tableAlignment;
                val = RotatedCellContentHtml(val, rotationAlignment);
                var filterHeader = filterHeaderMap.GetValueOrDefault(key);
                if (filterHeader != null)
                {
                    var boundedEndRow = Math.Min(filterHeader.Range.EndRow, endRow);
                    val += $"<button type=\"button\" class=\"xl-filter-button\" aria-label=\"Filter {Helpers.EscapeXml(Str(cell.Value ?? Helpers.ColIndexToLetter(c)))}\" data-xl-filter-id=\"{Str(filterHeader.Id)}\" data-xl-filter-col=\"{Str(c)}\" data-xl-filter-start-row=\"{Str(filterHeader.Range.StartRow)}\" data-xl-filter-end-row=\"{Str(boundedEndRow)}\" title=\"Filter\">▼</button>";
                }

                // Sparkline — resolve data from dataRange
                var sp = sparklineMap.GetValueOrDefault(key);
                if (sp != null)
                    val += SparklineToSvg(sp, ResolveSparklineData(ws, sp.DataRange));
                string attrStr = attrs.Count != 0 ? " " + attrs.JoinText(" ") : "";
                cells.Add($"<td{Str(attrStr)}{Str(iconAttr)}>{Str(val)}</td>");
            }

            rows.Add($"<tr {rowAttrs.JoinText(" ")}>{cells.JoinText("")}</tr>");
        }

        string colGroup = colWidths.Count != 0 ? $"<colgroup>{colWidths.JoinText("")}</colgroup>" : "";
        var tableHtml = $"<div class=\"xl-sheet-wrapper\" style=\"position:relative;display:inline-block\"><table class=\"xl-grid\" border=\"0\" cellpadding=\"4\" cellspacing=\"0\">\n{Str(colGroup)}\n{rows.JoinText("\n")}\n</table>";
        // Charts — positioned overlays with SVG rendering
        var chartsHtml = "";
        if (options.IncludeCharts != false)
        {
            var charts = ws.GetCharts();
            if (charts.Count != 0)
                chartsHtml = "\n<div class=\"xl-charts\">" + charts.Select((ch) => ChartToHtml(ch, ws)).JoinText("\n") + "</div>";
        }

        // Images — positioned as overlays on a wrapper container
        var imagesHtml = "";
        var images = ws?.GetImages();
        if ((images?.Count ?? 0) != 0)
            imagesHtml = "\n<div class=\"xl-images\">" + images.Select(ImageToPositionedHtml).JoinText("\n") + "</div>";
        // Shapes — positioned overlays with SVG shapes
        var shapesHtml = "";
        var shapes = ws?.GetShapes();
        if ((shapes?.Count ?? 0) != 0)
            shapesHtml = "\n<div class=\"xl-shapes\">" + shapes.Select(ShapeToHtml).JoinText("\n") + "</div>";
        // WordArt — positioned overlays
        var wordArtHtml = "";
        var wordArts = ws?.GetWordArt();
        if ((wordArts?.Count ?? 0) != 0)
            wordArtHtml = "\n<div class=\"xl-wordarts\">" + wordArts.Select(WordArtToHtml).JoinText("\n") + "</div>";
        // Math equations (MathML) — positioned overlays
        var mathHtml = "";
        var mathEqs = ws?.GetMathEquations();
        if ((mathEqs?.Count ?? 0) != 0)
            mathHtml = "\n<div class=\"xl-math-equations\">" + mathEqs.Select(MathEquationToMathML).JoinText("\n") + "</div>";
        // Form controls — positioned overlays with size from anchors
        var formControlsHtml = "";
        var fcs = ws?.GetFormControls();
        if ((fcs?.Count ?? 0) != 0)
            formControlsHtml = "\n<div class=\"xl-form-controls\">" + fcs.Select(FormControlToPositionedHtml).JoinText("\n") + "</div>";
        var extraHtml = chartsHtml + imagesHtml + shapesHtml + wordArtHtml + mathHtml + formControlsHtml;
        var wrapperClose = "</div>";
        if (options.FullDocument == false)
            return tableHtml + extraHtml + wrapperClose;
        var title = Helpers.EscapeXml((options.Title ?? options.SheetName) ?? "Export");
        var css = "<style>\n  * { box-sizing: border-box; }\n  body { --xl-sticky-top: 0px; font-family: 'Segoe UI', Calibri, sans-serif; margin: 20px; background: #f5f6fa; }\n  .xl-sheet-wrapper { position: relative; display: inline-block; }\n  table { border-collapse: collapse; background: white; box-shadow: 0 1px 4px rgba(0,0,0,.1); }\n  td { padding: 4px 8px; border: 1px solid #d4d4d4; vertical-align: bottom; }\n  td[data-icon]::before { content: attr(data-icon); margin-right: 4px; }\n  tr.xl-sticky-header { position: sticky; top: var(--xl-sticky-top); z-index: 4; }\n  tr.xl-sticky-header td { position: relative; height: 30px; padding-right: 34px; white-space: nowrap !important; word-wrap: normal !important; vertical-align: middle !important; }\n  .xl-filter-button { position: absolute; float: none; right: 4px; top: 50%; transform: translateY(-50%); width: 22px; height: 20px; margin: 0; padding: 0; border: 1px solid rgba(0,0,0,.35); border-radius: 2px; background: linear-gradient(#fff,#e7e7e7); color: #4b5563; cursor: pointer; font-size: 10px; line-height: 18px; }\n  .xl-filter-button:hover, .xl-filter-button.active { background: #dbeafe; color: #1d4ed8; }\n  .xl-filter-menu { position: fixed; z-index: 1000; width: 270px; padding: 10px; border: 1px solid #a6a6a6; border-radius: 4px; background: #fff; color: #222; box-shadow: 0 8px 24px rgba(0,0,0,.22); font-size: 13px; }\n  .xl-filter-title { margin-bottom: 8px; font-weight: 600; }\n  .xl-filter-search { width: 100%; margin-bottom: 8px; padding: 6px 8px; border: 1px solid #b7b7b7; border-radius: 3px; }\n  .xl-filter-all { display: block; padding: 4px 2px; border-bottom: 1px solid #e5e7eb; }\n  .xl-filter-values { max-height: 240px; overflow: auto; padding: 4px 0; }\n  .xl-filter-values label { display: block; padding: 3px 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }\n  .xl-filter-actions { display: flex; justify-content: flex-end; gap: 8px; padding-top: 8px; border-top: 1px solid #e5e7eb; }\n  .xl-filter-actions button { padding: 5px 12px; border: 1px solid #9ca3af; border-radius: 3px; background: #fff; cursor: pointer; }\n  .xl-filter-actions button.primary { border-color: #2563eb; background: #2563eb; color: #fff; }\n  .xl-images { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-images .xl-img { pointer-events: auto; position: absolute; z-index: 2; }\n  .xl-charts { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-charts .xl-chart { pointer-events: auto; }\n  .xl-shapes { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-shapes .xl-shape { pointer-events: auto; }\n  .xl-wordarts { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-wordarts .xl-wordart { pointer-events: auto; }\n  .xl-math-equations { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-math-equations .xl-math { pointer-events: auto; }\n  .xl-form-controls { position: absolute; top: 0; left: 0; pointer-events: none; }\n  .xl-form-controls .xl-fc { pointer-events: auto; z-index: 3; }\n  a { color: #0563C1; }\n</style>";
        var positionScript = "<script>\n(function(){\n  document.querySelectorAll('.xl-sheet-wrapper').forEach(function(wrapper){\n    var table = wrapper.querySelector('table');\n    if (!table) return;\n    var startRow = parseInt((table.rows[0] && table.rows[0].cells[0] || {}).getAttribute && table.rows[0].cells[0].getAttribute('data-cell') ? table.rows[0].cells[0].getAttribute('data-cell').replace(/[A-Z]+/,'') : '1', 10) || 1;\n    var startCol = 1;\n    var firstCell = table.rows[0] && table.rows[0].cells[0] ? table.rows[0].cells[0].getAttribute('data-cell') : null;\n    if (firstCell) {\n      var colStr = firstCell.replace(/[0-9]+/g,'');\n      startCol = 0;\n      for (var ci = 0; ci < colStr.length; ci++) startCol = startCol * 26 + (colStr.charCodeAt(ci) - 64);\n    }\n    function cellRect(sheetRow, sheetCol) {\n      var ri = sheetRow - startRow;\n      var colIdx = sheetCol - startCol;\n      if (ri < 0) ri = 0;\n      if (colIdx < 0) colIdx = 0;\n      var tr = table.rows[ri];\n      if (!tr) tr = table.rows[table.rows.length - 1] || table.rows[0];\n      if (!tr) return {x:0, y:0, w:0, h:0};\n      var td = tr.cells[colIdx];\n      if (!td) td = tr.cells[tr.cells.length - 1] || tr.cells[0];\n      if (!td) return {x:0, y:0, w:0, h:0};\n      return {x: td.offsetLeft, y: td.offsetTop, w: td.offsetWidth, h: td.offsetHeight};\n    }\n    wrapper.querySelectorAll('[data-from-col][data-from-row]').forEach(function(el){\n      var fc = parseInt(el.getAttribute('data-from-col'),10);\n      var fr = parseInt(el.getAttribute('data-from-row'),10);\n      var from = cellRect(fr, fc);\n      el.style.left = from.x + 'px';\n      el.style.top = from.y + 'px';\n      var tc = el.getAttribute('data-to-col');\n      var tr2 = el.getAttribute('data-to-row');\n      if (tc !== null && tr2 !== null) {\n        var to = cellRect(parseInt(tr2,10), parseInt(tc,10));\n        var w = to.x + to.w - from.x;\n        var h = to.y + to.h - from.y;\n        if (w > 0) el.style.width = w + 'px';\n        if (h > 0) el.style.height = h + 'px';\n      }\n    });\n  });\n})();\n</script>";
        return $"<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"UTF-8\">\n<title>{Str(title)}</title>\n{Str(css)}\n</head>\n<body>\n{Str(tableHtml)}{Str(extraHtml)}{Str(wrapperClose)}\n{Str(positionScript)}\n{Str(includeAutoFilters ? FILTER_SCRIPT : "")}\n</body>\n</html>";
    }

    /* ─── Multi-sheet workbook export ──────────────────────────────────────────── */
    /*
     * Export an entire workbook as a multi-sheet HTML document with tab navigation.
     */
    public static string WorkbookToHtml(Workbook wb, WorkbookHtmlExportOptions options = null)
    {
        options ??= new WorkbookHtmlExportOptions();
        var sheets = wb.GetSheets();
        var names = wb.GetSheetNames();
        var selected = options.Sheets ?? names;
        var includeTabs = options.IncludeTabs != false;
        var includeAutoFilters = options.IncludeAutoFilters ?? options.Mode == "interactive" || (options.FilterRanges?.Count ?? 0) != 0;
        // Evaluate formulas across workbook if requested
        if (options.EvaluateFormulas == true)
        {
            new FormulaEngine().CalculateWorkbook(wb);
        }

        List<SheetHtmlInfo> sheetHtmls = [];
        for (int i = 0; i < sheets.Count; i++)
        {
            if (!selected.Contains(names.At(i)))
                continue;
            if (sheets.At(i).IsChartSheet)
            {
                // Render chart sheet as SVG chart
                var charts = sheets.At(i).GetCharts();
                if (charts.Count != 0)
                {
                    var chartHtml = ChartToSvg(charts.At(0), sheets.At(i));
                    sheetHtmls.Add(new SheetHtmlInfo { Name = names.At(i), Html = $"<div class=\"xl-sheet-wrapper\" style=\"position:relative;display:inline-block\">{Str(chartHtml)}</div>" });
                }

                continue;
            }

            if (sheets.At(i).IsDialogSheet)
            {
                // Render dialog sheet with form controls
                var fcs = sheets.At(i)?.GetFormControls() ?? [];
                if (fcs.Count != 0)
                {
                    var fcHtml = fcs.Select(FormControlToPositionedHtml).JoinText("\n");
                    sheetHtmls.Add(new SheetHtmlInfo { Name = names.At(i), Html = $"<div class=\"xl-sheet-wrapper\" style=\"position:relative;display:inline-block;min-width:400px;min-height:300px\"><div class=\"xl-form-controls\">{Str(fcHtml)}</div></div>" });
                }
                else
                {
                    sheetHtmls.Add(new SheetHtmlInfo { Name = names.At(i), Html = "<div class=\"xl-sheet-wrapper\"><p>Dialog Sheet</p></div>" });
                }

                continue;
            }

            var html = WorksheetToHtml(sheets.At(i), options with { FullDocument = false, SheetName = names.At(i), EvaluateFormulas = false });
            sheetHtmls.Add(new SheetHtmlInfo { Name = names.At(i), Html = html });
        }

        if (sheetHtmls.Count == 1 && !includeTabs)
        {
            return WorksheetToHtml(sheets.At(0), options with { EvaluateFormulas = false });
        }

        var title = Helpers.EscapeXml(options.Title ?? "Workbook Export");
        var tabs = sheetHtmls.Select((s, i) => $"<button class=\"tab{Str(i == 0 ? " active" : "")}\" onclick=\"switchTab({Str(i)})\">{Helpers.EscapeXml(s.Name)}</button>").JoinText("");
        var panels = sheetHtmls.Select((s, i) => $"<div class=\"panel{Str(i == 0 ? " active" : "")}\" id=\"panel-{Str(i)}\">{Str(s.Html)}</div>").JoinText("\n");
        return $"<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"UTF-8\">\n<title>{Str(title)}</title>\n<style>\n  * {{ box-sizing: border-box; }}\n  body {{ --xl-sticky-top: 0px; font-family: 'Segoe UI', Calibri, sans-serif; margin: 0; background: #f5f6fa; }}\n  .tab-bar {{ display: flex; background: #2b579a; padding: 0 16px; gap: 2px; position: sticky; top: 0; z-index: 10; }}\n  .tab {{ padding: 8px 20px; border: none; background: rgba(255,255,255,.15); color: white; cursor: pointer;\n         font-size: 13px; border-radius: 4px 4px 0 0; margin-top: 4px; transition: background .15s; }}\n  .tab:hover {{ background: rgba(255,255,255,.3); }}\n  .tab.active {{ background: white; color: #2b579a; font-weight: 600; }}\n  .panel {{ display: none; padding: 20px; overflow: auto; }}\n  .panel.active {{ display: block; }}\n  .xl-sheet-wrapper {{ position: relative; display: inline-block; }}\n  table {{ border-collapse: collapse; background: white; box-shadow: 0 1px 4px rgba(0,0,0,.1); }}\n  td {{ padding: 4px 8px; border: 1px solid #d4d4d4; vertical-align: bottom; }}\n  td[data-icon]::before {{ content: attr(data-icon); margin-right: 4px; }}\n  tr.xl-sticky-header {{ position: sticky; top: var(--xl-sticky-top); z-index: 4; }}\n  tr.xl-sticky-header td {{ position: relative; height: 30px; padding-right: 34px; white-space: nowrap !important; word-wrap: normal !important; vertical-align: middle !important; }}\n  .xl-filter-button {{ position: absolute; float: none; right: 4px; top: 50%; transform: translateY(-50%); width: 22px; height: 20px; margin: 0; padding: 0; border: 1px solid rgba(0,0,0,.35); border-radius: 2px; background: linear-gradient(#fff,#e7e7e7); color: #4b5563; cursor: pointer; font-size: 10px; line-height: 18px; }}\n  .xl-filter-button:hover, .xl-filter-button.active {{ background: #dbeafe; color: #1d4ed8; }}\n  .xl-filter-menu {{ position: fixed; z-index: 1000; width: 270px; padding: 10px; border: 1px solid #a6a6a6; border-radius: 4px; background: #fff; color: #222; box-shadow: 0 8px 24px rgba(0,0,0,.22); font-size: 13px; }}\n  .xl-filter-title {{ margin-bottom: 8px; font-weight: 600; }}\n  .xl-filter-search {{ width: 100%; margin-bottom: 8px; padding: 6px 8px; border: 1px solid #b7b7b7; border-radius: 3px; }}\n  .xl-filter-all {{ display: block; padding: 4px 2px; border-bottom: 1px solid #e5e7eb; }}\n  .xl-filter-values {{ max-height: 240px; overflow: auto; padding: 4px 0; }}\n  .xl-filter-values label {{ display: block; padding: 3px 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}\n  .xl-filter-actions {{ display: flex; justify-content: flex-end; gap: 8px; padding-top: 8px; border-top: 1px solid #e5e7eb; }}\n  .xl-filter-actions button {{ padding: 5px 12px; border: 1px solid #9ca3af; border-radius: 3px; background: #fff; cursor: pointer; }}\n  .xl-filter-actions button.primary {{ border-color: #2563eb; background: #2563eb; color: #fff; }}\n  .xl-images {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-images .xl-img {{ pointer-events: auto; position: absolute; z-index: 2; }}\n  .xl-charts {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-charts .xl-chart {{ pointer-events: auto; }}\n  .xl-shapes {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-shapes .xl-shape {{ pointer-events: auto; }}\n  .xl-wordarts {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-wordarts .xl-wordart {{ pointer-events: auto; }}\n  .xl-math-equations {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-math-equations .xl-math {{ pointer-events: auto; }}\n  .xl-form-controls {{ position: absolute; top: 0; left: 0; pointer-events: none; }}\n  .xl-form-controls .xl-fc {{ pointer-events: auto; z-index: 3; }}\n  a {{ color: #0563C1; }}\n</style>\n</head>\n<body>\n{Str(includeTabs ? $"<div class=\"tab-bar\">{Str(tabs)}</div>" : "")}\n{Str(panels)}\n<script>\nfunction switchTab(idx) {{\n  document.querySelectorAll('.tab').forEach((t,i) => t.classList.toggle('active', i===idx));\n  document.querySelectorAll('.panel').forEach((p,i) => p.classList.toggle('active', i===idx));\n  // Re-run positioning after tab switch since hidden panels may have 0 dimensions\n  setTimeout(positionOverlays, 50);\n}}\nfunction positionOverlays() {{\n  document.querySelectorAll('.xl-sheet-wrapper').forEach(function(wrapper){{\n    var table = wrapper.querySelector('table');\n    if (!table) return;\n    var startRow = 1, startCol = 1;\n    var firstCell = table.rows[0] && table.rows[0].cells[0] ? table.rows[0].cells[0].getAttribute('data-cell') : null;\n    if (firstCell) {{\n      startRow = parseInt(firstCell.replace(/[A-Z]+/,''), 10) || 1;\n      var colStr = firstCell.replace(/[0-9]+/g,'');\n      startCol = 0;\n      for (var ci = 0; ci < colStr.length; ci++) startCol = startCol * 26 + (colStr.charCodeAt(ci) - 64);\n    }}\n    function cellRect(sheetRow, sheetCol) {{\n      var ri = sheetRow - startRow;\n      var colIdx = sheetCol - startCol;\n      if (ri < 0) ri = 0;\n      if (colIdx < 0) colIdx = 0;\n      var tr = table.rows[ri];\n      if (!tr) tr = table.rows[table.rows.length - 1] || table.rows[0];\n      if (!tr) return {{x:0, y:0, w:0, h:0}};\n      var td = tr.cells[colIdx];\n      if (!td) td = tr.cells[tr.cells.length - 1] || tr.cells[0];\n      if (!td) return {{x:0, y:0, w:0, h:0}};\n      return {{x: td.offsetLeft, y: td.offsetTop, w: td.offsetWidth, h: td.offsetHeight}};\n    }}\n    wrapper.querySelectorAll('[data-from-col][data-from-row]').forEach(function(el){{\n      var fc = parseInt(el.getAttribute('data-from-col'),10);\n      var fr = parseInt(el.getAttribute('data-from-row'),10);\n      var from = cellRect(fr, fc);\n      el.style.left = from.x + 'px';\n      el.style.top = from.y + 'px';\n      var tc = el.getAttribute('data-to-col');\n      var tr2 = el.getAttribute('data-to-row');\n      if (tc !== null && tr2 !== null) {{\n        var to = cellRect(parseInt(tr2,10), parseInt(tc,10));\n        var w = to.x + to.w - from.x;\n        var h = to.y + to.h - from.y;\n        if (w > 0) el.style.width = w + 'px';\n        if (h > 0) el.style.height = h + 'px';\n      }}\n    }});\n  }});\n}}\npositionOverlays();\n</script>\n{Str(includeAutoFilters ? FILTER_SCRIPT : "")}\n</body>\n</html>";
    }
}

public record FindComparisonResult
{
    public string Left { get; set; }
    public string Op { get; set; }
    public string Right { get; set; }
}

public record TableForCellResult
{
    public Table Table { get; set; }
    public HtmlRange Range { get; set; }
}

public record HtmlSeries
{
    public string Name { get; set; }
    public List<double> Values { get; set; }
    public string Color { get; set; }
}

public record PointInfo
{
    public double X { get; set; }
    public double Y { get; set; }
    public string Name { get; set; }
    public string Color { get; set; }
}

public record FilterRangeInfo
{
    public string Ref { get; set; }
    public HtmlRange Range { get; set; }
    public string Id { get; set; }
}

public record FilterHeaderMapInfo
{
    public string Id { get; set; }
    public HtmlRange Range { get; set; }
}

public record MergedCellSpan
{
    public int RowSpan { get; set; }
    public int ColSpan { get; set; }
}

public record SheetHtmlInfo
{
    public string Name { get; set; }
    public string Html { get; set; }
}
