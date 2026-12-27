// Corresponds to src/styles/StyleRegistry.ts
using static ExcelForge.Conversions;
using static ExcelForge.StyleRegistryFunctions;

namespace ExcelForge;

public static partial class StyleRegistryFunctions
{
    // ─── Built-in number format IDs ───────────────────────────────────────────────
    internal static Dictionary<int, string> BUILTIN_NUMFMT = new Dictionary<int, string>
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
    internal static string ColorXml(string color, string prefix = "rgb")
    {
        if (string.IsNullOrEmpty(color))
            return "";
        if (color.StartsWith("theme:"))
            return $"<color theme=\"{color.SliceRange(6)}\"/>";
        if (color.StartsWith("#"))
            color = "FF" + color.SliceRange(1);
        return $"<color {Str(prefix)}=\"{Str(color)}\"/>";
    }

    /* Emit a color attribute for inline use (font, fill, border) */
    internal static string ColorAttrXml(string tag, string color)
    {
        if (string.IsNullOrEmpty(color))
            return "";
        if (color.StartsWith("theme:"))
        {
            var rest = color.SliceRange(6);
            var tintIdx = rest.IndexOf(":tint:");
            if (tintIdx >= 0)
            {
                var theme = rest.SliceRange(0, tintIdx);
                var tint = rest.SliceRange(tintIdx + 6);
                return $"<{Str(tag)} theme=\"{Str(theme)}\" tint=\"{Str(tint)}\"/>";
            }

            return $"<{Str(tag)} theme=\"{Str(rest)}\"/>";
        }

        string rgb = color.StartsWith("#") ? "FF" + color.SliceRange(1) : color;
        return $"<{Str(tag)} rgb=\"{Str(rgb)}\"/>";
    }

    internal static string FontXml(Font f)
    {
        List<string> parts = [];
        if (f.Bold == true)
            parts.Add("<b/>");
        if (f.Italic == true)
            parts.Add("<i/>");
        if (f.Strike == true)
            parts.Add("<strike/>");
        if ((!string.IsNullOrEmpty(f.Underline)) && f.Underline != "none")
            parts.Add($"<u val=\"{Str(f.Underline)}\"/>");
        if (!string.IsNullOrEmpty(f.VertAlign))
            parts.Add($"<vertAlign val=\"{Str(f.VertAlign)}\"/>");
        if (IsNonzero(f.Size))
            parts.Add($"<sz val=\"{Str(f.Size)}\"/>");
        if (!string.IsNullOrEmpty(f.Color))
            parts.Add(ColorAttrXml("color", f.Color));
        if (!string.IsNullOrEmpty(f.Name))
            parts.Add($"<name val=\"{Helpers.EscapeXml(f.Name)}\"/>");
        if ((f.Family ?? 0) != 0)
            parts.Add($"<family val=\"{Str(f.Family)}\"/>");
        if (!string.IsNullOrEmpty(f.Scheme))
            parts.Add($"<scheme val=\"{Str(f.Scheme)}\"/>");
        if ((f.Charset ?? 0) != 0)
            parts.Add($"<charset val=\"{Str(f.Charset)}\"/>");
        return parts.JoinText("");
    }

    internal static string FillXml(Fill fill)
    {
        if (fill.Type == "pattern")
        {
            var f9 = (PatternFill)fill;
            var fg = ColorAttrXml("fgColor", f9.FgColor);
            var bg = ColorAttrXml("bgColor", f9.BgColor);
            string ptAttr = !string.IsNullOrEmpty(f9.Pattern) ? $" patternType=\"{Str(f9.Pattern)}\"" : "";
            return $"<patternFill{Str(ptAttr)}>{Str(fg)}{Str(bg)}</patternFill>";
        }

        // gradient
        var f = (GradientFill)fill;
        var stops = f.Stops.Select((s) => $"<stop position=\"{Str(s.Position)}\">{ColorAttrXml("color", s.Color)}</stop>").JoinText("");
        var attrs = new List<string>
        {
            !string.IsNullOrEmpty(f.GradientType) ? $"type=\"{Str(f.GradientType)}\"" : "",
            f.Degree != null ? $"degree=\"{Str(f.Degree)}\"" : "",
            f.Left != null ? $"left=\"{Str(f.Left)}\"" : "",
            f.Right != null ? $"right=\"{Str(f.Right)}\"" : "",
            f.Top != null ? $"top=\"{Str(f.Top)}\"" : "",
            f.Bottom != null ? $"bottom=\"{Str(f.Bottom)}\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return $"<gradientFill {Str(attrs)}>{Str(stops)}</gradientFill>";
    }

    internal static string BorderSideXml(string tag, BorderSide s)
    {
        if (s == null)
            return $"<{Str(tag)}/>";
        var color = ColorAttrXml("color", s.Color);
        return !string.IsNullOrEmpty(s.Style) ? $"<{Str(tag)} style=\"{Str(s.Style)}\">{Str(color)}</{Str(tag)}>" : $"<{Str(tag)}/>";
    }

    internal static string BorderXml(Border b)
    {
        var diag = new List<string>
        {
            b.DiagonalUp == true ? "diagonalUp=\"1\"" : "",
            b.DiagonalDown == true ? "diagonalDown=\"1\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return $"<border{Str(!string.IsNullOrEmpty(diag) ? " " + diag : "")}>" + BorderSideXml("left", b.Left) + BorderSideXml("right", b.Right) + BorderSideXml("top", b.Top) + BorderSideXml("bottom", b.Bottom) + BorderSideXml("diagonal", b.Diagonal) + "</border>";
    }

    internal static string AlignmentXml(Alignment a)
    {
        var attrs = new List<string>
        {
            !string.IsNullOrEmpty(a.Horizontal) ? $"horizontal=\"{Str(a.Horizontal)}\"" : "",
            !string.IsNullOrEmpty(a.Vertical) ? $"vertical=\"{Str(a.Vertical)}\"" : "",
            a.WrapText == true ? "wrapText=\"1\"" : "",
            a.ShrinkToFit == true ? "shrinkToFit=\"1\"" : "",
            a.TextRotation != null ? $"textRotation=\"{Str(a.TextRotation)}\"" : "",
            (a.Indent ?? 0) != 0 ? $"indent=\"{Str(a.Indent)}\"" : "",
            a.ReadingOrder != null ? $"readingOrder=\"{Str(a.ReadingOrder)}\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return $"<alignment {Str(attrs)}/>";
    }
}

// ─── StyleRegistry ────────────────────────────────────────────────────────────
public class StyleRegistry
{
    private List<string> Fonts = [];
    private List<string> Fills = [];
    private List<string> Borders = [];
    private Dictionary<string, int> FontIdx = [];
    private Dictionary<string, int> FillIdx = [];
    private Dictionary<string, int> BorderIdx = [];
    private Dictionary<string, int> NumFmts = [];
    private List<string> Xfs = [];
    private Dictionary<string, int> StyleKey = [];
    private List<string> Dxfs = [];
    private int NextNumFmtId = 164;
    // Named/cell styles
    private List<string> CellStyleXfs = [];
    private List<CellStyleNameInfo> CellStyleNames = [];
    public StyleRegistry()
    {
        // Default required entries
        var defFont = FontXml(new Font { Name = "Calibri", Size = 11, Scheme = "minor" });
        Fonts.Add(defFont);
        FontIdx[defFont] = 0;
        var fill0 = FillXml(new PatternFill { Type = "pattern", Pattern = "none" });
        var fill1 = FillXml(new PatternFill { Type = "pattern", Pattern = "gray125" });
        Fills.AddItems(fill0, fill1);
        FillIdx[fill0] = 0;
        FillIdx[fill1] = 1;
        var defBorder = BorderXml(new Border { });
        Borders.Add(defBorder);
        BorderIdx[defBorder] = 0;
        // Default cellStyleXf (Normal style)
        CellStyleXfs.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/>");
        CellStyleNames.Add(new CellStyleNameInfo { Name = "Normal", XfId = 0, BuiltinId = 0 });
        // Default xf (style 0)
        Xfs.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
    }

    /*
   * Register a named cell style (appears in Excel's Cell Styles gallery).
   * Returns the xfId that can be referenced via CellStyle.namedStyleId.
   */
    public int RegisterNamedStyle(string name, CellStyle style, int? builtinId = null)
    {
        var fontId = InternFont(style.Font);
        var fillId = InternFill(style.Fill);
        var borderId = InternBorder(style.Border);
        var numFmtId = InternNumFmt(style.NumberFormat, style.NumFmtId);
        string applyFont = style.Font != null ? " applyFont=\"1\"" : "";
        string applyFill = style.Fill != null ? " applyFill=\"1\"" : "";
        string applyBorder = style.Border != null ? " applyBorder=\"1\"" : "";
        string applyAlignment = style.Alignment != null ? " applyAlignment=\"1\"" : "";
        string applyNumFmt = style.NumberFormat != null || style.NumFmtId != null ? " applyNumberFormat=\"1\"" : "";
        string align = style.Alignment != null ? AlignmentXml(style.Alignment) : "";
        var xml = $"<xf numFmtId=\"{Str(numFmtId)}\" fontId=\"{Str(fontId)}\" fillId=\"{Str(fillId)}\" borderId=\"{Str(borderId)}\"{Str(applyFont)}{Str(applyFill)}{Str(applyBorder)}{Str(applyAlignment)}{Str(applyNumFmt)}>{Str(align)}</xf>";
        CellStyleXfs.Add(xml);
        var xfId = CellStyleXfs.Count - 1;
        CellStyleNames.Add(new CellStyleNameInfo { Name = name, XfId = xfId, BuiltinId = builtinId });
        return xfId;
    }

    private int InternFont(Font f)
    {
        if (f == null)
            return 0;
        var xml = FontXml(f);
        var existing = FontIdx.GetOptional(xml);
        if (existing != null)
            return existing.Value;
        var idx = Fonts.Count;
        Fonts.Add(xml);
        FontIdx[xml] = idx;
        return idx;
    }

    private int InternFill(Fill f)
    {
        if (f == null)
            return 0;
        var xml = FillXml(f);
        var existing = FillIdx.GetOptional(xml);
        if (existing != null)
            return existing.Value;
        var idx = Fills.Count;
        Fills.Add(xml);
        FillIdx[xml] = idx;
        return idx;
    }

    private int InternBorder(Border b)
    {
        if (b == null)
            return 0;
        var xml = BorderXml(b);
        var existing = BorderIdx.GetOptional(xml);
        if (existing != null)
            return existing.Value;
        var idx = Borders.Count;
        Borders.Add(xml);
        BorderIdx[xml] = idx;
        return idx;
    }

    private int InternNumFmt(NumberFormat fmt, int? builtinId = null)
    {
        if (builtinId != null)
            return builtinId.Value;
        if (fmt == null)
            return 0;
        if (NumFmts.ContainsKey(fmt.FormatCode))
            return NumFmts[fmt.FormatCode];
        var id = NextNumFmtId++;
        NumFmts[fmt.FormatCode] = id;
        return id;
    }

    /* Register a CellStyle and return its xf index */
    public int Register(CellStyle style)
    {
        if (style == null)
            return 0;
        var key = Json(style);
        if (StyleKey.ContainsKey(key))
            return StyleKey[key];
        var fontId = InternFont(style.Font);
        var fillId = InternFill(style.Fill);
        var borderId = InternBorder(style.Border);
        var numFmtId = InternNumFmt(style.NumberFormat, style.NumFmtId);
        string applyFont = style.Font != null ? " applyFont=\"1\"" : "";
        string applyFill = style.Fill != null ? " applyFill=\"1\"" : "";
        string applyBorder = style.Border != null ? " applyBorder=\"1\"" : "";
        string applyAlignment = style.Alignment != null ? " applyAlignment=\"1\"" : "";
        string applyNumFmt = style.NumberFormat != null || style.NumFmtId != null ? " applyNumberFormat=\"1\"" : "";
        string applyProtection = style.Locked != null || style.Hidden != null ? " applyProtection=\"1\"" : "";
        string align = style.Alignment != null ? AlignmentXml(style.Alignment) : "";
        string prot = style.Locked != null || style.Hidden != null ? $"<protection{Str(style.Locked != null ? $" locked=\"{Str(style.Locked == true ? "1" : "0")}\"" : "")}{Str(style.Hidden != null ? $" hidden=\"{Str(style.Hidden == true ? "1" : "0")}\"" : "")}/>" : "";
        var xfId = style.NamedStyleId ?? 0;
        var xml = $"<xf numFmtId=\"{Str(numFmtId)}\" fontId=\"{Str(fontId)}\" fillId=\"{Str(fillId)}\" borderId=\"{Str(borderId)}\" xfId=\"{Str(xfId)}\"{Str(applyFont)}{Str(applyFill)}{Str(applyBorder)}{Str(applyAlignment)}{Str(applyNumFmt)}{Str(applyProtection)}>{Str(align)}{Str(prot)}</xf>";
        Xfs.Add(xml);
        var idx = Xfs.Count - 1;
        StyleKey[key] = idx;
        return idx;
    }

    /*
   * Register a differential format (for conditional formatting).
   * Returns the dxfId (0-based index into <dxfs>).
   * Unlike register(), dxf styles are incremental — only the specified
   * attributes are written; omitted ones are inherited from the cell.
   */
    public int RegisterDxf(CellStyle style)
    {
        // OOXML CT_Dxf child order: font, numFmt, fill, alignment, border, protection
        List<string> parts = [];
        if (style.Font != null)
            parts.Add($"<font>{FontXml(style.Font)}</font>");
        if (style.NumberFormat != null)
        {
            var id = InternNumFmt(style.NumberFormat);
            parts.Add($"<numFmt numFmtId=\"{Str(id)}\" formatCode=\"{Helpers.EscapeXml(style.NumberFormat.FormatCode)}\"/>");
        }

        if (style.Fill != null)
            parts.Add($"<fill>{FillXml(style.Fill)}</fill>");
        if (style.Alignment != null)
        {
            parts.Add($"<alignment{Str(!string.IsNullOrEmpty(style.Alignment.Horizontal) ? $" horizontal=\"{Str(style.Alignment.Horizontal)}\"" : "")}{Str(!string.IsNullOrEmpty(style.Alignment.Vertical) ? $" vertical=\"{Str(style.Alignment.Vertical)}\"" : "")}{Str(style.Alignment.WrapText == true ? " wrapText=\"1\"" : "")}{Str(IsNonzero(style.Alignment.TextRotation) ? $" textRotation=\"{Str(style.Alignment.TextRotation)}\"" : "")}/>");
        }

        if (style.Border != null)
            parts.Add(BorderXml(style.Border));
        var xml = parts.JoinText("");
        Dxfs.Add(xml);
        return Dxfs.Count - 1;
    }

    /*
   * Prepend raw dxf XML strings (already wrapped as inner content of <dxf>).
   * Used to preserve original dxf entries (e.g. table dataDxfId references)
   * before new dxfs are registered during re-serialisation.
   */
    public void PrependRawDxfs(List<string> rawInners)
    {
        Dxfs.InsertRange(0, rawInners);
    }

    /* Custom table style definitions */
    private List<TableStyleDefInfo> TableStyleDefs = [];
    /* Register a custom table style with DXF-based formatting per element type. */
    public void RegisterTableStyle(string name, TableStyleDefinition def)
    {
        List<ElementInfo> elements = [];
        if (def.HeaderRow != null)
            elements.Add(new ElementInfo { Type = "headerRow", DxfId = RegisterDxf(def.HeaderRow) });
        if (def.TotalRow != null)
            elements.Add(new ElementInfo { Type = "totalRow", DxfId = RegisterDxf(def.TotalRow) });
        if (def.DataRow1 != null)
            elements.Add(new ElementInfo { Type = "firstRowStripe", DxfId = RegisterDxf(def.DataRow1) });
        if (def.DataRow2 != null)
            elements.Add(new ElementInfo { Type = "secondRowStripe", DxfId = RegisterDxf(def.DataRow2) });
        TableStyleDefs.Add(new TableStyleDefInfo { Name = name, Elements = elements });
    }

    /* Produce styles.xml content */
    public string ToXml()
    {
        string numFmtXml = NumFmts.Count != 0 ? $"<numFmts count=\"{Str(NumFmts.Count)}\">{NumFmts.Select((item1) => { var (fmt, id) = item1; return $"<numFmt numFmtId=\"{Str(id)}\" formatCode=\"{Helpers.EscapeXml(fmt)}\"/>"; }).JoinText("")}</numFmts>" : "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n{Str(numFmtXml)}\n<fonts count=\"{Str(Fonts.Count)}\">{Fonts.Select((f) => $"<font>{Str(f)}</font>").JoinText("")}</fonts>\n<fills count=\"{Str(Fills.Count)}\">{Fills.Select((f) => $"<fill>{Str(f)}</fill>").JoinText("")}</fills>\n<borders count=\"{Str(Borders.Count)}\">{Borders.JoinText("")}</borders>\n<cellStyleXfs count=\"{Str(CellStyleXfs.Count)}\">{CellStyleXfs.JoinText("")}</cellStyleXfs>\n<cellXfs count=\"{Str(Xfs.Count)}\">{Xfs.JoinText("")}</cellXfs>\n<cellStyles count=\"{Str(CellStyleNames.Count)}\">{CellStyleNames.Select((cs) => $"<cellStyle name=\"{Helpers.EscapeXml(cs.Name)}\" xfId=\"{Str(cs.XfId)}\"{Str(cs.BuiltinId != null ? $" builtinId=\"{Str(cs.BuiltinId)}\"" : "")}/>").JoinText("")}</cellStyles>\n{Str(Dxfs.Count != 0 ? $"<dxfs count=\"{Str(Dxfs.Count)}\">{Dxfs.Select((d) => $"<dxf>{Str(d)}</dxf>").JoinText("")}</dxfs>" : "")}\n{Str(TableStyleDefs.Count != 0 ? $"<tableStyles count=\"{Str(TableStyleDefs.Count)}\">{TableStyleDefs.Select((ts) => $"<tableStyle name=\"{Helpers.EscapeXml(ts.Name)}\" count=\"{Str(ts.Elements.Count)}\">{ts.Elements.Select((el) => $"<tableStyleElement type=\"{Str(el.Type)}\" dxfId=\"{Str(el.DxfId)}\"/>").JoinText("")}</tableStyle>").JoinText("")}</tableStyles>" : "")}\n</styleSheet>";
    }
}

public record CellStyleNameInfo
{
    public string Name { get; set; }
    public int XfId { get; set; }
    public int? BuiltinId { get; set; }
}

public record TableStyleDefInfo
{
    public string Name { get; set; }
    public List<ElementInfo> Elements { get; set; }
}

public record ElementInfo
{
    public string Type { get; set; }
    public int DxfId { get; set; }
}
