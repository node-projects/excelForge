// Corresponds to src/features/PdfModule.ts
using static ExcelForge.Conversions;
using static ExcelForge.PdfModule;

namespace ExcelForge;

// ── Pagination ────────────────────────────────────────────────────────────
public record PageDef
{
    public int RowStart { get; set; }
    public int RowEnd { get; set; }
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/*  Public Types                                                              */
/* ═══════════════════════════════════════════════════════════════════════════ */
public record PdfExportOptions
{
    /* Paper size (default 'a4') */
    public string PaperSize { get; set; }
    /* Page orientation (default 'portrait') */
    public string Orientation { get; set; }
    /* Margins in inches (default 0.75 all around) */
    public PdfExportOptionsMarginInfo Margins { get; set; }
    /* Scale content (0.1–2.0, default 1.0) */
    public double? Scale { get; set; }
    /* Automatically scale to fit content width on page (default true) */
    public bool? FitToWidth { get; set; }
    /* Draw cell grid lines (default true) */
    public bool? GridLines { get; set; }
    /* Print row/column headings (default false) */
    public bool? Headings { get; set; }
    /* Restrict output to the worksheet's print area */
    public bool? PrintAreaOnly { get; set; }
    /* Skip hidden rows and columns */
    public bool? SkipHidden { get; set; }
    /* Repeat header rows on each page (number of rows from top, default 0) */
    public int? RepeatRows { get; set; }
    /* Header text (center of top margin).  Use &P for page number, &N for total pages */
    public string HeaderText { get; set; }
    /* Footer text (center of bottom margin).  Use &P for page number, &N for total pages */
    public string FooterText { get; set; }
    /* PDF document title metadata */
    public string Title { get; set; }
    /* PDF document author metadata */
    public string Author { get; set; }
    /* Default font size in points when cell has no explicit size (default 10) */
    public double? DefaultFontSize { get; set; }
    /* Evaluate formulas before export so calculated cells have values (default false) */
    public bool? EvaluateFormulas { get; set; }
}

public record PdfWorkbookOptions : PdfExportOptions
{
    /* Export specific sheets by name (default all) */
    public List<string> Sheets { get; set; }
}

public static partial class PdfModule
{
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Constants                                                                 */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /* Paper sizes in points (1 inch = 72pt) – [width, height] in portrait */
    internal static Dictionary<string, List<double>> PAPER_SIZES = new Dictionary<string, List<double>>
    {
        ["letter"] = new List<double>
        {
            612,
            792
        },
        ["legal"] = new List<double>
        {
            612,
            1008
        },
        ["a4"] = new List<double>
        {
            595.28,
            841.89
        },
        ["a3"] = new List<double>
        {
            841.89,
            1190.55
        },
        ["tabloid"] = new List<double>
        {
            792,
            1224
        }
    };
    /* Theme color defaults (Office standard) */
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
    /* ══ Helvetica font metrics (char widths at 1000 units/em, ASCII 32–126) ═══ */
    internal static List<double> HELV = new List<double>
    {
        278,
        278,
        355,
        556,
        556,
        889,
        667,
        191,
        333,
        333,
        389,
        584,
        278,
        333,
        278,
        278,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        278,
        278,
        584,
        584,
        584,
        556,
        1015,
        667,
        667,
        722,
        722,
        667,
        611,
        778,
        722,
        278,
        500,
        667,
        556,
        833,
        722,
        778,
        667,
        778,
        722,
        667,
        611,
        722,
        667,
        944,
        667,
        667,
        611,
        278,
        278,
        278,
        469,
        556,
        333,
        556,
        556,
        500,
        556,
        556,
        278,
        556,
        556,
        222,
        222,
        500,
        222,
        833,
        556,
        556,
        556,
        556,
        333,
        500,
        278,
        556,
        500,
        722,
        500,
        500,
        500,
        334,
        260,
        334,
        584
    };
    internal static List<double> HELV_B = new List<double>
    {
        278,
        333,
        474,
        556,
        556,
        889,
        722,
        238,
        333,
        333,
        389,
        584,
        278,
        333,
        278,
        278,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        556,
        333,
        333,
        584,
        584,
        584,
        611,
        975,
        722,
        722,
        722,
        722,
        667,
        611,
        778,
        722,
        278,
        556,
        722,
        611,
        833,
        722,
        778,
        667,
        778,
        722,
        667,
        611,
        722,
        667,
        944,
        667,
        667,
        611,
        333,
        278,
        333,
        584,
        556,
        333,
        556,
        611,
        556,
        611,
        556,
        333,
        611,
        611,
        278,
        278,
        556,
        278,
        889,
        611,
        611,
        611,
        611,
        389,
        556,
        333,
        611,
        556,
        778,
        556,
        556,
        500,
        389,
        280,
        389,
        584
    };
    /* Measure text width in points for a given font size using Helvetica metrics */
    internal static double TextWidthPt(string text, double fontSize, bool bold)
    {
        List<double> tbl = bold ? HELV_B : HELV;
        double w = 0;
        for (int i = 0; i < text.Length; i++)
        {
            var code = (int)text[i];
            w += code >= 32 && code <= 126 ? tbl.At(code - 32) : 500;
        }

        return w / (double)1000 * fontSize;
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Color helpers                                                             */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static string ColorToHex(string c)
    {
        if (string.IsNullOrEmpty(c))
            return "";
        if (c.StartsWith("#"))
            return c;
        if (c.StartsWith("theme:"))
        {
            var idx = ParseInt(c.SliceRange(6), 10);
            return THEME_COLORS.At(idx) ?? "#000000";
        }

        // AARRGGBB → #RRGGBB
        if (c.Length == 8 && !c.StartsWith("#"))
            return "#" + c.SliceRange(2);
        return "#" + c;
    }

    /* Parse hex color to PDF RGB triplet (0–1 range) */
    internal static List<double> HexToRgb(string hex)
    {
        var h = hex.ReplaceMatch("#", "");
        return new List<double>
        {
            ParseInt(h.SliceRange(0, 2), 16) / (double)255,
            ParseInt(h.SliceRange(2, 4), 16) / (double)255,
            ParseInt(h.SliceRange(4, 6), 16) / (double)255
        };
    }

    internal static List<double> ColorRgb(string c)
    {
        var h = ColorToHex(c);
        return !string.IsNullOrEmpty(h) ? HexToRgb(h) : null;
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Number formatting (subset from HtmlModule)                                */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static string FormatNumber(CellValue value, string fmt)
    {
        if (value == null)
            return "";
        if (string.IsNullOrEmpty(fmt) || fmt == "General")
            return Str(value);
        double num = value is CellValue.Number(var d) ? d : ParseFloat(Str(value));
        if (double.IsNaN(num))
            return Str(value);
        if (fmt.Contains("%"))
        {
            var decimals = (fmt.MatchGroups(Rx("0\\.(0+)%", "")) ?? []).At(1)?.Length ?? 0;
            return ToFixed(num * 100, decimals) + "%";
        }

        var currMatch = fmt.MatchGroups(Rx("[$€£¥]|\"CHF\"", ""));
        if (currMatch != null)
        {
            var sym = currMatch.At(0).ReplaceMatch(Rx("\"", "g"), "");
            var decimals = (fmt.MatchGroups(Rx("\\.(0+)", "")) ?? []).At(1)?.Length ?? 2;
            var formatted = ToFixed(Math.Abs(num), decimals).ReplaceMatch(Rx("\\B(?=(\\d{3})+(?!\\d))", "g"), ",");
            if (fmt.IndexOf(currMatch.At(0)) < fmt.IndexOf("0"))
                return Str(num < 0 ? "-" : "") + sym + formatted;
            return Str(num < 0 ? "-" : "") + formatted + " " + sym;
        }

        if (fmt.Contains("#,##0") || fmt.Contains("#,###"))
        {
            var decimals = (fmt.MatchGroups(Rx("\\.(0+)", "")) ?? []).At(1)?.Length ?? 0;
            return ToFixed(num, decimals).ReplaceMatch(Rx("\\B(?=(\\d{3})+(?!\\d))", "g"), ",");
        }

        var fixedMatch = fmt.MatchGroups(Rx("^0\\.(0+)$", ""));
        if (fixedMatch != null)
            return ToFixed(num, fixedMatch.At(1).Length);
        if (Rx("[ymdh]", "i").IsMatch(fmt))
            return FormatDate(num, fmt);
        if (Rx("0\\.0+E\\+0+", "i").IsMatch(fmt))
        {
            var decimals = (fmt.MatchGroups(Rx("0\\.(0+)", "")) ?? []).At(1)?.Length ?? 2;
            return ToExponential(num, decimals).ToUpperInvariant();
        }

        return Str(value);
    }

    internal static string FormatDate(double serial, string fmt)
    {
        var epoch = MakeDate(1899, 11, 30);
        var d = MakeDate(Milliseconds(epoch) + serial * 86400000);
        var Y = d.ToLocalTime().Year;
        var M = d.ToLocalTime().Month - 1 + 1;
        var D = d.ToLocalTime().Day;
        var h = d.ToLocalTime().Hour;
        var m = d.ToLocalTime().Minute;
        var s = d.ToLocalTime().Second;
        return fmt.ReplaceMatch(Rx("yyyy", "gi"), Str(Y)).ReplaceMatch(Rx("yy", "gi"), Str(Y).SliceRange(-2)).ReplaceMatch(Rx("mmmm", "gi"), d.ToLocalTime().ToString("MMMM", Invariant)).ReplaceMatch(Rx("mmm", "gi"), d.ToLocalTime().ToString("MMM", Invariant)).ReplaceMatch(Rx("mm", "gi"), Str(M).PadLeft(2, "0"[0])).ReplaceMatch(Rx("m", "gi"), Str(M)).ReplaceMatch(Rx("dd", "gi"), Str(D).PadLeft(2, "0"[0])).ReplaceMatch(Rx("d", "gi"), Str(D)).ReplaceMatch(Rx("hh", "gi"), Str(h).PadLeft(2, "0"[0])).ReplaceMatch(Rx("h", "gi"), Str(h)).ReplaceMatch(Rx("ss", "gi"), Str(s).PadLeft(2, "0"[0])).ReplaceMatch(Rx("nn|MM", "g"), Str(m).PadLeft(2, "0"[0]));
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  PDF string/stream helpers                                                 */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /* Escape text for a PDF literal string: ( ) \ → escaped */
    internal static string PdfStr(string s)
    {
        return s.ReplaceMatch(Rx("\\\\", "g"), "\\\\").ReplaceMatch(Rx("\\(", "g"), "\\(").ReplaceMatch(Rx("\\)", "g"), "\\)");
    }

    /* Encode a JS string to WinAnsiEncoding bytes for PDF text operators */
    internal static byte[] EncodeWinAnsi(string s)
    {
        var @out = new byte[s.Length];
        for (int i = 0; i < s.Length; i++)
        {
            var code = (int)s[i];
            @out[i] = (byte)(code < 256 ? code : 63);
        }

        return @out;
    }

    /* Format a number for PDF operators (compact, no trailing zeros) */
    internal static string N(double v)
    {
        return Str(ToNumber(ToFixed(v, 4))) + "";
    }

    internal static Encoding _enc = Encoding.UTF8;
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/*  Low-level PDF Document Builder                                            */
/* ═══════════════════════════════════════════════════════════════════════════ */
public class PdfDoc
{
    private List<string> Objects = new List<string>
    {
        null
    };
    private List<byte[]> Streams = new List<byte[]>
    {
        null
    };
    /* Allocate an object ID (1-based) for forward references */
    public int Alloc()
    {
        Objects.Add(null);
        Streams.Add(null);
        return Objects.Count - 1;
    }

    /* Define a previously allocated or new object */
    public void Set(int id, string dict, byte[] stream = null)
    {
        while (Objects.Count <= id)
        {
            Objects.Add(null);
            Streams.Add(null);
        }

        Objects[id] = dict;
        Streams[id] = stream;
    }

    /* Add a new object and return its ID */
    public int Add(string dict, byte[] stream = null)
    {
        var id = Alloc();
        Set(id, dict, stream);
        return id;
    }

    /* Add a deflate-compressed stream object (zlib-wrapped for PDF /FlateDecode) */
    public int AddDeflated(string dict, byte[] data)
    {
        var raw = Zip.DeflateRaw(data, 6);
        // PDF /FlateDecode expects zlib format: 2-byte header + raw deflate + 4-byte Adler32
        var zlib = new byte[(2 + raw.Length + 4)];
        zlib[0] = (byte)120;
        zlib[1] = (byte)156;
        raw.CopyTo(zlib, 2);
        // Compute Adler32 of the original uncompressed data
        int a = 1;
        int b = 0;
        for (int i = 0; i < data.Length; i++)
        {
            a = (a + data[i]) % 65521;
            b = (b + a) % 65521;
        }

        var adler = (b << 16 | a) >>> 0;
        var off = 2 + raw.Length;
        zlib[off] = (byte)(adler >>> 24 & 255);
        zlib[off + 1] = (byte)(adler >>> 16 & 255);
        zlib[off + 2] = (byte)(adler >>> 8 & 255);
        zlib[off + 3] = (byte)(adler & 255);
        var full = $"{Str(dict)}/Filter/FlateDecode/Length {Str(zlib.Length)}>>";
        return Add(full, zlib);
    }

    /* Build the complete PDF file as Uint8Array */
    public byte[] Build(int rootId, int? infoId = null)
    {
        List<byte[]> parts = new List<byte[]>
        {
        };
        void push(string s)
        {
            parts.Add(_enc.GetBytes(s));
        }

        void pushRaw(byte[] b)
        {
            parts.Add(b);
        }

        // Header
        push("%PDF-1.4\n%âãÏÓ\n");
        // Calculate byte offsets
        var offset = 0;
        var offsets = new int[Objects.Count];
        // Pre-pass: compute header length
        foreach (var p in parts)
        {
            offset += p.Length;
        }

        List<List<byte[]>> objParts = new List<List<byte[]>>
        {
        };
        for (int i = 1; i < Objects.Count; i++)
        {
            var dict = Objects.At(i);
            if (string.IsNullOrEmpty(dict))
                continue;
            List<byte[]> subParts = new List<byte[]>
            {
            };
            var stream = Streams[i];
            offsets[i] = offset;
            var header = $"{Str(i)} 0 obj\n";
            subParts.Add(_enc.GetBytes(header));
            offset += header.Length;
            if (stream != null)
            {
                var dictLine = dict + "\nstream\n";
                subParts.Add(_enc.GetBytes(dictLine));
                offset += dictLine.Length;
                subParts.Add(stream);
                offset += stream.Length;
                var tail = "\nendstream\nendobj\n";
                subParts.Add(_enc.GetBytes(tail));
                offset += tail.Length;
            }
            else
            {
                var body = dict + "\nendobj\n";
                subParts.Add(_enc.GetBytes(body));
                offset += body.Length;
            }

            objParts.Add(subParts);
        }

        // Write objects
        foreach (var sp in objParts)
        {
            foreach (var p in sp)
            {
                pushRaw(p);
            }
        }

        // Cross-reference table
        var xrefOffset = offset;
        push($"xref\n0 {Str(Objects.Count)}\n");
        push("0000000000 65535 f \n");
        for (int i = 1; i < Objects.Count; i++)
        {
            push($"{Str(offsets.At(i)).PadLeft(10, "0"[0])} 00000 n \n");
        }

        // Trailer
        push($"trailer\n<</Size {Str(Objects.Count)}/Root {Str(rootId)} 0 R");
        if ((infoId ?? 0) != 0)
            push($"/Info {Str(infoId)} 0 R");
        push($">>\nstartxref\n{Str(xrefOffset)}\n%%EOF\n");
        // Combine
        int total = 0;
        foreach (var p in parts)
        {
            total += p.Length;
        }

        var result = new byte[total];
        var pos = 0;
        foreach (var p in parts)
        {
            p.CopyTo(result, pos);
            pos += p.Length;
        }

        return result;
    }
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/*  Content stream builder — generates PDF drawing operators                  */
/* ═══════════════════════════════════════════════════════════════════════════ */
public class StreamBuilder
{
    private List<string> _parts = [];
    /* Emit a raw PDF operator string */
    public StreamBuilder Raw(string s)
    {
        _parts.Add(s);
        return this;
    }

    /* Save graphics state */
    public StreamBuilder Gsave()
    {
        _parts.Add("q");
        return this;
    }

    /* Restore graphics state */
    public StreamBuilder Grestore()
    {
        _parts.Add("Q");
        return this;
    }

    /* Set fill color (RGB 0–1) */
    public StreamBuilder FillColor(double r, double g, double b)
    {
        _parts.Add($"{N(r)} {N(g)} {N(b)} rg");
        return this;
    }

    /* Set stroke color */
    public StreamBuilder StrokeColor(double r, double g, double b)
    {
        _parts.Add($"{N(r)} {N(g)} {N(b)} RG");
        return this;
    }

    /* Set line width */
    public StreamBuilder LineWidth(double w)
    {
        _parts.Add($"{N(w)} w");
        return this;
    }

    /* Set dash pattern */
    public StreamBuilder Dash(List<double> pattern, double phase)
    {
        _parts.Add($"[{pattern.Select(N).JoinText(" ")}] {N(phase)} d");
        return this;
    }

    /* No dash (solid) */
    public StreamBuilder NoDash()
    {
        _parts.Add("[] 0 d");
        return this;
    }

    /* Draw a filled rectangle */
    public StreamBuilder FillRect(double x, double y, double w, double h)
    {
        _parts.Add($"{N(x)} {N(y)} {N(w)} {N(h)} re f");
        return this;
    }

    /* Draw a stroked rectangle */
    public StreamBuilder StrokeRect(double x, double y, double w, double h)
    {
        _parts.Add($"{N(x)} {N(y)} {N(w)} {N(h)} re S");
        return this;
    }

    /* Draw a line */
    public StreamBuilder Line(double x1, double y1, double x2, double y2)
    {
        _parts.Add($"{N(x1)} {N(y1)} m {N(x2)} {N(y2)} l S");
        return this;
    }

    /* Begin text block */
    public StreamBuilder BeginText()
    {
        _parts.Add("BT");
        return this;
    }

    /* End text block */
    public StreamBuilder EndText()
    {
        _parts.Add("ET");
        return this;
    }

    /* Set font */
    public StreamBuilder Font(string name, double size)
    {
        _parts.Add($"/{Str(name)} {N(size)} Tf");
        return this;
    }

    /* Set text position */
    public StreamBuilder TextPos(double x, double y)
    {
        _parts.Add($"{N(x)} {N(y)} Td");
        return this;
    }

    /* Show text string */
    public StreamBuilder ShowText(string s)
    {
        _parts.Add($"({PdfStr(s)}) Tj");
        return this;
    }

    /* Draw an image XObject */
    public StreamBuilder DrawImage(string name, double x, double y, double w, double h)
    {
        Gsave();
        _parts.Add($"{N(w)} 0 0 {N(h)} {N(x)} {N(y)} cm");
        _parts.Add($"/{Str(name)} Do");
        Grestore();
        return this;
    }

    /* Clip to rectangle */
    public StreamBuilder ClipRect(double x, double y, double w, double h)
    {
        _parts.Add($"{N(x)} {N(y)} {N(w)} {N(h)} re W n");
        return this;
    }

    public byte[] ToBytes()
    {
        return _enc.GetBytes(_parts.JoinText("\n") + "\n");
    }
}

public static partial class PdfModule
{
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Border style mapping                                                      */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static double BorderWidth(string style)
    {
        if (string.IsNullOrEmpty(style))
            return 0;
        Dictionary<string, double> map = new Dictionary<string, double>
        {
            ["thin"] = 0.5,
            ["medium"] = 1,
            ["thick"] = 1.5,
            ["dashed"] = 0.5,
            ["dotted"] = 0.5,
            ["double"] = 1.5,
            ["hair"] = 0.25,
            ["mediumDashed"] = 1,
            ["dashDot"] = 0.5,
            ["mediumDashDot"] = 1,
            ["dashDotDot"] = 0.5,
            ["mediumDashDotDot"] = 1,
            ["slantDashDot"] = 1
        };
        return map.GetOptional(style) ?? 0.5;
    }

    internal static List<double> BorderDash(string style)
    {
        if (string.IsNullOrEmpty(style))
            return null;
        Dictionary<string, List<double>> map = new Dictionary<string, List<double>>
        {
            ["dashed"] = new List<double>
            {
                3,
                2
            },
            ["dotted"] = new List<double>
            {
                1,
                1
            },
            ["mediumDashed"] = new List<double>
            {
                4,
                2
            },
            ["dashDot"] = new List<double>
            {
                3,
                1,
                1,
                1
            },
            ["mediumDashDot"] = new List<double>
            {
                4,
                1,
                1,
                1
            },
            ["dashDotDot"] = new List<double>
            {
                3,
                1,
                1,
                1,
                1,
                1
            },
            ["mediumDashDotDot"] = new List<double>
            {
                4,
                1,
                1,
                1,
                1,
                1
            },
            ["slantDashDot"] = new List<double>
            {
                4,
                1,
                2,
                1
            }
        };
        return map.GetValueOrDefault(style);
    }
}

/* ═══════════════════════════════════════════════════════════════════════════ */
/*  Image helpers                                                             */
/* ═══════════════════════════════════════════════════════════════════════════ */
public record PdfImage
{
    public int Id { get; set; }
    public string Name { get; set; }
    public double Width { get; set; }
    public double Height { get; set; }
}

public static partial class PdfModule
{
    /* Parse JPEG to get dimensions and return raw JPEG bytes for DCTDecode */
    internal static ParseJpegResult ParseJpeg(byte[] data)
    {
        if (data[0] != 255 || data[1] != 216)
            return null;
        var pos = 2;
        while (pos < data.Length - 1)
        {
            if (data[pos] != 255)
                break;
            var marker = data[pos + 1];
            if (marker == 217)
                break;
            if (marker == 218)
                break;
            var len = data[pos + 2] << 8 | data[pos + 3];
            // SOF markers: C0, C1, C2
            if (marker == 192 || marker == 193 || marker == 194)
            {
                var height = data[pos + 5] << 8 | data[pos + 6];
                var width = data[pos + 7] << 8 | data[pos + 8];
                return new ParseJpegResult
                {
                    Width = width,
                    Height = height
                };
            }

            pos += 2 + len;
        }

        return null;
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Main export: worksheetToPdf                                               */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*
     * Convert a worksheet to a PDF document (Uint8Array).
     *
     * Renders the cell grid with styles, borders, fills, merged cells,
     * number formatting, images, and automatic pagination.
     */
    public static byte[] WorksheetToPdf(Worksheet ws, PdfExportOptions options = null)
    {
        options ??= new PdfExportOptions();
        var range = ws.GetUsedRange();
        if (range == null)
            return EmptyPdf(options);
        var parts1 = range;
        var startRow = parts1.StartRow;
        var startCol = parts1.StartCol;
        var endRow = parts1.EndRow;
        var endCol = parts1.EndCol;
        // Print area restriction
        if (options.PrintAreaOnly == true && (!string.IsNullOrEmpty(ws.PrintArea)))
        {
            var m = ws.PrintArea.MatchGroups(Rx("^'?[^']*'?!?\\$?([A-Z]+)\\$?(\\d+):\\$?([A-Z]+)\\$?(\\d+)$", ""));
            if (m != null)
            {
                startCol = Helpers.ColLetterToIndex(m.At(1));
                startRow = ParseInt(m.At(2), 10);
                endCol = Helpers.ColLetterToIndex(m.At(3));
                endRow = ParseInt(m.At(4), 10);
            }
        }

        // Use worksheet page setup if available
        var wsSetup = ws.PageSetup;
        var wsMargins = ws.PageMargins;
        var paperKey = options.PaperSize ?? ((wsSetup?.PaperSize ?? 0) != 0 ? PaperSizeToKey(wsSetup.PaperSize.Value) : "a4");
        var orientation = (options.Orientation ?? wsSetup?.Orientation) ?? "portrait";
        var parts2 = PAPER_SIZES.GetValueOrDefault(paperKey) ?? PAPER_SIZES["a4"];
        var pw = parts2.At(0);
        var ph = parts2.At(1);
        double pageW = orientation == "landscape" ? ph : pw;
        double pageH = orientation == "landscape" ? pw : ph;
        var mar = new MarInfo
        {
            Top = ((options.Margins?.Top ?? wsMargins?.Top) ?? 0.75) * 72,
            Bottom = ((options.Margins?.Bottom ?? wsMargins?.Bottom) ?? 0.75) * 72,
            Left = ((options.Margins?.Left ?? wsMargins?.Left) ?? 0.7) * 72,
            Right = ((options.Margins?.Right ?? wsMargins?.Right) ?? 0.7) * 72
        };
        var contentW = pageW - mar.Left - mar.Right;
        var contentH = pageH - mar.Top - mar.Bottom;
        var defaultFontSize = options.DefaultFontSize ?? 10;
        var drawGridLines = options.GridLines != false;
        var drawHeadings = options.Headings == true;
        var repeatRows = options.RepeatRows ?? 0;
        var headerText = options.HeaderText ?? ws.HeaderFooter?.OddHeader;
        var footerText = options.FooterText ?? ws.HeaderFooter?.OddFooter;
        // ── Gather column widths (in points) ─────────────────────────────────────
        double headingWidth = drawHeadings ? 30 : 0;
        List<int> cols = [];
        List<double> colWidthsPt = [];
        for (int c = startCol; c <= endCol; c++)
        {
            var def = ws.GetColumn(c);
            if (options.SkipHidden == true && def?.Hidden == true)
                continue;
            cols.Add(c);
            // Excel default width ≈ 8.43 characters ≈ 64px ≈ 48pt
            double w = IsNonzero(def?.Width) ? def.Width.Value * 6 : 48;
            colWidthsPt.Add(w);
        }

        // ── Calculate scale factor ───────────────────────────────────────────────
        var totalGridW = colWidthsPt.Aggregate(0d, (a, b) => a + b) + headingWidth;
        var scale = options.Scale ?? 1;
        if (options.FitToWidth != false && totalGridW * scale > contentW)
        {
            scale = contentW / (double)totalGridW;
        }

        scale = Math.Max(0.1, Math.Min(2, scale));
        // ── Gather row heights (in points) ───────────────────────────────────────
        List<int> rows = [];
        List<double> rowHeightsPt = [];
        for (int r = startRow; r <= endRow; r++)
        {
            var def = ws.GetRow(r);
            if (options.SkipHidden == true && def?.Hidden == true)
                continue;
            rows.Add(r);
            var h = def?.Height ?? defaultFontSize + 6;
            rowHeightsPt.Add(h);
        }

        // ── Build merge map ──────────────────────────────────────────────────────
        var merges = ws.GetMerges();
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

        // ── Build sparkline map (row,col → Sparkline) ─────────────────────────────
        var sparklineMap = new Dictionary<string, Sparkline>();
        var sparklines = ws?.GetSparklines() ?? [];
        foreach (var sp in sparklines)
        {
            var lm = sp.Location.MatchGroups(Rx("^([A-Z]+)(\\d+)$", ""));
            if (lm != null)
                sparklineMap[$"{Str(ParseInt(lm.At(2), 10))},{Str(Helpers.ColLetterToIndex(lm.At(1)))}"] = sp;
        }

        // ── Build cell image map ──────────────────────────────────────────────────
        var cellImageMap = new Dictionary<string, CellImage>();
        var cellImages = ws?.GetCellImages() ?? [];
        foreach (var ci in cellImages)
        {
            cellImageMap[ci.Cell] = ci;
        }

        // ── Evaluate formulas if requested ────────────────────────────────────────
        if (options.EvaluateFormulas == true)
        {
            new FormulaEngine().CalculateSheet(ws);
        }

        // ── Collect row breaks ────────────────────────────────────────────────────
        var rowBreakSet = new HashSet<int>();
        foreach (var brk in ws.GetRowBreaks())
        {
            rowBreakSet.Add(brk.Id);
        }

        // ── Pagination ────────────────────────────────────────────────────────────
        List<PageDef> pages = [];
        var pageRowStart = 0;
        double usedH = 0;
        var repeatH = rowHeightsPt.Take(repeatRows).Sum() * scale;
        for (int ri = 0; ri < rows.Count; ri++)
        {
            var rh = rowHeightsPt.At(ri) * scale;
            var effectiveContentH = contentH - (pages.Count > 0 ? repeatH : 0);
            // Explicit page break?
            var explicitBreak = ri > pageRowStart && rowBreakSet.Contains(rows.At(ri));
            if (usedH + rh > effectiveContentH && ri > pageRowStart || explicitBreak)
            {
                pages.Add(new PageDef { RowStart = pageRowStart, RowEnd = ri - 1 });
                pageRowStart = ri;
                usedH = repeatH + rh;
            }
            else
            {
                usedH += rh;
            }
        }

        if (pageRowStart < rows.Count)
        {
            pages.Add(new PageDef { RowStart = pageRowStart, RowEnd = rows.Count - 1 });
        }

        // ── Build PDF document ──────────────────────────────────────────────────
        var doc = new PdfDoc();
        var catalogId = doc.Alloc();
        var pagesId = doc.Alloc();
        // Fonts — use standard PDF fonts (no embedding needed)
        var fontReg = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>");
        var fontBold = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Bold/Encoding/WinAnsiEncoding>>");
        var fontItalic = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Oblique/Encoding/WinAnsiEncoding>>");
        var fontBI = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-BoldOblique/Encoding/WinAnsiEncoding>>");
        // ── Process images ──────────────────────────────────────────────────────
        var images = ws?.GetImages() ?? [];
        List<PdfImage> pdfImages = [];
        var imgCounter = 0;
        foreach (var img in images)
        {
            byte[] data = img.Data;
            if (img.Format == "jpeg" || img.Format == "png")
            {
                if (img.Format == "jpeg")
                {
                    var info = ParseJpeg(data);
                    if (info == null)
                        continue;
                    var name = $"Im{Str(++imgCounter)}";
                    var objId = doc.Add($"<</Type/XObject/Subtype/Image/Width {Str(info.Width)}/Height {Str(info.Height)}" + $"/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/DCTDecode/Length {Str(data.Length)}>>", data);
                    pdfImages.Add(new PdfImage { Id = objId, Name = name, Width = info.Width, Height = info.Height });
                }

                // PNG: parse and embed with FlateDecode + PNG predictor
                if (img.Format == "png")
                {
                    var pngImg = ParsePngForPdf(data, doc);
                    if (pngImg != null)
                    {
                        pngImg.Name = $"Im{Str(++imgCounter)}";
                        pdfImages.Add(pngImg);
                    }
                }
            }
        }

        // Build image resource dict fragment (will be augmented by cell images per page)
        List<CellImgResourceInfo> cellImgResources = [];
        string buildImgResources()
        {
            var all = (List<CellImgResourceInfo>)[.. pdfImages.Select((im) => new CellImgResourceInfo { Name = im.Name, Id = im.Id }).ToList(), .. cellImgResources];
            if (all.Count == 0)
                return "";
            return "/XObject<<" + all.Select((im) => $"/{Str(im.Name)} {Str(im.Id)} 0 R").JoinText("") + ">>";
        }

        // ── Info dictionary ─────────────────────────────────────────────────────
        int? infoId = default;
        if ((!string.IsNullOrEmpty(options.Title)) || (!string.IsNullOrEmpty(options.Author)))
        {
            var infoParts = new List<string>
            {
                "/Producer(ExcelForge)"
            };
            if (!string.IsNullOrEmpty(options.Title))
                infoParts.Add($"/Title({PdfStr(options.Title)})");
            if (!string.IsNullOrEmpty(options.Author))
                infoParts.Add($"/Author({PdfStr(options.Author)})");
            infoId = doc.Add($"<<{infoParts.JoinText("")}>>");
        }

        // ── Render pages ──────────────────────────────────────────────────────────
        List<int> pageIds = [];
        for (int pi = 0; pi < pages.Count; pi++)
        {
            var page = pages.At(pi);
            var sb = new StreamBuilder();
            // Apply scale
            if (scale != 1)
            {
                sb.Gsave();
                sb.Raw($"{N(scale)} 0 0 {N(scale)} {N(mar.Left * (1 - scale))} {N(mar.Bottom * (1 - scale))} cm");
            }

            // ── Determine rows to render on this page ────────────────────────────
            List<PageRowInfo> pageRows = [];
            // Repeat header rows (pages after first)
            if (pi > 0 && repeatRows > 0)
            {
                for (int ri = 0; ri < Math.Min(repeatRows, rows.Count); ri++)
                {
                    pageRows.Add(new PageRowInfo { SheetRow = rows.At(ri), Height = rowHeightsPt.At(ri), Ri = ri });
                }
            }

            for (int ri = page.RowStart; ri <= page.RowEnd; ri++)
            {
                pageRows.Add(new PageRowInfo { SheetRow = rows.At(ri), Height = rowHeightsPt.At(ri), Ri = ri });
            }

            // ── Draw cells ──────────────────────────────────────────────────────
            var curY = pageH - mar.Top;
            foreach (var pr in pageRows)
            {
                var rh = pr.Height * scale;
                var curX = mar.Left;
                // Row heading
                if (drawHeadings)
                {
                    sb.Gsave();
                    sb.FillColor(0.9, 0.9, 0.9);
                    sb.FillRect(curX, curY - rh, headingWidth * scale, rh);
                    sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.25);
                    sb.StrokeRect(curX, curY - rh, headingWidth * scale, rh);
                    sb.FillColor(0.3, 0.3, 0.3);
                    sb.BeginText().Font("F1", 7 * scale);
                    var label = Str(pr.SheetRow);
                    var lw = TextWidthPt(label, 7, false) * scale;
                    sb.TextPos(curX + (headingWidth * scale - lw) / (double)2, curY - rh + (rh - 7 * scale) / (double)2 + 1);
                    sb.ShowText(label).EndText();
                    sb.Grestore();
                    curX += headingWidth * scale;
                }

                // Column heading row (only at top of first page)
                // (We'll draw column headings as part of the first row processing)
                for (int ci = 0; ci < cols.Count; ci++)
                {
                    var sheetCol = cols.At(ci);
                    var cw = colWidthsPt.At(ci) * scale;
                    var key = $"{Str(pr.SheetRow)},{Str(sheetCol)}";
                    var merge = mergeMap.GetValueOrDefault(key);
                    if (merge?.RowSpan == 0)
                    {
                        curX += cw;
                        continue;
                    }

                    // Calculate cell dimensions (accounting for merged cells)
                    var cellW = cw;
                    var cellH = rh;
                    if (merge != null)
                    {
                        // Sum widths of merged columns
                        cellW = 0;
                        for (int mc = 0; mc < merge.ColSpan; mc++)
                        {
                            var idx = cols.IndexOf(sheetCol + mc);
                            if (idx >= 0)
                                cellW += colWidthsPt.At(idx) * scale;
                        }

                        // Sum heights of merged rows
                        cellH = 0;
                        for (int mr = 0; mr < merge.RowSpan; mr++)
                        {
                            var idx = rows.IndexOf(pr.SheetRow + mr);
                            if (idx >= 0)
                                cellH += rowHeightsPt.At(idx) * scale;
                        }
                    }

                    var cell = ws.GetCell(pr.SheetRow, sheetCol);
                    var style = cell.Style;
                    // ── Cell background fill ────────────────────────────────────────
                    if (style?.Fill != null && style.Fill.Type == "pattern")
                    {
                        var pf = (PatternFill)style.Fill;
                        if (pf.Pattern == "solid" && (!string.IsNullOrEmpty(pf.FgColor)))
                        {
                            var rgb = ColorRgb(pf.FgColor);
                            if (rgb != null)
                            {
                                sb.Gsave();
                                sb.FillColor(rgb.At(0), rgb.At(1), rgb.At(2));
                                sb.FillRect(curX, curY - cellH, cellW, cellH);
                                sb.Grestore();
                            }
                        }
                    }

                    // ── Grid lines ──────────────────────────────────────────────────
                    if (drawGridLines && style?.Border == null)
                    {
                        sb.Gsave();
                        sb.StrokeColor(0.82, 0.82, 0.82).LineWidth(0.25);
                        sb.StrokeRect(curX, curY - cellH, cellW, cellH);
                        sb.Grestore();
                    }

                    // ── Cell borders ────────────────────────────────────────────────
                    if (style?.Border != null)
                    {
                        sb.Gsave();
                        DrawBorder(sb, style.Border, curX, curY - cellH, cellW, cellH);
                        sb.Grestore();
                    }

                    // ── Cell text ───────────────────────────────────────────────────
                    var textVal = GetCellText(cell, style);
                    if (!string.IsNullOrEmpty(textVal))
                    {
                        sb.Gsave();
                        // Clip to cell bounds
                        sb.ClipRect(curX + 1, curY - cellH, cellW - 2, cellH);
                        var fontSize = (style?.Font?.Size ?? defaultFontSize) * scale;
                        var bold = style?.Font?.Bold ?? false;
                        var italic = style?.Font?.Italic ?? false;
                        string fontName = bold && italic ? "F4" : (bold ? "F2" : (italic ? "F3" : "F1"));
                        var rgb = ColorRgb(style?.Font?.Color) ?? new List<double>
                        {
                            0,
                            0,
                            0
                        };
                        sb.FillColor(rgb.At(0), rgb.At(1), rgb.At(2));
                        // Calculate text position based on alignment
                        var tw = TextWidthPt(textVal, fontSize / (double)scale, bold) * scale;
                        var hAlign = style?.Alignment?.Horizontal ?? (cell.Value is CellValue.Number ? "right" : "left");
                        var vAlign = style?.Alignment?.Vertical ?? "bottom";
                        double tx = default;
                        var pad = 2 * scale;
                        switch (hAlign)
                        {
                            case "center":
                            case "fill":
                            case "justify":
                            case "distributed":
                                {
                                    tx = curX + (cellW - tw) / (double)2;
                                    break;
                                }

                            case "right":
                                {
                                    tx = curX + cellW - tw - pad;
                                    break;
                                }

                            default:
                                {
                                    tx = curX + pad + (style?.Alignment?.Indent ?? 0) * 6 * scale;
                                    break;
                                }
                        }

                        double ty = default;
                        switch (vAlign)
                        {
                            case "top":
                                {
                                    ty = curY - fontSize - pad;
                                    break;
                                }

                            case "center":
                            case "distributed":
                                {
                                    ty = curY - cellH / (double)2 - fontSize * 0.35;
                                    break;
                                }

                            default:
                                {
                                    ty = curY - cellH + pad;
                                    break;
                                }
                        }

                        sb.BeginText().Font(fontName, fontSize).TextPos(tx, ty).ShowText(textVal).EndText();
                        // Underline
                        if ((!string.IsNullOrEmpty(style?.Font?.Underline)) && style.Font.Underline != "none")
                        {
                            sb.StrokeColor(rgb.At(0), rgb.At(1), rgb.At(2));
                            sb.LineWidth(fontSize * 0.05);
                            sb.Line(tx, ty - fontSize * 0.15, tx + tw, ty - fontSize * 0.15);
                        }

                        // Strikethrough
                        if (style?.Font?.Strike == true)
                        {
                            sb.StrokeColor(rgb.At(0), rgb.At(1), rgb.At(2));
                            sb.LineWidth(fontSize * 0.05);
                            var sy = ty + fontSize * 0.3;
                            sb.Line(tx, sy, tx + tw, sy);
                        }

                        sb.Grestore();
                    }

                    // ── Sparkline in cell ─────────────────────────────────────────────
                    var spKey = $"{Str(pr.SheetRow)},{Str(sheetCol)}";
                    var sp = sparklineMap.GetValueOrDefault(spKey);
                    if (sp != null)
                    {
                        var spValues = ResolveSparklineValues(ws, sp.DataRange);
                        if (spValues.Count != 0)
                            DrawSparkline(sb, sp, spValues, curX, curY - cellH, cellW, cellH);
                    }

                    // ── Cell image ────────────────────────────────────────────────────
                    var cellRef = $"{Helpers.ColIndexToLetter(sheetCol)}{Str(pr.SheetRow)}";
                    var ciImg = cellImageMap.GetValueOrDefault(cellRef);
                    if (ciImg != null)
                    {
                        byte[] ciData = ciImg.Data;
                        if (ciImg.Format == "jpeg")
                        {
                            var info = ParseJpeg(ciData);
                            if (info != null)
                            {
                                var ciName = $"Ci{Str(pr.SheetRow)}_{Str(sheetCol)}";
                                var ciObjId = doc.Add($"<</Type/XObject/Subtype/Image/Width {Str(info.Width)}/Height {Str(info.Height)}" + $"/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/DCTDecode/Length {Str(ciData.Length)}>>", ciData);
                                cellImgResources.Add(new CellImgResourceInfo { Name = ciName, Id = ciObjId });
                                var aspect = info.Width / (double)info.Height;
                                var iw = cellW - 2;
                                var ih = cellH - 2;
                                if (iw / (double)ih > aspect)
                                    iw = ih * aspect;
                                else
                                    ih = iw / (double)aspect;
                                sb.DrawImage(ciName, curX + 1, curY - cellH + 1, iw, ih);
                            }
                        }
                        else if (ciImg.Format == "png")
                        {
                            var pngImg = ParsePngForPdf(ciData, doc);
                            if (pngImg != null)
                            {
                                var ciName = $"Ci{Str(pr.SheetRow)}_{Str(sheetCol)}";
                                pngImg.Name = ciName;
                                cellImgResources.Add(new CellImgResourceInfo { Name = ciName, Id = pngImg.Id });
                                var aspect = pngImg.Width / (double)pngImg.Height;
                                var iw = cellW - 2;
                                var ih = cellH - 2;
                                if (iw / (double)ih > aspect)
                                    iw = ih * aspect;
                                else
                                    ih = iw / (double)aspect;
                                sb.DrawImage(ciName, curX + 1, curY - cellH + 1, iw, ih);
                            }
                        }
                    }

                    curX += cw;
                }

                curY -= rh;
            }

            // ── Column headings ─────────────────────────────────────────────────
            if (drawHeadings)
            {
                var headY = pageH - mar.Top;
                var headX = mar.Left + headingWidth * scale;
                sb.Gsave();
                for (int ci = 0; ci < cols.Count; ci++)
                {
                    var cw = colWidthsPt.At(ci) * scale;
                    sb.FillColor(0.9, 0.9, 0.9);
                    sb.FillRect(headX, headY, cw, 14 * scale);
                    sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.25);
                    sb.StrokeRect(headX, headY, cw, 14 * scale);
                    sb.FillColor(0.3, 0.3, 0.3);
                    var label = Helpers.ColIndexToLetter(cols.At(ci));
                    var lw = TextWidthPt(label, 7, false) * scale;
                    sb.BeginText().Font("F1", 7 * scale);
                    sb.TextPos(headX + (cw - lw) / (double)2, headY + 3 * scale);
                    sb.ShowText(label).EndText();
                    headX += cw;
                }

                sb.Grestore();
            }

            // ── Images on this page ─────────────────────────────────────────────
            for (int ii = 0; ii < pdfImages.Count; ii++)
            {
                var img = images.At(ii);
                var pImg = pdfImages.At(ii);
                if (img == null || pImg == null)
                    continue;
                var pos = ResolveImagePos(img, cols, rows, colWidthsPt, rowHeightsPt, scale, mar, pageH, startCol, startRow);
                if (pos != null)
                {
                    sb.DrawImage(pImg.Name, pos.X, pos.Y, pos.W, pos.H);
                }
            }

            // ── Form controls on this page ──────────────────────────────────────
            var fcs = ws?.GetFormControls() ?? [];
            foreach (var fc in fcs)
            {
                DrawFormControl(sb, fc, cols, rows, colWidthsPt, rowHeightsPt, scale, mar, pageH);
            }

            // ── Header/footer ───────────────────────────────────────────────────
            if (!string.IsNullOrEmpty(headerText))
            {
                var text = ReplaceHFTokens(headerText, pi + 1, pages.Count);
                sb.Gsave();
                sb.FillColor(0.3, 0.3, 0.3);
                sb.BeginText().Font("F1", 8);
                var tw = TextWidthPt(text, 8, false);
                sb.TextPos(pageW / (double)2 - tw / (double)2, pageH - mar.Top / (double)2);
                sb.ShowText(text).EndText();
                sb.Grestore();
            }

            if (!string.IsNullOrEmpty(footerText))
            {
                var text = ReplaceHFTokens(footerText, pi + 1, pages.Count);
                sb.Gsave();
                sb.FillColor(0.3, 0.3, 0.3);
                sb.BeginText().Font("F1", 8);
                var tw = TextWidthPt(text, 8, false);
                sb.TextPos(pageW / (double)2 - tw / (double)2, mar.Bottom / (double)2);
                sb.ShowText(text).EndText();
                sb.Grestore();
            }

            if (scale != 1)
                sb.Grestore();
            // Create page content stream
            var streamData = sb.ToBytes();
            var contentId = doc.AddDeflated("<<", streamData);
            // Page object
            var pageId = doc.Add($"<</Type/Page/Parent {Str(pagesId)} 0 R/MediaBox[0 0 {N(pageW)} {N(pageH)}]" + $"/Contents {Str(contentId)} 0 R" + $"/Resources<</Font<</F1 {Str(fontReg)} 0 R/F2 {Str(fontBold)} 0 R/F3 {Str(fontItalic)} 0 R/F4 {Str(fontBI)} 0 R>>" + buildImgResources() + ">>>>");
            pageIds.Add(pageId);
        }

        // ── Pages & Catalog ────────────────────────────────────────────────────
        doc.Set(pagesId, $"<</Type/Pages/Kids[{pageIds.Select((id) => $"{Str(id)} 0 R").JoinText(" ")}]/Count {Str(pageIds.Count)}>>");
        doc.Set(catalogId, $"<</Type/Catalog/Pages {Str(pagesId)} 0 R>>");
        return doc.Build(catalogId, infoId);
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Workbook export                                                           */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*
     * Export an entire workbook as a single PDF document with each sheet as pages.
     */
    public static byte[] WorkbookToPdf(Workbook wb, PdfWorkbookOptions options = null)
    {
        options ??= new PdfWorkbookOptions();
        var sheets = wb.GetSheets();
        var names = wb.GetSheetNames();
        var selected = options.Sheets ?? names;
        // Evaluate formulas across workbook if requested
        if (options.EvaluateFormulas == true)
        {
            new FormulaEngine().CalculateWorkbook(wb);
        }

        var filtered = sheets.Where((_, i) => selected.Contains(names.At(i))).ToList();
        if (filtered.Count == 0)
            return EmptyPdf(options);
        if (filtered.Count == 1 && !filtered.At(0).IsChartSheet && !filtered.At(0).IsDialogSheet)
            return WorksheetToPdf(filtered.At(0), options);
        // Multi-sheet: build a single PDF with all pages
        var doc = new PdfDoc();
        var catalogId = doc.Alloc();
        var pagesId = doc.Alloc();
        var fontReg = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica/Encoding/WinAnsiEncoding>>");
        var fontBold = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Bold/Encoding/WinAnsiEncoding>>");
        var fontItalic = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-Oblique/Encoding/WinAnsiEncoding>>");
        var fontBI = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica-BoldOblique/Encoding/WinAnsiEncoding>>");
        int? infoId = default;
        if ((!string.IsNullOrEmpty(options.Title)) || (!string.IsNullOrEmpty(options.Author)))
        {
            var infoParts = new List<string>
            {
                "/Producer(ExcelForge)"
            };
            if (!string.IsNullOrEmpty(options.Title))
                infoParts.Add($"/Title({PdfStr(options.Title)})");
            if (!string.IsNullOrEmpty(options.Author))
                infoParts.Add($"/Author({PdfStr(options.Author)})");
            infoId = doc.Add($"<<{infoParts.JoinText("")}>>");
        }

        List<int> allPageIds = [];
        var paperKey = options.PaperSize ?? "a4";
        var orientation = options.Orientation ?? "portrait";
        var parts3 = PAPER_SIZES.GetValueOrDefault(paperKey) ?? PAPER_SIZES["a4"];
        var pw = parts3.At(0);
        var ph = parts3.At(1);
        double pageW = orientation == "landscape" ? ph : pw;
        double pageH = orientation == "landscape" ? pw : ph;
        foreach (var ws in filtered)
        {
            if (ws.IsChartSheet)
            {
                // Render chart sheet as a full-page chart
                var charts = ws.GetCharts();
                if (charts.Count != 0)
                {
                    var sb = new StreamBuilder();
                    DrawChartOnPage(sb, charts.At(0), ws, 40, 40, pageW - 80, pageH - 80);
                    var streamData = sb.ToBytes();
                    var contentId = doc.AddDeflated("<<", streamData);
                    var pageId = doc.Add($"<</Type/Page/Parent {Str(pagesId)} 0 R/MediaBox[0 0 {N(pageW)} {N(pageH)}]" + $"/Contents {Str(contentId)} 0 R" + $"/Resources<</Font<</F1 {Str(fontReg)} 0 R/F2 {Str(fontBold)} 0 R>>>>>>");
                    allPageIds.Add(pageId);
                }
            }
            else if (ws.IsDialogSheet)
            {
                // Render dialog sheet form controls
                var fcs = ws?.GetFormControls() ?? [];
                if (fcs.Count != 0)
                {
                    var sb = new StreamBuilder();
                    var mar = new MarInfo
                    {
                        Left = 50,
                        Top = 50
                    };
                    var dummyCols = new List<int>
                    {
                        1
                    };
                    var dummyRows = new List<int>
                    {
                        1
                    };
                    var dummyColW = new List<double>
                    {
                        48
                    };
                    var dummyRowH = new List<double>
                    {
                        16
                    };
                    foreach (var fc in fcs)
                    {
                        DrawFormControl(sb, fc, dummyCols, dummyRows, dummyColW, dummyRowH, 1, mar, pageH);
                    }

                    var streamData = sb.ToBytes();
                    var contentId = doc.AddDeflated("<<", streamData);
                    var pageId = doc.Add($"<</Type/Page/Parent {Str(pagesId)} 0 R/MediaBox[0 0 {N(pageW)} {N(pageH)}]" + $"/Contents {Str(contentId)} 0 R" + $"/Resources<</Font<</F1 {Str(fontReg)} 0 R/F2 {Str(fontBold)} 0 R>>>>>>");
                    allPageIds.Add(pageId);
                }
            }
            else
            {
                var sheetPages = RenderSheetPages(ws, options, doc, fontReg, fontBold, fontItalic, fontBI, pagesId);
                allPageIds.AddRange(sheetPages.ToArray());
            }
        }

        doc.Set(pagesId, $"<</Type/Pages/Kids[{allPageIds.Select((id) => $"{Str(id)} 0 R").JoinText(" ")}]/Count {Str(allPageIds.Count)}>>");
        doc.Set(catalogId, $"<</Type/Catalog/Pages {Str(pagesId)} 0 R>>");
        return doc.Build(catalogId, infoId);
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Internal: render one sheet's pages into the shared PdfDoc                 */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static List<int> RenderSheetPages(Worksheet ws, PdfExportOptions options, PdfDoc doc, double fontReg, double fontBold, double fontItalic, double fontBI, double pagesId)
    {
        var range = ws.GetUsedRange();
        if (range == null)
            return new List<int>();
        var parts4 = range;
        var startRow = parts4.StartRow;
        var startCol = parts4.StartCol;
        var endRow = parts4.EndRow;
        var endCol = parts4.EndCol;
        if (options.PrintAreaOnly == true && (!string.IsNullOrEmpty(ws.PrintArea)))
        {
            var m = ws.PrintArea.MatchGroups(Rx("^'?[^']*'?!?\\$?([A-Z]+)\\$?(\\d+):\\$?([A-Z]+)\\$?(\\d+)$", ""));
            if (m != null)
            {
                startCol = Helpers.ColLetterToIndex(m.At(1));
                startRow = ParseInt(m.At(2), 10);
                endCol = Helpers.ColLetterToIndex(m.At(3));
                endRow = ParseInt(m.At(4), 10);
            }
        }

        var wsSetup = ws.PageSetup;
        var wsMargins = ws.PageMargins;
        var paperKey = options.PaperSize ?? ((wsSetup?.PaperSize ?? 0) != 0 ? PaperSizeToKey(wsSetup.PaperSize.Value) : "a4");
        var orientation = (options.Orientation ?? wsSetup?.Orientation) ?? "portrait";
        var parts5 = PAPER_SIZES.GetValueOrDefault(paperKey) ?? PAPER_SIZES["a4"];
        var pw = parts5.At(0);
        var ph = parts5.At(1);
        double pageW = orientation == "landscape" ? ph : pw;
        double pageH = orientation == "landscape" ? pw : ph;
        var mar = new MarInfo
        {
            Top = ((options.Margins?.Top ?? wsMargins?.Top) ?? 0.75) * 72,
            Bottom = ((options.Margins?.Bottom ?? wsMargins?.Bottom) ?? 0.75) * 72,
            Left = ((options.Margins?.Left ?? wsMargins?.Left) ?? 0.7) * 72,
            Right = ((options.Margins?.Right ?? wsMargins?.Right) ?? 0.7) * 72
        };
        var contentW = pageW - mar.Left - mar.Right;
        var contentH = pageH - mar.Top - mar.Bottom;
        var defaultFontSize = options.DefaultFontSize ?? 10;
        var drawGridLines = options.GridLines != false;
        var repeatRows = options.RepeatRows ?? 0;
        var headerText = options.HeaderText ?? ws.HeaderFooter?.OddHeader;
        var footerText = options.FooterText ?? ws.HeaderFooter?.OddFooter;
        List<int> cols = [];
        List<double> colWidthsPt = [];
        for (int c = startCol; c <= endCol; c++)
        {
            var def = ws.GetColumn(c);
            if (options.SkipHidden == true && def?.Hidden == true)
                continue;
            cols.Add(c);
            colWidthsPt.Add(IsNonzero(def?.Width) ? def.Width.Value * 6 : 48);
        }

        var totalGridW = colWidthsPt.Aggregate(0d, (a, b) => a + b);
        var scale = options.Scale ?? 1;
        if (options.FitToWidth != false && totalGridW * scale > contentW)
        {
            scale = contentW / (double)totalGridW;
        }

        scale = Math.Max(0.1, Math.Min(2, scale));
        List<int> rows = [];
        List<double> rowHeightsPt = [];
        for (int r = startRow; r <= endRow; r++)
        {
            var def = ws.GetRow(r);
            if (options.SkipHidden == true && def?.Hidden == true)
                continue;
            rows.Add(r);
            rowHeightsPt.Add(def?.Height ?? defaultFontSize + 6);
        }

        var merges = ws.GetMerges();
        var mergeMap = new Dictionary<string, MergedCellSpan>();
        foreach (var m in merges)
        {
            mergeMap[$"{Str(m.StartRow)},{Str(m.StartCol)}"] = new MergedCellSpan
            {
                RowSpan = m.EndRow - m.StartRow + 1,
                ColSpan = m.EndCol - m.StartCol + 1
            };
            for (int r = m.StartRow; r <= m.EndRow; r++)
                for (int c = m.StartCol; c <= m.EndCol; c++)
                    if (r != m.StartRow || c != m.StartCol)
                        mergeMap[$"{Str(r)},{Str(c)}"] = new MergedCellSpan();
        }

        // Build sparkline/cell-image maps
        var sparklineMap = new Dictionary<string, Sparkline>();
        foreach (var sp in ws?.GetSparklines() ?? [])
        {
            var lm = sp.Location.MatchGroups(Rx("^([A-Z]+)(\\d+)$", ""));
            if (lm != null)
                sparklineMap[$"{Str(ParseInt(lm.At(2), 10))},{Str(Helpers.ColLetterToIndex(lm.At(1)))}"] = sp;
        }

        var cellImageMap = new Dictionary<string, CellImage>();
        foreach (var ci in ws?.GetCellImages() ?? [])
        {
            cellImageMap[ci.Cell] = ci;
        }

        var rowBreakSet = new HashSet<int>();
        foreach (var brk in ws.GetRowBreaks())
        {
            rowBreakSet.Add(brk.Id);
        }

        List<PageDef> pages = [];
        var pageRowStart = 0;
        double usedH = 0;
        var repeatH = rowHeightsPt.Take(repeatRows).Sum() * scale;
        for (int ri = 0; ri < rows.Count; ri++)
        {
            var rh = rowHeightsPt.At(ri) * scale;
            var effectiveContentH = contentH - (pages.Count > 0 ? repeatH : 0);
            var explicitBreak = ri > pageRowStart && rowBreakSet.Contains(rows.At(ri));
            if (usedH + rh > effectiveContentH && ri > pageRowStart || explicitBreak)
            {
                pages.Add(new PageDef { RowStart = pageRowStart, RowEnd = ri - 1 });
                pageRowStart = ri;
                usedH = repeatH + rh;
            }
            else
            {
                usedH += rh;
            }
        }

        if (pageRowStart < rows.Count)
            pages.Add(new PageDef { RowStart = pageRowStart, RowEnd = rows.Count - 1 });
        List<int> pageIds = [];
        for (int pi = 0; pi < pages.Count; pi++)
        {
            var page = pages.At(pi);
            var sb = new StreamBuilder();
            List<SheetPageRow> pageRows = [];
            if (pi > 0 && repeatRows > 0)
            {
                for (int ri = 0; ri < Math.Min(repeatRows, rows.Count); ri++)
                    pageRows.Add(new SheetPageRow { SheetRow = rows.At(ri), Height = rowHeightsPt.At(ri) });
            }

            for (int ri = page.RowStart; ri <= page.RowEnd; ri++)
                pageRows.Add(new SheetPageRow { SheetRow = rows.At(ri), Height = rowHeightsPt.At(ri) });
            var curY = pageH - mar.Top;
            foreach (var pr in pageRows)
            {
                var rh = pr.Height * scale;
                var curX = mar.Left;
                for (int ci = 0; ci < cols.Count; ci++)
                {
                    var sheetCol = cols.At(ci);
                    var cw = colWidthsPt.At(ci) * scale;
                    var key = $"{Str(pr.SheetRow)},{Str(sheetCol)}";
                    var merge = mergeMap.GetValueOrDefault(key);
                    if (merge?.RowSpan == 0)
                    {
                        curX += cw;
                        continue;
                    }

                    var cellW = cw;
                    var cellH = rh;
                    if (merge != null)
                    {
                        cellW = 0;
                        for (int mc = 0; mc < merge.ColSpan; mc++)
                        {
                            var idx = cols.IndexOf(sheetCol + mc);
                            if (idx >= 0)
                                cellW += colWidthsPt.At(idx) * scale;
                        }

                        cellH = 0;
                        for (int mr = 0; mr < merge.RowSpan; mr++)
                        {
                            var idx = rows.IndexOf(pr.SheetRow + mr);
                            if (idx >= 0)
                                cellH += rowHeightsPt.At(idx) * scale;
                        }
                    }

                    var cell = ws.GetCell(pr.SheetRow, sheetCol);
                    var style = cell.Style;
                    if (style?.Fill != null && style.Fill.Type == "pattern")
                    {
                        var pf = (PatternFill)style.Fill;
                        if (pf.Pattern == "solid" && (!string.IsNullOrEmpty(pf.FgColor)))
                        {
                            var rgb = ColorRgb(pf.FgColor);
                            if (rgb != null)
                            {
                                sb.Gsave();
                                sb.FillColor(rgb.At(0), rgb.At(1), rgb.At(2));
                                sb.FillRect(curX, curY - cellH, cellW, cellH);
                                sb.Grestore();
                            }
                        }
                    }

                    if (drawGridLines && style?.Border == null)
                    {
                        sb.Gsave();
                        sb.StrokeColor(0.82, 0.82, 0.82).LineWidth(0.25);
                        sb.StrokeRect(curX, curY - cellH, cellW, cellH);
                        sb.Grestore();
                    }

                    if (style?.Border != null)
                    {
                        sb.Gsave();
                        DrawBorder(sb, style.Border, curX, curY - cellH, cellW, cellH);
                        sb.Grestore();
                    }

                    var textVal = GetCellText(cell, style);
                    if (!string.IsNullOrEmpty(textVal))
                    {
                        sb.Gsave();
                        sb.ClipRect(curX + 1, curY - cellH, cellW - 2, cellH);
                        var fontSize = (style?.Font?.Size ?? defaultFontSize) * scale;
                        var bold = style?.Font?.Bold ?? false;
                        var italic = style?.Font?.Italic ?? false;
                        string fontName = bold && italic ? "F4" : (bold ? "F2" : (italic ? "F3" : "F1"));
                        var rgb = ColorRgb(style?.Font?.Color) ?? new List<double>
                        {
                            0,
                            0,
                            0
                        };
                        sb.FillColor(rgb.At(0), rgb.At(1), rgb.At(2));
                        var tw = TextWidthPt(textVal, fontSize / (double)scale, bold) * scale;
                        var hAlign = style?.Alignment?.Horizontal ?? (cell.Value is CellValue.Number ? "right" : "left");
                        var vAlign = style?.Alignment?.Vertical ?? "bottom";
                        var pad = 2 * scale;
                        double tx = default;
                        switch (hAlign)
                        {
                            case "center":
                            case "fill":
                            case "justify":
                            case "distributed":
                                {
                                    tx = curX + (cellW - tw) / (double)2;
                                    break;
                                }

                            case "right":
                                {
                                    tx = curX + cellW - tw - pad;
                                    break;
                                }

                            default:
                                {
                                    tx = curX + pad + (style?.Alignment?.Indent ?? 0) * 6 * scale;
                                    break;
                                }
                        }

                        double ty = default;
                        switch (vAlign)
                        {
                            case "top":
                                {
                                    ty = curY - fontSize - pad;
                                    break;
                                }

                            case "center":
                            case "distributed":
                                {
                                    ty = curY - cellH / (double)2 - fontSize * 0.35;
                                    break;
                                }

                            default:
                                {
                                    ty = curY - cellH + pad;
                                    break;
                                }
                        }

                        sb.BeginText().Font(fontName, fontSize).TextPos(tx, ty).ShowText(textVal).EndText();
                        sb.Grestore();
                    }

                    // Sparkline in cell
                    var spKey = $"{Str(pr.SheetRow)},{Str(sheetCol)}";
                    var sp = sparklineMap.GetValueOrDefault(spKey);
                    if (sp != null)
                    {
                        var spVals = ResolveSparklineValues(ws, sp.DataRange);
                        if (spVals.Count != 0)
                            DrawSparkline(sb, sp, spVals, curX, curY - cellH, cellW, cellH);
                    }

                    curX += cw;
                }

                curY -= rh;
            }

            // Form controls
            var fcs = ws?.GetFormControls() ?? [];
            foreach (var fc in fcs)
            {
                DrawFormControl(sb, fc, cols, rows, colWidthsPt, rowHeightsPt, scale, mar, pageH);
            }

            // Header/footer
            if (!string.IsNullOrEmpty(headerText))
            {
                var text = ReplaceHFTokens(headerText, pi + 1, pages.Count);
                sb.Gsave().FillColor(0.3, 0.3, 0.3);
                var tw = TextWidthPt(text, 8, false);
                sb.BeginText().Font("F1", 8).TextPos(pageW / (double)2 - tw / (double)2, pageH - mar.Top / (double)2).ShowText(text).EndText();
                sb.Grestore();
            }

            if (!string.IsNullOrEmpty(footerText))
            {
                var text = ReplaceHFTokens(footerText, pi + 1, pages.Count);
                sb.Gsave().FillColor(0.3, 0.3, 0.3);
                var tw = TextWidthPt(text, 8, false);
                sb.BeginText().Font("F1", 8).TextPos(pageW / (double)2 - tw / (double)2, mar.Bottom / (double)2).ShowText(text).EndText();
                sb.Grestore();
            }

            var streamData = sb.ToBytes();
            var contentId = doc.AddDeflated("<<", streamData);
            var pageId = doc.Add($"<</Type/Page/Parent {Str(pagesId)} 0 R/MediaBox[0 0 {N(pageW)} {N(pageH)}]" + $"/Contents {Str(contentId)} 0 R" + $"/Resources<</Font<</F1 {Str(fontReg)} 0 R/F2 {Str(fontBold)} 0 R/F3 {Str(fontItalic)} 0 R/F4 {Str(fontBI)} 0 R>>>>>>");
            pageIds.Add(pageId);
        }

        return pageIds;
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Helper functions                                                          */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    /* Get display text for a cell */
    internal static string GetCellText(Cell cell, CellStyle style)
    {
        if (cell.RichText != null)
            return cell.RichText.Select((r) => r.Text).JoinText("");
        if (cell.Value == null)
            return "";
        if (style?.NumberFormat != null)
            return FormatNumber(cell.Value, style.NumberFormat.FormatCode);
        return Str(cell.Value);
    }

    /* Draw cell borders */
    internal static void DrawBorder(StreamBuilder sb, Border border, double x, double y, double w, double h)
    {
        List<(BorderSide, double, double, double, double)> sides = new List<(BorderSide, double, double, double, double)>
        {
            (border.Bottom, x, y, x + w, y),
            (border.Top, x, y + h, x + w, y + h),
            (border.Left, x, y, x, y + h),
            (border.Right, x + w, y, x + w, y + h)
        };
        foreach (var item6 in sides)
        {
            var (side, x1, y1, x2, y2) = item6;
            if (string.IsNullOrEmpty(side?.Style))
                continue;
            var bw = BorderWidth(side.Style);
            var rgb = ColorRgb(side.Color) ?? new List<double>
            {
                0,
                0,
                0
            };
            sb.StrokeColor(rgb.At(0), rgb.At(1), rgb.At(2));
            sb.LineWidth(bw);
            var dp = BorderDash(side.Style);
            if (dp != null)
                sb.Dash(dp, 0);
            else
                sb.NoDash();
            sb.Line(x1, y1, x2, y2);
        }
    }

    /* Map Excel PaperSize number to key */
    internal static string PaperSizeToKey(double ps)
    {
        Dictionary<double, string> map = new Dictionary<double, string>
        {
            [1] = "letter",
            [5] = "legal",
            [9] = "a4",
            [8] = "a3",
            [3] = "tabloid"
        };
        return map.GetValueOrDefault(ps) ?? "a4";
    }

    /* Replace header/footer tokens (&P → page#, &N → total, &D → date) */
    internal static string ReplaceHFTokens(string text, int pageNum, int totalPages)
    {
        // Strip Excel section codes (&L, &C, &R, &"font,style", &size)
        var clean = text.ReplaceMatch(Rx("&[LCR]", "g"), "").ReplaceMatch(Rx("&\"[^\"]*\"", "g"), "").ReplaceMatch(Rx("&\\d+", "g"), "");
        clean = clean.ReplaceMatch(Rx("&P", "gi"), Str(pageNum)).ReplaceMatch(Rx("&N", "gi"), Str(totalPages)).ReplaceMatch(Rx("&D", "gi"), DateTime.UtcNow.ToShortDateString()).ReplaceMatch(Rx("&T", "gi"), DateTime.UtcNow.ToLongTimeString()).ReplaceMatch(Rx("&F", "gi"), "").ReplaceMatch(Rx("&A", "gi"), "");
        return clean.Trim();
    }

    /* Resolve image position on page */
    internal static ResolveImagePosResult ResolveImagePos(Image img, List<int> cols, List<int> rows, List<double> colWidthsPt, List<double> rowHeightsPt, double scale, MarInfo mar, double pageH, int startCol, int startRow)
    {
        if (img.Position != null)
        {
            // Absolute position (px → pt conversion)
            var x = mar.Left + img.Position.X * 0.75 * scale;
            var y = pageH - mar.Top - img.Position.Y * 0.75 * scale;
            var w = (img.Width ?? 100) * 0.75 * scale;
            var h = (img.Height ?? 100) * 0.75 * scale;
            return new ResolveImagePosResult
            {
                X = x,
                Y = y - h,
                W = w,
                H = h
            };
        }

        if (img.From != null)
        {
            // Cell-anchored position
            var x = mar.Left;
            for (int ci = 0; ci < cols.Count; ci++)
            {
                if (cols.At(ci) >= img.From.Col)
                    break;
                x += colWidthsPt.At(ci) * scale;
            }

            double y = 0;
            for (int ri = 0; ri < rows.Count; ri++)
            {
                if (rows.At(ri) >= img.From.Row)
                    break;
                y += rowHeightsPt.At(ri) * scale;
            }

            var w = (img.Width ?? 100) * 0.75 * scale;
            var h = (img.Height ?? 100) * 0.75 * scale;
            var pdfY = pageH - mar.Top - y;
            return new ResolveImagePosResult
            {
                X = x,
                Y = pdfY - h,
                W = w,
                H = h
            };
        }

        return null;
    }

    /* Decode base64 to Uint8Array */
    internal static byte[] Base64Decode(string b64)
    {
        return Helpers.Base64ToBytes(b64);
    }

    /* Parse PNG file and create PDF image XObject, returns ref info */
    internal static PdfImage ParsePngForPdf(byte[] data, PdfDoc doc)
    {
        // Validate PNG signature
        if (data[0] != 137 || data[1] != 80 || data[2] != 78 || data[3] != 71)
            return null;
        // Read IHDR
        var pos = 8;
        int readU32(int p)
        {
            return (data[p] << 24 | data[p + 1] << 16 | data[p + 2] << 8 | data[p + 3]) >>> 0;
        }

        var ihdrLen = readU32(pos);
        pos += 4;
        var ihdrType = CharString(data[pos], data[pos + 1], data[pos + 2], data[pos + 3]);
        pos += 4;
        if (ihdrType != "IHDR" || ihdrLen != 13)
            return null;
        var width = readU32(pos);
        pos += 4;
        var height = readU32(pos);
        pos += 4;
        var bitDepth = data[pos++];
        var colorType = data[pos++];
        pos += 2 + 1 + 4;
        // Only support 8-bit RGB or RGBA non-interlaced
        if (bitDepth != 8)
            return null;
        if (colorType != 2 && colorType != 6)
            return null;
        // Collect IDAT chunks
        List<byte[]> idatChunks = new List<byte[]>
        {
        };
        while (pos < data.Length - 4)
        {
            var chunkLen = readU32(pos);
            pos += 4;
            var chunkType = CharString(data[pos], data[pos + 1], data[pos + 2], data[pos + 3]);
            pos += 4;
            if (chunkType == "IDAT")
            {
                idatChunks.Add(data.SliceRange(pos, pos + chunkLen));
            }

            if (chunkType == "IEND")
                break;
            pos += chunkLen + 4;
        }

        if (idatChunks.Count == 0)
            return null;
        // Concatenate IDAT data (this is zlib-wrapped deflate)
        int totalLen = 0;
        foreach (var c in idatChunks)
        {
            totalLen += c.Length;
        }

        var zlibData = new byte[totalLen];
        var off = 0;
        foreach (var c in idatChunks)
        {
            c.CopyTo(zlibData, off);
            off += c.Length;
        }

        int colors = colorType == 6 ? 4 : 3;
        if (colorType == 2)
        {
            // RGB: embed directly with FlateDecode + PNG predictor
            var objId = doc.Add($"<</Type/XObject/Subtype/Image/Width {Str(width)}/Height {Str(height)}" + "/ColorSpace/DeviceRGB/BitsPerComponent 8/Filter/FlateDecode" + $"/DecodeParms<</Predictor 15/Colors 3/BitsPerComponent 8/Columns {Str(width)}>>" + $"/Length {Str(zlibData.Length)}>>", zlibData);
            return new PdfImage
            {
                Id = objId,
                Name = "",
                Width = width,
                Height = height
            };
        }

        if (colorType == 6)
        {
            // RGBA: We need to separate RGB and alpha channels.
            // For simplicity, use the zlib data with all 4 channels and a SMask.
            // Actually, we can't split them without decompressing. Let's decompress.
            // For now, embed as RGB ignoring alpha (simple approach)
            // A full implementation would decompress, split channels, and re-compress.
            // We'll skip RGBA PNGs for now.
            return null;
        }

        return null;
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Sparkline PDF rendering                                                   */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static List<double> ResolveSparklineValues(Worksheet ws, string dataRange)
    {
        List<double> vals = [];
        string @ref = dataRange.Contains("!") ? dataRange.SplitParts("!").At(1) : dataRange;
        var m = @ref.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
        if (m != null)
        {
            var c1 = Helpers.ColLetterToIndex(m.At(1));
            var r1 = ParseInt(m.At(2), 10);
            var c2 = Helpers.ColLetterToIndex(m.At(3));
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

    internal static void DrawSparkline(StreamBuilder sb, Sparkline sp, List<double> values, double x, double y, double w, double h)
    {
        if (values.Count == 0)
            return;
        double pad = 2;
        var sx = x + pad;
        var sy = y + pad;
        var sw = w - pad * 2;
        var sh = h - pad * 2;
        var min = values.Min();
        var max = values.Max();
        var range = IsNonzero(max - min) ? max - min : 1;
        var rgb = ColorRgb(sp.Color) ?? new List<double>
        {
            0.267,
            0.447,
            0.769
        };
        sb.Gsave();
        sb.ClipRect(x, y, w, h);
        if (sp.Type == "bar" || sp.Type == "stacked")
        {
            var bw = sw / (double)values.Count;
            for (int i = 0; i < values.Count; i++)
            {
                var v = values.At(i);
                var barH = Math.Max(1, (v - min) / (double)range * sh);
                var bx = sx + i * bw + bw * 0.1;
                var by = sy + (sh - barH);
                var fill = rgb;
                if (v < 0 && (!string.IsNullOrEmpty(sp.NegativeColor)))
                    fill = ColorRgb(Str(sp.NegativeColor)) ?? rgb;
                sb.FillColor(fill.At(0), fill.At(1), fill.At(2));
                sb.FillRect(bx, by, bw * 0.8, barH);
            }
        }
        else
        {
            sb.StrokeColor(rgb.At(0), rgb.At(1), rgb.At(2));
            sb.LineWidth(sp.LineWidth ?? 1);
            List<List<double>> pts = values.Select((v, i) => new List<double> { sx + i / (double)(values.Count - 1 != 0 ? values.Count - 1 : 1) * sw, sy + (v - min) / (double)range * sh }).ToList();
            if (pts.Count >= 2)
            {
                var path = $"{N(pts.At(0).At(0))} {N(pts.At(0).At(1))} m";
                for (int i = 1; i < pts.Count; i++)
                    path += $" {N(pts.At(i).At(0))} {N(pts.At(i).At(1))} l";
                sb.Raw(path + " S");
            }

            if (sp.ShowMarkers == true && (!string.IsNullOrEmpty(sp.MarkersColor)))
            {
                var mc = ColorRgb(Str(sp.MarkersColor)) ?? rgb;
                sb.FillColor(mc.At(0), mc.At(1), mc.At(2));
                foreach (var item8 in pts)
                {
                    var px = item8.At(0);
                    var py = item8.At(1);
                    sb.FillRect(px - 1.5, py - 1.5, 3, 3);
                }
            }
        }

        sb.Grestore();
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Form Control PDF rendering                                                */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static void DrawFormControl(StreamBuilder sb, FormControl fc, List<int> cols, List<int> rows, List<double> colWidthsPt, List<double> rowHeightsPt, double scale, MarInfo mar, double pageH)
    {
        var fx = mar.Left;
        double fy = 0;
        for (int ci = 0; ci < cols.Count; ci++)
        {
            if (cols.At(ci) >= fc.From.Col + 1)
                break;
            fx += colWidthsPt.At(ci) * scale;
        }

        for (int ri = 0; ri < rows.Count; ri++)
        {
            if (rows.At(ri) >= fc.From.Row + 1)
                break;
            fy += rowHeightsPt.At(ri) * scale;
        }

        var fw = (fc.Width ?? 80) * 0.75 * scale;
        var fh = (fc.Height ?? 24) * 0.75 * scale;
        var pyTop = pageH - mar.Top - fy;
        var pyBot = pyTop - fh;
        var text = fc.Text ?? "";
        sb.Gsave();
        switch (fc.Type)
        {
            case "button":
            case "dialog":
                {
                    sb.FillColor(0.93, 0.93, 0.93);
                    sb.FillRect(fx, pyBot, fw, fh);
                    sb.StrokeColor(0.6, 0.6, 0.6).LineWidth(0.5);
                    sb.StrokeRect(fx, pyBot, fw, fh);
                    if (!string.IsNullOrEmpty(text))
                    {
                        sb.FillColor(0, 0, 0);
                        var fs = Math.Min(9 * scale, fh * 0.6);
                        var tw = TextWidthPt(text, fs / (double)scale, false) * scale;
                        sb.BeginText().Font("F1", fs).TextPos(fx + (fw - tw) / (double)2, pyBot + (fh - fs) / (double)2).ShowText(text).EndText();
                    }

                    break;
                }

            case "checkBox":
                {
                    sb.StrokeColor(0.4, 0.4, 0.4).LineWidth(0.5);
                    var boxS = Math.Min(fh - 2, 10 * scale);
                    sb.StrokeRect(fx + 2, pyBot + (fh - boxS) / (double)2, boxS, boxS);
                    if (fc.Checked == "checked")
                    {
                        sb.StrokeColor(0, 0, 0).LineWidth(1);
                        var bx = fx + 2;
                        var by = pyBot + (fh - boxS) / (double)2;
                        sb.Line(bx + 2, by + boxS / (double)2, bx + boxS / (double)2, by + 2);
                        sb.Line(bx + boxS / (double)2, by + 2, bx + boxS - 2, by + boxS - 2);
                    }

                    if (!string.IsNullOrEmpty(text))
                    {
                        sb.FillColor(0, 0, 0);
                        var fs = Math.Min(8 * scale, fh * 0.7);
                        sb.BeginText().Font("F1", fs).TextPos(fx + boxS + 6, pyBot + (fh - fs) / (double)2).ShowText(text).EndText();
                    }

                    break;
                }

            case "optionButton":
                {
                    var rad = Math.Min(fh / (double)2 - 1, 5 * scale);
                    var cx = fx + 2 + rad;
                    var cy = pyBot + fh / (double)2;
                    var k = 0.5523;
                    sb.StrokeColor(0.4, 0.4, 0.4).LineWidth(0.5);
                    sb.Raw($"{N(cx + rad)} {N(cy)} m {N(cx + rad)} {N(cy + rad * k)} {N(cx + rad * k)} {N(cy + rad)} {N(cx)} {N(cy + rad)} c");
                    sb.Raw($"{N(cx - rad * k)} {N(cy + rad)} {N(cx - rad)} {N(cy + rad * k)} {N(cx - rad)} {N(cy)} c");
                    sb.Raw($"{N(cx - rad)} {N(cy - rad * k)} {N(cx - rad * k)} {N(cy - rad)} {N(cx)} {N(cy - rad)} c");
                    sb.Raw($"{N(cx + rad * k)} {N(cy - rad)} {N(cx + rad)} {N(cy - rad * k)} {N(cx + rad)} {N(cy)} c S");
                    if (fc.Checked == "checked")
                    {
                        var ir = rad * 0.5;
                        sb.FillColor(0, 0, 0);
                        sb.Raw($"{N(cx + ir)} {N(cy)} m {N(cx + ir)} {N(cy + ir * k)} {N(cx + ir * k)} {N(cy + ir)} {N(cx)} {N(cy + ir)} c");
                        sb.Raw($"{N(cx - ir * k)} {N(cy + ir)} {N(cx - ir)} {N(cy + ir * k)} {N(cx - ir)} {N(cy)} c");
                        sb.Raw($"{N(cx - ir)} {N(cy - ir * k)} {N(cx - ir * k)} {N(cy - ir)} {N(cx)} {N(cy - ir)} c");
                        sb.Raw($"{N(cx + ir * k)} {N(cy - ir)} {N(cx + ir)} {N(cy - ir * k)} {N(cx + ir)} {N(cy)} c f");
                    }

                    if (!string.IsNullOrEmpty(text))
                    {
                        sb.FillColor(0, 0, 0);
                        var fs = Math.Min(8 * scale, fh * 0.7);
                        sb.BeginText().Font("F1", fs).TextPos(fx + rad * 2 + 6, pyBot + (fh - fs) / (double)2).ShowText(text).EndText();
                    }

                    break;
                }

            case "label":
            case "groupBox":
                {
                    if (!string.IsNullOrEmpty(text))
                    {
                        sb.FillColor(0, 0, 0);
                        var fs = Math.Min(9 * scale, fh * 0.7);
                        sb.BeginText().Font("F1", fs).TextPos(fx + 2, pyBot + (fh - fs) / (double)2).ShowText(text).EndText();
                    }

                    if (fc.Type == "groupBox")
                    {
                        sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.5);
                        sb.StrokeRect(fx, pyBot, fw, fh);
                    }

                    break;
                }

            case "comboBox":
            case "listBox":
                {
                    sb.FillColor(1, 1, 1);
                    sb.FillRect(fx, pyBot, fw, fh);
                    sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.5);
                    sb.StrokeRect(fx, pyBot, fw, fh);
                    if (fc.Type == "comboBox")
                    {
                        var aw = Math.Min(16 * scale, fw * 0.2);
                        sb.StrokeRect(fx + fw - aw, pyBot, aw, fh);
                        var ax = fx + fw - aw / (double)2;
                        var ay = pyBot + fh / (double)2;
                        sb.FillColor(0.3, 0.3, 0.3);
                        sb.Raw($"{N(ax - 3)} {N(ay + 2)} m {N(ax + 3)} {N(ay + 2)} l {N(ax)} {N(ay - 2)} l f");
                    }

                    break;
                }

            case "scrollBar":
            case "spinner":
                {
                    sb.FillColor(0.92, 0.92, 0.92);
                    sb.FillRect(fx, pyBot, fw, fh);
                    sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.5);
                    sb.StrokeRect(fx, pyBot, fw, fh);
                    break;
                }

            default:
                {
                    sb.StrokeColor(0.7, 0.7, 0.7).LineWidth(0.5);
                    sb.StrokeRect(fx, pyBot, fw, fh);
                    if (!string.IsNullOrEmpty(text))
                    {
                        sb.FillColor(0, 0, 0);
                        var fs = Math.Min(8 * scale, fh * 0.7);
                        sb.BeginText().Font("F1", fs).TextPos(fx + 2, pyBot + (fh - fs) / (double)2).ShowText(text).EndText();
                    }

                    break;
                }
        }

        sb.Grestore();
    }

    /* ═══════════════════════════════════════════════════════════════════════════ */
    /*  Chart PDF rendering (simplified bar/line/pie)                             */
    /* ═══════════════════════════════════════════════════════════════════════════ */
    internal static List<List<double>> PDF_CHART_PALETTE = new List<List<double>>
    {
        new List<double>
        {
            0.267,
            0.447,
            0.769
        },
        new List<double>
        {
            0.929,
            0.49,
            0.192
        },
        new List<double>
        {
            0.647,
            0.647,
            0.647
        },
        new List<double>
        {
            1,
            0.753,
            0
        },
        new List<double>
        {
            0.357,
            0.608,
            0.835
        },
        new List<double>
        {
            0.439,
            0.678,
            0.278
        }
    };
    internal static void DrawChartOnPage(StreamBuilder sb, Chart chart, Worksheet ws, double x, double y, double w, double h)
    {
        double PAD = 10;
        var plotX = x + PAD + 30;
        var plotY = y + PAD;
        var plotW = w - PAD * 2 - 40;
        var plotH = h - PAD * 2 - 20;
        List<PdfSeries> allSeries = [];
        for (int si = 0; si < chart.Series.Count; si++)
        {
            var s = chart.Series.At(si);
            var vals = ResolveChartDataValues(ws, s.Values);
            allSeries.Add(new PdfSeries { Name = s.Name ?? $"Series {Str(si + 1)}", Values = vals, Color = PDF_CHART_PALETTE.At(si % PDF_CHART_PALETTE.Count) });
        }

        if (allSeries.Count == 0 || allSeries.At(0).Values.Count == 0)
            return;
        sb.Gsave();
        if (!string.IsNullOrEmpty(chart.Title))
        {
            sb.FillColor(0, 0, 0);
            double titleFs = 10;
            var tw = TextWidthPt(chart.Title, titleFs, true);
            sb.BeginText().Font("F2", titleFs).TextPos(x + (w - tw) / (double)2, y + h - 8).ShowText(chart.Title).EndText();
        }

        var type = chart.Type;
        var allVals = allSeries.SelectMany((s) => s.Values).ToList();
        var dataMin = Math.Min(0, allVals.Min());
        var dataMax = Math.Max(1, allVals.Max());
        var dataRange = IsNonzero(dataMax - dataMin) ? dataMax - dataMin : 1;
        sb.StrokeColor(0.5, 0.5, 0.5).LineWidth(0.5);
        sb.Line(plotX, plotY, plotX, plotY + plotH);
        sb.Line(plotX, plotY, plotX + plotW, plotY);
        if (type == "pie" || type == "doughnut")
        {
            var cx = x + w / (double)2;
            var cy = y + h / (double)2;
            var radius = Math.Min(plotW, plotH) / (double)2 - 5;
            var vals = allSeries.At(0).Values.Where((v) => v > 0).ToList();
            var total = IsNonzero(vals.Aggregate(0d, (s, v) => s + v)) ? vals.Aggregate(0d, (s, v) => s + v) : 1;
            double startAngle = 0;
            for (int i = 0; i < vals.Count; i++)
            {
                var sweep = vals.At(i) / (double)total * 2 * Math.PI;
                var c = PDF_CHART_PALETTE.At(i % PDF_CHART_PALETTE.Count);
                sb.FillColor(c.At(0), c.At(1), c.At(2));
                sb.Raw($"{N(cx)} {N(cy)} m");
                var steps = Math.Max(8, (int)Math.Ceiling((double)(sweep / (double)0.2)));
                for (int s = 0; s <= steps; s++)
                {
                    var a = startAngle + sweep * s / (double)steps;
                    sb.Raw($"{N(cx + radius * Math.Cos(a))} {N(cy + radius * Math.Sin(a))} l");
                }

                sb.Raw("f");
                startAngle += sweep;
            }
        }
        else if (type.StartsWith("bar"))
        {
            var numCats = allSeries.At(0).Values.Count;
            var catH = plotH / (double)numCats;
            for (int i = 0; i < numCats; i++)
            {
                for (int si = 0; si < allSeries.Count; si++)
                {
                    var v = allSeries.At(si).Values.At(i);
                    var barW = (v - dataMin) / (double)dataRange * plotW;
                    var by = plotY + i * catH + catH * 0.1;
                    var bh = catH * 0.8 / (double)allSeries.Count;
                    var c = allSeries.At(si).Color;
                    sb.FillColor(c.At(0), c.At(1), c.At(2));
                    sb.FillRect(plotX, by + si * bh, Math.Max(0, barW), bh);
                }
            }
        }
        else if (type.StartsWith("column") || type == "stock")
        {
            var numCats = allSeries.At(0).Values.Count;
            var catW = plotW / (double)numCats;
            for (int i = 0; i < numCats; i++)
            {
                for (int si = 0; si < allSeries.Count; si++)
                {
                    var v = allSeries.At(si).Values.At(i);
                    var barH = (v - dataMin) / (double)dataRange * plotH;
                    var bx = plotX + i * catW + catW * 0.1;
                    var bw = catW * 0.8 / (double)allSeries.Count;
                    var c = allSeries.At(si).Color;
                    sb.FillColor(c.At(0), c.At(1), c.At(2));
                    sb.FillRect(bx + si * bw, plotY, bw, Math.Max(0, barH));
                }
            }
        }
        else
        {
            foreach (var series in allSeries)
            {
                List<List<double>> pts = series.Values.Select((v, i) => new List<double> { plotX + i / (double)(series.Values.Count - 1 != 0 ? series.Values.Count - 1 : 1) * plotW, plotY + (v - dataMin) / (double)dataRange * plotH }).ToList();
                sb.StrokeColor(series.Color.At(0), series.Color.At(1), series.Color.At(2)).LineWidth(1.5);
                if (pts.Count >= 2)
                {
                    var path = $"{N(pts.At(0).At(0))} {N(pts.At(0).At(1))} m";
                    for (int i = 1; i < pts.Count; i++)
                        path += $" {N(pts.At(i).At(0))} {N(pts.At(i).At(1))} l";
                    if (type.StartsWith("area"))
                    {
                        path += $" {N(pts.At(pts.Count - 1).At(0))} {N(plotY)} l {N(pts.At(0).At(0))} {N(plotY)} l";
                        sb.FillColor(series.Color.At(0), series.Color.At(1), series.Color.At(2));
                        sb.Raw(path + " f");
                    }
                    else
                    {
                        sb.Raw(path + " S");
                    }
                }

                if (type.StartsWith("scatter") || type == "bubble")
                {
                    sb.FillColor(series.Color.At(0), series.Color.At(1), series.Color.At(2));
                    foreach (var item10 in pts)
                    {
                        var px = item10.At(0);
                        var py = item10.At(1);
                        sb.FillRect(px - 2, py - 2, 4, 4);
                    }
                }
            }
        }

        sb.Grestore();
    }

    internal static List<double> ResolveChartDataValues(Worksheet ws, string @ref)
    {
        List<double> vals = [];
        string part = @ref.Contains("!") ? @ref.SplitParts("!").At(1) : @ref;
        var clean = part.ReplaceMatch(Rx("\\$", "g"), "");
        var m = clean.MatchGroups(Rx("^([A-Z]+)(\\d+):([A-Z]+)(\\d+)$", ""));
        if (m == null)
            return vals;
        var c1 = Helpers.ColLetterToIndex(m.At(1));
        var r1 = ParseInt(m.At(2), 10);
        var c2 = Helpers.ColLetterToIndex(m.At(3));
        var r2 = ParseInt(m.At(4), 10);
        for (int r = r1; r <= r2; r++)
        {
            for (int c = c1; c <= c2; c++)
            {
                var cell = ws.GetCell(r, c);
                vals.Add(cell?.Value is CellValue.Number(var number) ? number : 0);
            }
        }

        return vals;
    }

    /* Generate a minimal empty PDF */
    internal static byte[] EmptyPdf(PdfExportOptions options)
    {
        var doc = new PdfDoc();
        var catalogId = doc.Alloc();
        var pagesId = doc.Alloc();
        var paperKey = options.PaperSize ?? "a4";
        var orientation = options.Orientation ?? "portrait";
        var parts12 = PAPER_SIZES.GetValueOrDefault(paperKey) ?? PAPER_SIZES["a4"];
        var pw = parts12.At(0);
        var ph = parts12.At(1);
        double pageW = orientation == "landscape" ? ph : pw;
        double pageH = orientation == "landscape" ? pw : ph;
        var fontId = doc.Add("<</Type/Font/Subtype/Type1/BaseFont/Helvetica>>");
        var sb = new StreamBuilder();
        sb.BeginText().Font("F1", 12).FillColor(0.5, 0.5, 0.5);
        sb.TextPos(pageW / (double)2 - 40, pageH / (double)2);
        sb.ShowText("Empty worksheet").EndText();
        var streamData = sb.ToBytes();
        var contentId = doc.AddDeflated("<<", streamData);
        var pageId = doc.Add($"<</Type/Page/Parent {Str(pagesId)} 0 R/MediaBox[0 0 {N(pageW)} {N(pageH)}]" + $"/Contents {Str(contentId)} 0 R/Resources<</Font<</F1 {Str(fontId)} 0 R>>>>>>");
        doc.Set(pagesId, $"<</Type/Pages/Kids[{Str(pageId)} 0 R]/Count 1>>");
        doc.Set(catalogId, $"<</Type/Catalog/Pages {Str(pagesId)} 0 R>>");
        return doc.Build(catalogId);
    }
}

public record PdfExportOptionsMarginInfo
{
    public double? Top { get; set; }
    public double? Bottom { get; set; }
    public double? Left { get; set; }
    public double? Right { get; set; }
}

public record ParseJpegResult
{
    public double Width { get; set; }
    public double Height { get; set; }
}

public record CellImgResourceInfo
{
    public string Name { get; set; }
    public int Id { get; set; }
}

public record PageRowInfo
{
    public int SheetRow { get; set; }
    public double Height { get; set; }
    public double Ri { get; set; }
}

public record MarInfo
{
    public double Right { get; set; }
    public double Bottom { get; set; }
    public double Left { get; set; }
    public double Top { get; set; }
}

public record SheetPageRow
{
    public int SheetRow { get; set; }
    public double Height { get; set; }
}

public record ResolveImagePosResult
{
    public double X { get; set; }
    public double Y { get; set; }
    public double W { get; set; }
    public double H { get; set; }
}

internal record PdfSeries
{
    public string Name { get; set; }
    public List<double> Values { get; set; }
    public List<double> Color { get; set; }
}
