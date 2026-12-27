// Corresponds to src/utils/helpers.ts
using static ExcelForge.Conversions;
using static ExcelForge.Helpers;

namespace ExcelForge;

public static partial class Helpers
{
    /* Convert column index (1-based) to letter(s): 1→A, 27→AA */
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<int, string> _colCache = new();
    public static string ColIndexToLetter(int n)
    {
        if (_colCache.TryGetValue(n, out var cached))
            return cached;
        var s = "";
        var v = n;
        while (v > 0)
        {
            var r = (v - 1) % 26;
            s = CharString(65 + r) + s;
            v = (int)Math.Floor((double)((v - 1) / (double)26));
        }

        _colCache[n] = s;
        return s;
    }

    /* Convert column letter(s) to 1-based index: A→1, AA→27 */
    public static int ColLetterToIndex(string col)
    {
        var n = 0;
        for (int i = 0; i < col.Length; i++)
        {
            n = n * 26 + ((int)col[i] - 64);
        }

        return n;
    }

    /* "A1" → { row: 1, col: 1 } */
    public static CellPosition CellRefToIndices(string @ref)
    {
        var m = @ref.MatchGroups(Rx("^(\\$?)([A-Z]+)(\\$?)(\\d+)$", ""));
        if (m == null)
            throw new InvalidOperationException($"Invalid cell ref: {Str(@ref)}");
        return new CellPosition
        {
            Col = ColLetterToIndex(m.At(2)),
            Row = ParseInt(m.At(4), 10)
        };
    }

    /* { row: 1, col: 1 } → "A1" */
    public static string IndicesToCellRef(int row, int col, bool abs = false)
    {
        string a = abs ? "$" : "";
        return $"{Str(a)}{ColIndexToLetter(col)}{Str(a)}{Str(row)}";
    }

    /* "A1:C3" → { startRow, startCol, endRow, endCol } */
    public static CellRange ParseRange(string range)
    {
        var parts1 = range.SplitParts(":");
        var start = parts1.At(0);
        var end = parts1.At(1);
        var s = CellRefToIndices(start.ReplaceMatch(Rx("\\$", "g"), ""));
        CellPosition e = !string.IsNullOrEmpty(end) ? CellRefToIndices(end.ReplaceMatch(Rx("\\$", "g"), "")) : s;
        return new CellRange
        {
            StartRow = s.Row,
            StartCol = s.Col,
            EndRow = e.Row,
            EndCol = e.Col
        };
    }

    /* Escape XML entities (single-pass) */
    internal static Dictionary<string, string> _xmlEsc = new Dictionary<string, string>
    {
        ["&"] = "&amp;",
        ["<"] = "&lt;",
        [">"] = "&gt;",
        ["\""] = "&quot;",
        ["'"] = "&apos;"
    };
    internal static Regex _xmlRe = Rx("[&<>\"']", "g");
    public static string EscapeXml(string s)
    {
        return _xmlRe.IsMatch(s) ? s.ReplaceMatch(_xmlRe, (ch) => _xmlEsc.GetValueOrDefault(ch)) : s;
    }

    /* Build XML attribute string from object, skipping undefined */
    public static string XmlAttrs(Dictionary<string, CellValue> attrs)
    {
        return Entries(attrs).Where((item4) =>
        {
            var (_, v) = item4;
            return v != null;
        }).Select((item2) =>
        {
            var (k, v) = item2;
            return $"{Str(k)}=\"{EscapeXml(Str(v))}\"";
        }).JoinText(" ");
    }

    /* Wrap content in an XML tag */
    public static string XmlTag(string tag, Dictionary<string, CellValue> attrs, string content = null)
    {
        var a = XmlAttrs(attrs);
        string open = !string.IsNullOrEmpty(a) ? $"<{Str(tag)} {Str(a)}" : $"<{Str(tag)}";
        if (content == null)
            return $"{Str(open)}/>";
        return $"{Str(open)}>{Str(content)}</{Str(tag)}>";
    }

    internal static Encoding enc = Encoding.UTF8;
    public static byte[] StrToBytes(string s)
    {
        return enc.GetBytes(s);
    }

    /* Convert Date to Excel serial number */
    public static double DateToSerial(DateTime d, bool date1904 = false)
    {
        double epoch = date1904 ? UtcMilliseconds(1904, 0, 1) : UtcMilliseconds(1899, 11, 30);
        var serial = (Milliseconds(d) - epoch) / (double)86400000;
        // Excel wrongly treats 1900 as leap year; adjust
        return date1904 ? serial : (serial >= 60 ? serial : serial);
    }

    /* Simple deep clone via JSON (for style objects) */
    public static T DeepClone<T>(T v)
    {
        return ParseJson<T>(Json(v));
    }

    /* Generate a unique ID-safe name */
    internal static int _id = 1;
    public static string Uid()
    {
        return $"ef_{Str(_id++)}";
    }

    /* Convert EMU to pixels (assuming 96 dpi) */
    public static double EmuToPx(double emu)
    {
        return emu / (double)914400 * 96;
    }

    public static int PxToEmu(double px)
    {
        return Round(px * 914400 / (double)96);
    }

    /* Convert column width (Excel units) to EMU */
    public static double ColWidthToEmu(double w, double charWidth = 7)
    {
        return PxToEmu(Round(w * charWidth));
    }

    /* Convert row height (pt) to EMU */
    public static double RowHeightToEmu(double h)
    {
        return PxToEmu(Round(h * 4 / (double)3));
    }

    /* Decode base64 string to Uint8Array */
    public static byte[] Base64ToBytes(string b64)
    {
        var bin = Atob(b64);
        var @out = new byte[bin.Length];
        for (int i = 0; i < bin.Length; i++)
            @out[i] = (byte)((int)bin[i]);
        return @out;
    }

    /* Encode Uint8Array to base64 */
    public static string BytesToBase64(byte[] data)
    {
        // Process in chunks to avoid call stack limits on String.fromCharCode.apply
        List<string> chunks = [];
        for (int i = 0; i < data.Length; i += 8192)
        {
            chunks.Add(Encoding.Latin1.GetString(data.SliceRange(i, i + 8192)));
        }

        return Btoa(chunks.JoinText(""));
    }

    // ─── R1C1 Reference Style ─────────────────────────────────────────────────────
    /*
     * Convert an A1 reference to R1C1 notation (relative to a base cell).
     * e.g. a1ToR1C1("C3", 1, 1) → "R[2]C[2]"
     *      a1ToR1C1("$C$3", 1, 1) → "R3C3"
     */
    public static string A1ToR1C1(string @ref, int baseRow, int baseCol)
    {
        var m = @ref.MatchGroups(Rx("^(\\$?)([A-Z]+)(\\$?)(\\d+)$", ""));
        if (m == null)
            return @ref;
        var colAbs = m.At(1) == "$";
        var col = ColLetterToIndex(m.At(2));
        var rowAbs = m.At(3) == "$";
        var row = ParseInt(m.At(4), 10);
        string rPart = rowAbs ? $"R{Str(row)}" : (row == baseRow ? "R" : $"R[{Str(row - baseRow)}]");
        string cPart = colAbs ? $"C{Str(col)}" : (col == baseCol ? "C" : $"C[{Str(col - baseCol)}]");
        return rPart + cPart;
    }

    /*
     * Convert R1C1 notation back to A1 (relative to a base cell).
     * e.g. r1c1ToA1("R[2]C[2]", 1, 1) → "C3"
     *      r1c1ToA1("R3C3", 1, 1) → "$C$3"
     */
    public static string R1C1ToA1(string @ref, int baseRow, int baseCol)
    {
        var m = @ref.MatchGroups(Rx("^R(\\[(-?\\d+)\\]|(\\d+))?C(\\[(-?\\d+)\\]|(\\d+))?$", ""));
        if (m == null)
            return @ref;
        int row = default;
        bool rowAbs = default;
        int col = default;
        bool colAbs = default;
        if (m.At(3) != null)
        {
            row = ParseInt(m.At(3), 10);
            rowAbs = true;
        }
        else if (m.At(2) != null)
        {
            row = baseRow + ParseInt(m.At(2), 10);
            rowAbs = false;
        }
        else
        {
            row = baseRow;
            rowAbs = false;
        }

        if (m.At(6) != null)
        {
            col = ParseInt(m.At(6), 10);
            colAbs = true;
        }
        else if (m.At(5) != null)
        {
            col = baseCol + ParseInt(m.At(5), 10);
            colAbs = false;
        }
        else
        {
            col = baseCol;
            colAbs = false;
        }

        return $"{Str(colAbs ? "$" : "")}{ColIndexToLetter(col)}{Str(rowAbs ? "$" : "")}{Str(row)}";
    }

    /*
     * Convert a formula's references from A1 to R1C1 notation.
     * baseRow/baseCol is the cell containing the formula.
     */
    public static string FormulaToR1C1(string formula, int baseRow, int baseCol)
    {
        return formula.ReplaceMatch(Rx("(\\$?)([A-Z]+)(\\$?)(\\d+)", "g"), (m, d1, c, d2, r) => A1ToR1C1($"{Str(d1)}{Str(c)}{Str(d2)}{Str(r)}", baseRow, baseCol));
    }

    /*
     * Convert a formula's references from R1C1 to A1 notation.
     */
    public static string FormulaFromR1C1(string formula, int baseRow, int baseCol)
    {
        return formula.ReplaceMatch(Rx("R(\\[(-?\\d+)\\]|(\\d+))?C(\\[(-?\\d+)\\]|(\\d+))?", "g"), (m) => R1C1ToA1(m, baseRow, baseCol));
    }
}
