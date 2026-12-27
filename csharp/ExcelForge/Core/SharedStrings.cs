// Corresponds to src/core/SharedStrings.ts
using static ExcelForge.Conversions;
using static ExcelForge.SharedStringsFunctions;

namespace ExcelForge;

public class SharedStrings
{
    private Dictionary<string, int> Table = [];
    private List<string> Strings = [];
    private int _count = 0;
    public int Count => _count;
    public int UniqueCount => Strings.Count;

    public int Intern(string s)
    {
        _count++;
        var existing = Table.GetOptional(s);
        if (existing != null)
            return existing.Value;
        var idx = Strings.Count;
        Strings.Add(s);
        Table[s] = idx;
        return idx;
    }

    public int InternRichText(List<RichTextRun> runs)
    {
        var key = Json(runs);
        _count++;
        var existing = Table.GetOptional(key);
        if (existing != null)
            return existing.Value;
        var xml = runs.Select((r) =>
        {
            string rPr = r.Font != null ? RichFontXml(r.Font) : "";
            return $"<r>{Str(rPr)}<t xml:space=\"preserve\">{Helpers.EscapeXml(r.Text)}</t></r>";
        }).JoinText("");
        var idx = Strings.Count;
        // store the raw XML for rich text (prefixed so we can detect it)
        Strings.Add("\u0000RICH\u0000" + xml);
        Table[key] = idx;
        return idx;
    }

    public string ToXml()
    {
        var items = Strings.Select((s) =>
        {
            if (s.StartsWith("\u0000RICH\u0000"))
            {
                return $"<si>{s.SliceRange(6)}</si>";
            }

            // Preserve leading/trailing spaces with xml:space
            var needsSpace = s != s.Trim() || s.Contains("\n");
            return $"<si><t{Str(needsSpace ? " xml:space=\"preserve\"" : "")}>{Helpers.EscapeXml(s)}</t></si>";
        }).JoinText("");
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"{Str(_count)}\" uniqueCount=\"{Str(Strings.Count)}\">\n{Str(items)}\n</sst>";
    }
}

public static partial class SharedStringsFunctions
{
    internal static string RichFontXml(Font f)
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
        if (IsNonzero(f.Size))
            parts.Add($"<sz val=\"{Str(f.Size)}\"/>");
        if (!string.IsNullOrEmpty(f.Color))
        {
            if (f.Color.StartsWith("theme:"))
                parts.Add($"<color theme=\"{f.Color.SliceRange(6)}\"/>");
            else
                parts.Add($"<color rgb=\"{Str(f.Color.StartsWith("#") ? "FF" + f.Color.SliceRange(1) : f.Color)}\"/>");
        }

        if (!string.IsNullOrEmpty(f.Name))
            parts.Add($"<name val=\"{Helpers.EscapeXml(f.Name)}\"/>");
        return parts.Count != 0 ? $"<rPr>{parts.JoinText("")}</rPr>" : "";
    }
}
