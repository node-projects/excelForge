// Corresponds to src/utils/xmlParser.ts
using static ExcelForge.Conversions;
using static ExcelForge.XmlParser;

namespace ExcelForge;

/*
 * Lightweight XML parser.
 *
 * Produces a simple node tree that:
 *  - Preserves ALL original content (including unknown elements and attributes)
 *  - Supports fast attribute and child lookups
 *  - Can be serialised back to XML with minimal changes (roundtrip-safe)
 */
public record XmlNode
{
    public string Tag { get; set; }
    public Dictionary<string, string> Attrs { get; set; }
    public List<XmlNode> Children { get; set; }
    public string Text { get; set; }
    /* The original raw XML string for this subtree (set on parse, cleared on mutation) */
    internal string Raw { get; set; }
    /* Namespace prefix map inherited from ancestors */
    internal Dictionary<string, string> Ns { get; set; }
}

public static partial class XmlParser
{
    // ─── Serialise ────────────────────────────────────────────────────────────────
    public static string NodeToXml(XmlNode node)
    {
        var attrs = Entries(node.Attrs).Select((item1) =>
        {
            var (k, v) = item1;
            return $"{Str(k)}=\"{EscAttr(v)}\"";
        }).JoinText(" ");
        string open = !string.IsNullOrEmpty(attrs) ? $"<{Str(node.Tag)} {Str(attrs)}" : $"<{Str(node.Tag)}";
        var inner = (node.Text ?? "") + node.Children.Select(NodeToXml).JoinText("");
        if (string.IsNullOrEmpty(inner))
            return $"{Str(open)}/>";
        return $"{Str(open)}>{Str(inner)}</{Str(node.Tag)}>";
    }

    internal static string EscAttr(string s)
    {
        return s.ReplaceMatch(Rx("&", "g"), "&amp;").ReplaceMatch(Rx("\"", "g"), "&quot;").ReplaceMatch(Rx("<", "g"), "&lt;").ReplaceMatch(Rx(">", "g"), "&gt;");
    }

    // ─── Parse ────────────────────────────────────────────────────────────────────
    /* Parse an XML string into a node tree */
    public static XmlNode ParseXml(string xml)
    {
        List<XmlNode> root = [];
        List<XmlNode> stack = [];
        var i = 0;
        // Strip XML declaration
        if (xml.StartsWith("<?"))
        {
            var end = xml.IndexOf("?>");
            i = end + 2;
        }

        while (i < xml.Length)
        {
            if (xml.CharAt(i) != "<")
            {
                // text node
                var end10 = xml.IndexOf("<", i);
                string text = end10 < 0 ? xml.SliceRange(i) : xml.SliceRange(i, end10);
                if (stack.Count != 0 && (!string.IsNullOrEmpty(text.Trim()) ||
                    stack[^1].Attrs.GetValueOrDefault("xml:space") == "preserve" || LocalName(stack[^1].Tag) == "v"))
                {
                    var top = stack.At(stack.Count - 1);
                    top.Text = (top.Text ?? "") + DecodeEntities(text);
                }

                i = end10 < 0 ? xml.Length : end10;
                continue;
            }

            // Comment or CDATA
            if (xml.StartsWith("<!--", i))
            {
                var end11 = xml.IndexOf("-->", i);
                if (stack.Count != 0)
                {
                    var top = stack.At(stack.Count - 1);
                    top.Text = (top.Text ?? "") + xml.SliceRange(i, end11 + 3);
                }

                i = end11 + 3;
                continue;
            }

            if (xml.StartsWith("<![CDATA[", i))
            {
                var end12 = xml.IndexOf("]]>", i);
                var cdata = xml.SliceRange(i + 9, end12);
                if (stack.Count != 0)
                {
                    var top = stack.At(stack.Count - 1);
                    top.Text = (top.Text ?? "") + cdata;
                }

                i = end12 + 3;
                continue;
            }

            // Closing tag
            if (xml.CharAt(i + 1) == "/")
            {
                var end13 = xml.IndexOf(">", i);
                var node14 = stack.Pop();
                if (stack.Count != 0)
                {
                    stack.At(stack.Count - 1).Children.Add(node14);
                }
                else
                {
                    root.Add(node14);
                }

                i = end13 + 1;
                continue;
            }

            // Processing instruction
            if (xml.CharAt(i + 1) == "?")
            {
                var end15 = xml.IndexOf("?>", i);
                i = end15 + 2;
                continue;
            }

            // Opening tag
            var end = FindTagEnd(xml, i);
            var raw = xml.SliceRange(i + 1, end);
            var selfClose = raw.EndsWith("/");
            string tagContent = selfClose ? raw.SliceRange(0, -1).Trim() : raw.Trim();
            var parts3 = ParseTag(tagContent);
            var tag = parts3.Tag;
            var attrs = parts3.Attrs;
            XmlNode node = new XmlNode
            {
                Tag = tag,
                Attrs = attrs,
                Children = new List<XmlNode>()
            };
            if (selfClose)
            {
                if (stack.Count != 0)
                {
                    stack.At(stack.Count - 1).Children.Add(node);
                }
                else
                {
                    root.Add(node);
                }
            }
            else
            {
                stack.Add(node);
            }

            i = end + 1;
        }

        // Drain remaining stack (malformed XML tolerance)
        while (stack.Count > 1)
        {
            var node = stack.Pop();
            stack.At(stack.Count - 1).Children.Add(node);
        }

        if (stack.Count == 1)
            root.Add(stack.At(0));
        if (root.Count == 0)
            throw new InvalidOperationException("Empty XML document");
        return root.At(0);
    }

    internal static int FindTagEnd(string xml, int start)
    {
        string inQuote = null;
        for (int i = start + 1; i < xml.Length; i++)
        {
            var c = xml.CharAt(i);
            if (!string.IsNullOrEmpty(inQuote))
            {
                if (c == inQuote)
                    inQuote = null;
            }
            else if (c == "\"" || c == "'")
                inQuote = c;
            else if (c == ">")
                return i;
        }

        return xml.Length - 1;
    }

    internal static ParseTagResult ParseTag(string s)
    {
        Dictionary<string, string> attrs = [];
        // tag name is up to first whitespace
        var spaceIdx = Rx("\\s").Match(s) is { Success: true } space ? space.Index : -1;
        string tag = spaceIdx < 0 ? s : s.SliceRange(0, spaceIdx);
        if (spaceIdx < 0)
            return new ParseTagResult
            {
                Tag = tag,
                Attrs = attrs
            };
        var rest = s.SliceRange(spaceIdx);
        var re = Rx("(\\S+?)\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", "g");
        foreach (var m in re.MatchRows(rest))
        {
            attrs[m.At(1)] = DecodeEntities((m.At(2) ?? m.At(3)) ?? "");
        }

        return new ParseTagResult
        {
            Tag = tag,
            Attrs = attrs
        };
    }

    internal static string DecodeEntities(string s)
    {
        return s.ReplaceMatch(Rx("&amp;", "g"), "&").ReplaceMatch(Rx("&lt;", "g"), "<").ReplaceMatch(Rx("&gt;", "g"), ">").ReplaceMatch(Rx("&quot;", "g"), "\"").ReplaceMatch(Rx("&apos;", "g"), "'").ReplaceMatch(Rx("&#(\\d+);", "g"), (_, n) => CharString(ParseInt(n, 10))).ReplaceMatch(Rx("&#x([0-9a-fA-F]+);", "g"), (_, h) => CharString(ParseInt(h, 16)));
    }

    // ─── Query helpers ────────────────────────────────────────────────────────────
    /* Find first child with given local tag name (ignores namespace prefix) */
    public static XmlNode Child(XmlNode node, string localTag)
    {
        return node.Children.Find((c) => LocalName(c.Tag) == localTag);
    }

    /* Find all children with given local tag name */
    public static List<XmlNode> Children(XmlNode node, string localTag)
    {
        return node.Children.Where((c) => LocalName(c.Tag) == localTag).ToList();
    }

    /* Get attribute value, checking both prefixed and unprefixed */
    public static string Attr(XmlNode node, string name)
    {
        if (node.Attrs.GetValueOrDefault(name) != null)
            return node.Attrs.GetValueOrDefault(name);
        // Try without namespace prefix
        var local = LocalName(name);
        foreach (var item4 in Entries(node.Attrs))
        {
            var (k, v) = item4;
            if (LocalName(k) == local)
                return v;
        }

        return null;
    }

    /* Strip namespace prefix */
    public static string LocalName(string tag)
    {
        var colon = tag.IndexOf(":");
        return colon < 0 ? tag : tag.SliceRange(colon + 1);
    }

    /* Walk all descendants depth-first */
    public static void Walk(XmlNode node, Action<XmlNode> fn)
    {
        fn(node);
        foreach (var c in node.Children)
        {
            Walk(c, fn);
        }
    }

    /* Find first descendant matching predicate */
    public static XmlNode Find(XmlNode node, Func<XmlNode, bool> pred)
    {
        if (pred(node))
            return node;
        foreach (var c in node.Children)
        {
            var r = Find(c, pred);
            if (r != null)
                return r;
        }

        return null;
    }

    /* Find all descendants matching predicate */
    public static List<XmlNode> FindAll(XmlNode node, Func<XmlNode, bool> pred)
    {
        List<XmlNode> results = [];
        Walk(node, (n) =>
        {
            if (pred(n))
                results.Add(n);
        });
        return results;
    }
}

public record ParseTagResult
{
    public string Tag { get; set; }
    public Dictionary<string, string> Attrs { get; set; }
}
