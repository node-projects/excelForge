// Corresponds to src/core/properties.ts
using static ExcelForge.Conversions;
using static ExcelForge.Properties;

namespace ExcelForge;

/*
 * Extended & custom workbook properties.
 *
 * Sources:
 *  - OOXML §22.2  — Core properties  (docProps/core.xml)
 *  - OOXML §15.2.12 — Extended properties (docProps/app.xml)
 *  - OOXML §22.3  — Custom properties (docProps/custom.xml)
 */
// ─── Core properties (dc / cp namespace) ─────────────────────────────────────
public record CoreProperties
{
    public string Title { get; set; }
    public string Subject { get; set; }
    public string Creator { get; set; }
    public string Keywords { get; set; }
    public string Description { get; set; }
    public string LastModifiedBy { get; set; }
    public string Revision { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }
    public string Category { get; set; }
    public string ContentStatus { get; set; }
    public string Language { get; set; }
    public string Identifier { get; set; }
    public string Version { get; set; }
}

// ─── Extended properties (vt namespace, app.xml) ─────────────────────────────
public record ExtendedProperties
{
    /* Application that created the file, e.g. "Microsoft Excel" */
    public string Application { get; set; }
    /* Application version string, e.g. "16.0300" */
    public string AppVersion { get; set; }
    /* Company name */
    public string Company { get; set; }
    /* Manager name */
    public string Manager { get; set; }
    /* Doc security level (0 = none) */
    public int? DocSecurity { get; set; }
    public bool? ScaleCrop { get; set; }
    public bool? LinksUpToDate { get; set; }
    public bool? SharedDoc { get; set; }
    public bool? HyperlinksChanged { get; set; }
    /* Names of the sheets in display order */
    public List<HeadingPair> HeadingPairs { get; set; }
    /* Flat list of part titles (sheet names) */
    public List<string> TitlesOfParts { get; set; }
    /* Number of characters (not always set) */
    public int? Characters { get; set; }
    public int? CharactersByWord { get; set; }
    /* Word count */
    public int? Words { get; set; }
    /* Line count */
    public int? Lines { get; set; }
    /* Paragraph count */
    public int? Paragraphs { get; set; }
    /* Page count */
    public int? Pages { get; set; }
    /* Slide count */
    public int? Slides { get; set; }
    /* Note count */
    public int? Notes { get; set; }
    /* Hidden slide count */
    public int? HiddenSlides { get; set; }
    /* Multimedia clip count */
    public int? MmClips { get; set; }
    /* Template used */
    public string Template { get; set; }
    /* Presentation format */
    public string PresentationFormat { get; set; }
    /* Total editing time (100-nanosecond intervals) */
    public int? TotalTime { get; set; }
    /* Digital signature */
    public bool? DigitalSignature { get; set; }
    /* Hyperlink base URL */
    public string HyperlinkBase { get; set; }
}

public record HeadingPair
{
    public string Name { get; set; }
    public int Count { get; set; }
}

public abstract record CustomPropValue
{
    private CustomPropValue()
    {
    }

    public sealed record Text(string Value) : CustomPropValue;
    public sealed record Integer(int Value) : CustomPropValue;
    public sealed record Decimal(double Value) : CustomPropValue;
    public sealed record Boolean(bool Value) : CustomPropValue;
    public sealed record Date(DateTime Value) : CustomPropValue;
    public sealed record Real(double Value) : CustomPropValue;
    public sealed record Long(long Value) : CustomPropValue;
    public sealed record Error(string Value) : CustomPropValue;
}

public record CustomProperty
{
    public string Name { get; set; }
    public CustomPropValue Value { get; set; }
}

// ─── Combined "all properties" container ─────────────────────────────────────
public record WorkbookAllProperties
{
    public CoreProperties Core { get; set; }
    public ExtendedProperties Extended { get; set; }
    public List<CustomProperty> Custom { get; set; }
}

public static partial class Properties
{
    internal static string IsoDate(DateTime d)
    {
        return IsoDateString(d);
    }

    public static string BuildCoreXml(CoreProperties p)
    {
        string t(string tag, string val)
        {
            return val != null ? $"<{Str(tag)}>{Helpers.EscapeXml(val)}</{Str(tag)}>" : "";
        }

        string dt(string tag, DateTime? val)
        {
            return val != null ? $"<{Str(tag)} xsi:type=\"dcterms:W3CDTF\">{IsoDate(val.Value)}</{Str(tag)}>" : "";
        }

        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<cp:coreProperties\n  xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\"\n  xmlns:dc=\"http://purl.org/dc/elements/1.1/\"\n  xmlns:dcterms=\"http://purl.org/dc/terms/\"\n  xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">\n{t("dc:title", p.Title)}\n{t("dc:subject", p.Subject)}\n{t("dc:creator", p.Creator)}\n{t("cp:keywords", p.Keywords)}\n{t("dc:description", p.Description)}\n{t("cp:lastModifiedBy", p.LastModifiedBy)}\n{t("cp:revision", p.Revision ?? "1")}\n{t("dc:language", p.Language)}\n{t("dc:identifier", p.Identifier)}\n{t("cp:version", p.Version)}\n{t("cp:category", p.Category)}\n{t("cp:contentStatus", p.ContentStatus)}\n{dt("dcterms:created", p.Created ?? DateTime.UtcNow)}\n{dt("dcterms:modified", p.Modified ?? DateTime.UtcNow)}\n</cp:coreProperties>";
    }

    public static string BuildAppXml(ExtendedProperties p, string extraRaw = null)
    {
        string t(string tag, object val)
        {
            return val != null ? $"<{Str(tag)}>{Helpers.EscapeXml(Str(val))}</{Str(tag)}>" : "";
        }

        var headingPairsXml = "";
        var titlesXml = "";
        if ((p.HeadingPairs?.Count ?? 0) != 0)
        {
            var pairs = p.HeadingPairs.Select((hp) => $"<vt:variant><vt:lpstr>{Helpers.EscapeXml(hp.Name)}</vt:lpstr></vt:variant>" + $"<vt:variant><vt:i4>{Str(hp.Count)}</vt:i4></vt:variant>").JoinText("");
            headingPairsXml = $"<HeadingPairs><vt:vector size=\"{Str(p.HeadingPairs.Count * 2)}\" baseType=\"variant\">{Str(pairs)}</vt:vector></HeadingPairs>";
        }

        if ((p.TitlesOfParts?.Count ?? 0) != 0)
        {
            var titles = p.TitlesOfParts.Select((s) => $"<vt:lpstr>{Helpers.EscapeXml(s)}</vt:lpstr>").JoinText("");
            titlesXml = $"<TitlesOfParts><vt:vector size=\"{Str(p.TitlesOfParts.Count)}\" baseType=\"lpstr\">{Str(titles)}</vt:vector></TitlesOfParts>";
        }

        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\"\n  xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">\n{t("Application", p.Application ?? "ExcelForge")}\n{t("AppVersion", p.AppVersion)}\n{t("Company", p.Company)}\n{t("Manager", p.Manager)}\n{t("DocSecurity", p.DocSecurity ?? 0)}\n{t("ScaleCrop", p.ScaleCrop ?? false)}\n{t("LinksUpToDate", p.LinksUpToDate ?? false)}\n{t("SharedDoc", p.SharedDoc ?? false)}\n{t("HyperlinksChanged", p.HyperlinksChanged ?? false)}\n{t("Characters", p.Characters)}\n{t("CharactersWithSpaces", p.CharactersByWord)}\n{t("Words", p.Words)}\n{t("Lines", p.Lines)}\n{t("Paragraphs", p.Paragraphs)}\n{t("Pages", p.Pages)}\n{t("Slides", p.Slides)}\n{t("Notes", p.Notes)}\n{t("HiddenSlides", p.HiddenSlides)}\n{t("MMClips", p.MmClips)}\n{t("Template", p.Template)}\n{t("PresentationFormat", p.PresentationFormat)}\n{t("TotalTime", p.TotalTime)}\n{t("HyperlinkBase", p.HyperlinkBase)}\n{Str(headingPairsXml)}\n{Str(titlesXml)}\n{Str(extraRaw ?? "")}\n</Properties>";
    }

    public static string BuildCustomXml(List<CustomProperty> props)
    {
        var pid = 2;
        var items = props.Select((p) =>
        {
            string valXml = default;
            switch (p.Value)
            {
                case CustomPropValue.Text v:
                    {
                        valXml = $"<vt:lpwstr>{Helpers.EscapeXml(v.Value)}</vt:lpwstr>";
                        break;
                    }

                case CustomPropValue.Integer v:
                    {
                        valXml = $"<vt:i4>{Str(v.Value)}</vt:i4>";
                        break;
                    }

                case CustomPropValue.Decimal v:
                    {
                        valXml = $"<vt:decimal>{Str(v.Value)}</vt:decimal>";
                        break;
                    }

                case CustomPropValue.Boolean v:
                    {
                        valXml = $"<vt:bool>{Str(v.Value)}</vt:bool>";
                        break;
                    }

                case CustomPropValue.Date v:
                    {
                        valXml = $"<vt:filetime>{IsoDateString(v.Value)}</vt:filetime>";
                        break;
                    }

                case CustomPropValue.Real v:
                    {
                        valXml = $"<vt:r8>{Str(v.Value)}</vt:r8>";
                        break;
                    }

                case CustomPropValue.Long v:
                    {
                        valXml = $"<vt:i8>{Str(v.Value)}</vt:i8>";
                        break;
                    }

                case CustomPropValue.Error v:
                    {
                        valXml = $"<vt:error>{Helpers.EscapeXml(v.Value)}</vt:error>";
                        break;
                    }

                default:
                    {
                        valXml = "<vt:lpwstr></vt:lpwstr>";
                        break;
                    }
            }

            return $"<property fmtid=\"{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}\" pid=\"{Str(pid++)}\" name=\"{Helpers.EscapeXml(p.Name)}\">{Str(valXml)}</property>";
        }).ToList();
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties\"\n  xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">\n{items.JoinText("\n")}\n</Properties>";
    }

    public static CoreProperties ParseCoreXml(string xml)
    {
        var root = XmlParser.ParseXml(xml);
        string g(string tag)
        {
            var n = root.Children.Find((c) => XmlParser.LocalName(c.Tag) == tag);
            return n?.Text ?? n?.Children.At(0)?.Text;
        }

        DateTime? gDate(string tag)
        {
            var s = g(tag);
            return !string.IsNullOrEmpty(s) ? MakeDate(s) : null;
        }

        return new CoreProperties
        {
            Title = g("title"),
            Subject = g("subject"),
            Creator = g("creator"),
            Keywords = g("keywords"),
            Description = g("description"),
            LastModifiedBy = g("lastModifiedBy"),
            Revision = g("revision"),
            Created = gDate("created"),
            Modified = gDate("modified"),
            Category = g("category"),
            ContentStatus = g("contentStatus"),
            Language = g("language"),
            Identifier = g("identifier"),
            Version = g("version")
        };
    }

    public static ParseAppXmlResult ParseAppXml(string xml)
    {
        var root = XmlParser.ParseXml(xml);
        string g(string tag)
        {
            return root.Children.Find((c) => XmlParser.LocalName(c.Tag) == tag)?.Text;
        }

        int? gNum(string tag)
        {
            var v = g(tag);
            return v != null ? (int)ToNumber(v) : null;
        }

        bool? gBool(string tag)
        {
            var v = g(tag);
            return v != null ? v == "true" || v == "1" : null;
        }

        // Parse heading pairs
        List<HeadingPair> headingPairs = default;
        var hpNode = root.Children.Find((c) => XmlParser.LocalName(c.Tag) == "HeadingPairs");
        if (hpNode != null)
        {
            var vec = hpNode.Children.At(0);
            if (vec != null)
            {
                var variants = vec.Children.Where((c) => XmlParser.LocalName(c.Tag) == "variant").ToList();
                headingPairs = new List<HeadingPair>();
                for (int i = 0; i < variants.Count - 1; i += 2)
                {
                    var nameNode = variants.At(i).Children.At(0);
                    var countNode = variants.At(i + 1).Children.At(0);
                    headingPairs.Add(new HeadingPair { Name = nameNode?.Text ?? "", Count = ParseInt(countNode?.Text ?? "0", 10) });
                }
            }
        }

        // Parse titles of parts
        List<string> titlesOfParts = default;
        var topNode = root.Children.Find((c) => XmlParser.LocalName(c.Tag) == "TitlesOfParts");
        if (topNode != null)
        {
            var vec = topNode.Children.At(0);
            if (vec != null)
            {
                titlesOfParts = vec.Children.Select((c) => c.Text ?? "").ToList();
            }
        }

        // Collect unknown tags for roundtrip preservation
        var knownTags = new HashSet<string>(new List<string> { "Application", "AppVersion", "Company", "Manager", "DocSecurity", "ScaleCrop", "LinksUpToDate", "SharedDoc", "HyperlinksChanged", "Characters", "CharactersWithSpaces", "Words", "Lines", "Paragraphs", "Pages", "Slides", "Notes", "HiddenSlides", "MMClips", "Template", "PresentationFormat", "TotalTime", "HyperlinkBase", "HeadingPairs", "TitlesOfParts" });
        var unknownNodes = root.Children.Where((c) => !knownTags.Contains(XmlParser.LocalName(c.Tag))).ToList();
        // unknown raw preserved as-is
        // We serialise unknowns as raw XML to preserve them
        var unknownRaw = unknownNodes.Select((n) =>
        {
            // Rebuild simple tag
            var attrs = Entries(n.Attrs).Select((item1) =>
            {
                var (k, v) = item1;
                return $" {Str(k)}=\"{Str(v)}\"";
            }).JoinText("");
            var inner = n.Text ?? "";
            if (string.IsNullOrEmpty(inner) && n.Children.Count == 0)
                return $"<{Str(n.Tag)}{Str(attrs)}/>";
            return $"<{Str(n.Tag)}{Str(attrs)}>{Str(inner)}</{Str(n.Tag)}>";
        }).JoinText("\n");
        return new ParseAppXmlResult
        {
            Props = new ExtendedProperties
            {
                Application = g("Application"),
                AppVersion = g("AppVersion"),
                Company = g("Company"),
                Manager = g("Manager"),
                DocSecurity = gNum("DocSecurity"),
                ScaleCrop = gBool("ScaleCrop"),
                LinksUpToDate = gBool("LinksUpToDate"),
                SharedDoc = gBool("SharedDoc"),
                HyperlinksChanged = gBool("HyperlinksChanged"),
                Characters = gNum("Characters"),
                CharactersByWord = gNum("CharactersWithSpaces"),
                Words = gNum("Words"),
                Lines = gNum("Lines"),
                Paragraphs = gNum("Paragraphs"),
                Pages = gNum("Pages"),
                Slides = gNum("Slides"),
                Notes = gNum("Notes"),
                HiddenSlides = gNum("HiddenSlides"),
                MmClips = gNum("MMClips"),
                Template = g("Template"),
                PresentationFormat = g("PresentationFormat"),
                TotalTime = gNum("TotalTime"),
                HyperlinkBase = g("HyperlinkBase"),
                HeadingPairs = headingPairs,
                TitlesOfParts = titlesOfParts
            },
            UnknownRaw = unknownRaw
        };
    }

    public static List<CustomProperty> ParseCustomXml(string xml)
    {
        var root = XmlParser.ParseXml(xml);
        return root.Children.Where((c) => XmlParser.LocalName(c.Tag) == "property").Select((p) =>
        {
            var name = p.Attrs.GetValueOrDefault("name") ?? "";
            var valNode = p.Children.At(0);
            if (valNode == null)
                return null;
            var vTag = XmlParser.LocalName(valNode.Tag);
            var text = valNode.Text ?? "";
            CustomPropValue value = default;
            switch (vTag)
            {
                case "lpwstr":
                case "lpstr":
                case "bstr":
                    {
                        value = new CustomPropValue.Text(text);
                        break;
                    }

                case "i4":
                case "int":
                    {
                        value = new CustomPropValue.Integer(ParseInt(text, 10));
                        break;
                    }

                case "decimal":
                    {
                        value = new CustomPropValue.Decimal(ParseFloat(text));
                        break;
                    }

                case "bool":
                    {
                        value = new CustomPropValue.Boolean(text == "true" || text == "1");
                        break;
                    }

                case "filetime":
                    {
                        value = new CustomPropValue.Date(MakeDate(text));
                        break;
                    }

                case "r8":
                    {
                        value = new CustomPropValue.Real(ParseFloat(text));
                        break;
                    }

                case "i8":
                    {
                        value = new CustomPropValue.Long(long.Parse(text));
                        break;
                    }

                case "error":
                    {
                        value = new CustomPropValue.Error(text);
                        break;
                    }

                default:
                    {
                        value = new CustomPropValue.Text(text);
                        break;
                    }
            }

            return new CustomProperty
            {
                Name = name,
                Value = value
            };
        }).Where(p => p != null).ToList();
    }
}

public record ParseAppXmlResult
{
    public ExtendedProperties Props { get; set; }
    public string UnknownRaw { get; set; }
}
