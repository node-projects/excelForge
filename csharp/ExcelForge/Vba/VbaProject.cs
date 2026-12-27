// Corresponds to src/vba/VbaProject.ts
using static ExcelForge.Conversions;
using static ExcelForge.VbaProjectFunctions;

namespace ExcelForge;

public static class VbaModuleType
{
    public const string Document = "document";
    public const string Standard = "standard";
    public const string Class = "class";
    public const string Userform = "userform";
}

public record VbaModule
{
    public string Name { get; set; }
    public string Type { get; set; }
    public string Code { get; set; }
    /* Designer binary data for UserForms (f stream). Auto-generated if omitted for 'userform' type. */
    public byte[] DesignerData { get; set; }
    /* For UserForms: list of controls to place on the form (simplified API) */
    public List<VbaFormControl> Controls { get; set; }
    /* Preserved form streams for lossless round-trip (f, o, CompObj, VBFrame) */
    public Dictionary<string, byte[]> FormStreams { get; set; }
}

/* Simplified control definition for VBA UserForms */
public record VbaFormControl
{
    public string Type { get; set; }
    public string Name { get; set; }
    public string Caption { get; set; }
    public int? Left { get; set; }
    public int? Top { get; set; }
    public int? Width { get; set; }
    public int? Height { get; set; }
}

public static partial class VbaProjectFunctions
{
    // ── helpers ──────────────────────────────────────────────────────────────────
    internal static Encoding enc = Encoding.UTF8;
    internal static Encoding dec = Encoding.UTF8;
    internal static List<int> U16le(int v)
    {
        return new List<int>
        {
            v & 255,
            v >> 8 & 255
        };
    }

    internal static List<int> U32le(int v)
    {
        return new List<int>
        {
            v & 255,
            v >> 8 & 255,
            v >> 16 & 255,
            v >> 24 & 255
        };
    }

    internal static int ReadU16(byte[] buf, int off)
    {
        return buf[off] | buf[off + 1] << 8;
    }

    internal static int ReadU32(byte[] buf, int off)
    {
        return (buf[off] | buf[off + 1] << 8 | buf[off + 2] << 16 | buf[off + 3] << 24) >>> 0;
    }

    /* Build a dir-stream record: id (2) + size (4) + data */
    internal static List<int> Rec(int id, List<int> data)
    {
        List<int> d = data;
        return (List<int>)[.. U16le(id), .. U32le(d.Count), .. d];
    }

    internal static List<int> ToUtf16le(string s)
    {
        List<int> @out = new List<int>();
        foreach (var ch in s)
        {
            var c = (int)ch;
            @out.AddItems(c & 255, c >> 8 & 255);
        }

        return @out;
    }

    // ── module source attributes ─────────────────────────────────────────────────
    internal static string ModuleAttributes(VbaModule m)
    {
        List<string> lines = new List<string>
        {
            $"Attribute VB_Name = \"{Str(m.Name)}\""};
        if (m.Type == "document")
        {
            // 00020819 = Workbook class, 00020820 = Worksheet class
            string baseClsid = m.Name == "ThisWorkbook" ? "0{00020819-0000-0000-C000-000000000046}" : "0{00020820-0000-0000-C000-000000000046}";
            lines.AddItems($"Attribute VB_Base = \"{Str(baseClsid)}\"", "Attribute VB_GlobalNameSpace = False", "Attribute VB_Creatable = False", "Attribute VB_PredeclaredId = True", "Attribute VB_Exposed = True", "Attribute VB_TemplateDerived = False", "Attribute VB_Customizable = True");
        }
        else if (m.Type == "userform")
        {
            lines.AddItems("Attribute VB_Base = \"0{F8A47041-B2A6-11CE-8027-00AA00611080}\"", "Attribute VB_GlobalNameSpace = False", "Attribute VB_Creatable = False", "Attribute VB_PredeclaredId = True", "Attribute VB_Exposed = False", "Attribute VB_TemplateDerived = False", "Attribute VB_Customizable = False");
        }
        else if (m.Type == "class")
        {
            lines.AddItems("Attribute VB_GlobalNameSpace = False", "Attribute VB_Creatable = False", "Attribute VB_PredeclaredId = False", "Attribute VB_Exposed = False");
        }

        return lines.JoinText("\r\n") + "\r\n";
    }
}

// ── VbaProject class ─────────────────────────────────────────────────────────
public class VbaProject
{
    public List<VbaModule> Modules { get; set; } = new List<VbaModule>();

    /* Original raw bytes — kept for lossless round-trip when unmodified. */
    private byte[] Raw;
    private bool _dirty = false;
    public VbaProject AddModule(VbaModule m)
    {
        Modules.Add(m);
        _dirty = true;
        return this;
    }

    public VbaProject RemoveModule(string name)
    {
        Modules = Modules.Where((m) => m.Name != name).ToList();
        _dirty = true;
        return this;
    }

    public VbaModule GetModule(string name)
    {
        return Modules.Find((m) => m.Name == name);
    }

    // ── build vbaProject.bin ──────────────────────────────────────────────────
    public byte[] Build()
    {
        if (Raw != null && !_dirty)
            return Raw;
        // Ensure we always have a ThisWorkbook document module
        var hasThisWorkbook = Modules.Any((m) => m.Name == "ThisWorkbook" && m.Type == "document");
        List<VbaModule> unsorted = hasThisWorkbook ? Modules : (List<VbaModule>)[new VbaModule
        {
            Name = "ThisWorkbook",
            Type = "document",
            Code = ""
        }, ..Modules];
        // Sort: document modules first (ThisWorkbook first), then others
        var allModules = (List<VbaModule>)[.. unsorted.Where((m) => m.Type == "document").ToList(), .. unsorted.Where((m) => m.Type != "document").ToList()];
        // ── compress each module stream ───────────────────────────────────────
        List<CfbStream> moduleStreams = [];
        foreach (var m in allModules)
        {
            var src = ModuleAttributes(m) + m.Code;
            var compressed = Ovba.CompressOvba(enc.GetBytes(src));
            moduleStreams.Add(new CfbStream { Name = m.Name, Data = compressed, Storage = "VBA" });
        }

        // ── _VBA_PROJECT stream ───────────────────────────────────────────────
        CfbStream vbaProjectStream = new CfbStream
        {
            Name = "_VBA_PROJECT",
            Data = new byte[]
            {
                204,
                97,
                255,
                255,
                0,
                0,
                0
            },
            Storage = "VBA"
        };
        // ── dir stream (compressed) ───────────────────────────────────────────
        var dirBytes = BuildDirStream(allModules);
        var dirCompressed = Ovba.CompressOvba(dirBytes);
        CfbStream dirStream = new CfbStream
        {
            Name = "dir",
            Data = dirCompressed,
            Storage = "VBA"
        };
        // ── PROJECT stream (plaintext) ────────────────────────────────────────
        var projectText = BuildProjectText(allModules);
        CfbStream projectStream = new CfbStream
        {
            Name = "PROJECT",
            Data = enc.GetBytes(projectText)
        };
        // ── PROJECTwm stream ──────────────────────────────────────────────────
        var wmData = BuildProjectWm(allModules);
        CfbStream wmStream = new CfbStream
        {
            Name = "PROJECTwm",
            Data = Bytes(wmData)
        };
        // ── assemble CFB ──────────────────────────────────────────────────────
        List<CfbStream> allStreams = (List<CfbStream>)[vbaProjectStream, dirStream, .. moduleStreams, projectStream, wmStream];
        // ── UserForm designer streams ─────────────────────────────────────────
        foreach (var m in allModules)
        {
            if (m.Type == "userform")
            {
                if (m.FormStreams != null && m.FormStreams.Count > 0)
                {
                    // Round-trip: use preserved streams verbatim
                    foreach (var item1 in m.FormStreams)
                    {
                        var (streamName, data) = item1;
                        allStreams.Add(new CfbStream { Name = streamName, Data = data, Storage = m.Name });
                    }
                }
                else
                {
                    // Fresh creation: generate proper designer streams
                    allStreams.Add(new CfbStream { Name = "\u0001CompObj", Data = BuildCompObj(), Storage = m.Name });
                    allStreams.Add(new CfbStream { Name = "\u0003VBFrame", Data = enc.GetBytes(BuildVBFrameText(m)), Storage = m.Name });
                    allStreams.Add(new CfbStream { Name = "f", Data = BuildFormControlBinary(m), Storage = m.Name });
                    allStreams.Add(new CfbStream { Name = "o", Data = BuildOleObjectBlob(m), Storage = m.Name });
                }
            }
        }

        return Cfb.BuildCfb(allStreams);
    }

    private byte[] BuildDirStream(List<VbaModule> modules)
    {
        List<int> b = [];
        var projectName = "VBAProject";
        var nameBytes = enc.GetBytes(projectName);
        // PROJECTSYSKIND
        b.AddRange(Rec(1, U32le(1)).ToArray());
        // PROJECTLCID
        b.AddRange(Rec(2, U32le(1033)).ToArray());
        // PROJECTLCIDINVOKE
        b.AddRange(Rec(20, U32le(1033)).ToArray());
        // PROJECTCODEPAGE
        b.AddRange(Rec(3, U16le(1252)).ToArray());
        // PROJECTNAME
        b.AddRange(Rec(4, nameBytes.Select(x => (int)x).ToList()).ToArray());
        // PROJECTDOCSTRING + Unicode
        b.AddRange(Rec(5, []).ToArray());
        b.AddRange(Rec(64, []).ToArray());
        // PROJECTHELPFILEPATH + PROJECTHELPFILEPATH2
        b.AddRange(Rec(6, []).ToArray());
        b.AddRange(Rec(61, []).ToArray());
        // PROJECTHELPCONTEXT
        b.AddRange(Rec(7, U32le(0)).ToArray());
        // PROJECTLIBFLAGS
        b.AddRange(Rec(8, U32le(0)).ToArray());
        // PROJECTVERSION: special record — Reserved(4)=0x04, MajorVersion(4), MinorVersion(2)
        b.AddRange([.. U16le(9), .. U32le(4), .. U32le(1443), .. U16le(2)]);
        // PROJECTCONSTANTS + Unicode
        b.AddRange(Rec(12, []).ToArray());
        b.AddRange(Rec(60, []).ToArray());
        // PROJECTMODULES
        b.AddRange(Rec(15, U16le(modules.Count)).ToArray());
        // PROJECTCOOKIE
        b.AddRange(Rec(19, U16le(65535)).ToArray());
        // ── per-module records ────────────────────────────────────────────────
        foreach (var m in modules)
        {
            var nameB = enc.GetBytes(m.Name);
            var nameU = ToUtf16le(m.Name);
            b.AddRange(Rec(25, nameB.Select(x => (int)x).ToList()).ToArray());
            b.AddRange(Rec(71, nameU).ToArray());
            b.AddRange(Rec(26, nameB.Select(x => (int)x).ToList()).ToArray());
            b.AddRange(Rec(50, nameU).ToArray());
            b.AddRange(Rec(28, []).ToArray());
            b.AddRange(Rec(72, []).ToArray());
            b.AddRange(Rec(49, U32le(0)).ToArray());
            b.AddRange(Rec(30, U32le(0)).ToArray());
            b.AddRange(Rec(44, U16le(65535)).ToArray());
            // MODULETYPE
            if (m.Type == "document" || m.Type == "userform")
            {
                b.AddRange(Rec(34, []).ToArray());
            }
            else
            {
                b.AddRange(Rec(33, []).ToArray());
            }

            b.AddRange(Rec(43, []).ToArray());
        }

        // Terminator
        b.AddRange(Rec(16, []).ToArray());
        return Bytes(b);
    }

    private string BuildProjectText(List<VbaModule> modules)
    {
        List<string> lines = new List<string>
        {
            "ID=\"{00000000-0000-0000-0000-000000000000}\""
        };
        // Document modules first, then others (matches EPPlus ordering)
        var docs = modules.Where((m) => m.Type == "document").ToList();
        var others = modules.Where((m) => m.Type != "document").ToList();
        foreach (var m in docs)
        {
            lines.Add($"Document={Str(m.Name)}/&H00000000");
        }

        foreach (var m in others)
        {
            if (m.Type == "class")
            {
                lines.Add($"Class={Str(m.Name)}");
            }
            else if (m.Type == "userform")
            {
                // Package= line is required before BaseClass for UserForms
                lines.Add("Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}");
                lines.Add($"BaseClass={Str(m.Name)}");
            }
            else
            {
                lines.Add($"Module={Str(m.Name)}");
            }
        }

        lines.AddItems("Name=\"VBAProject\"", "HelpContextID=0", "VersionCompatible32=\"393222000\"", "", "[Host Extender Info]", "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000", "", "[Workspace]");
        // Workspace entries: documents first, then others, with trailing space
        foreach (var m in (List<VbaModule>)[.. docs, .. others])
        {
            lines.Add($"{Str(m.Name)}=0, 0, 0, 0, C ");
        }

        return lines.JoinText("\r\n") + "\r\n";
    }

    private List<int> BuildProjectWm(List<VbaModule> modules)
    {
        List<int> @out = new List<int>();
        foreach (var m in modules)
        {
            // ASCII null-terminated
            foreach (var ch in m.Name)
            {
                @out.Add((int)ch);
            }

            @out.Add(0);
            // UTF-16LE null-terminated
            foreach (var ch in m.Name)
            {
                var c = (int)ch;
                @out.AddItems(c & 255, c >> 8 & 255);
            }

            @out.AddItems(0, 0);
        }

        @out.Add(0);
        return @out;
    }

    // ── parse existing vbaProject.bin ─────────────────────────────────────────
    public static VbaProject FromBytes(byte[] data)
    {
        var vba = new VbaProject();
        vba.Raw = data;
        var streams = Cfb.ReadCfb(data);
        var streamMap = new Dictionary<string, byte[]>();
        foreach (var s in streams)
        {
            string key = !string.IsNullOrEmpty(s.Storage) ? $"{Str(s.Storage)}/{Str(s.Name)}" : s.Name;
            streamMap[key] = s.Data;
        }

        // parse dir stream
        var dirCompressed = streamMap.GetValueOrDefault("VBA/dir");
        if (dirCompressed == null)
            return vba;
        byte[] dirData = default;
        try
        {
            dirData = Ovba.DecompressOvba(dirCompressed);
        }
        catch
        {
            return vba;
        }

        // parse PROJECT stream to detect class modules and userforms (dir stream doesn't distinguish)
        var classNames = new HashSet<string>();
        var userFormNames = new HashSet<string>();
        var projectData = streamMap.GetValueOrDefault("PROJECT");
        if (projectData != null)
        {
            var projectText = dec.GetString(projectData);
            foreach (var line in projectText.SplitParts(Rx("\\r?\\n", "")))
            {
                var m = line.MatchGroups(Rx("^Class=(.+)$", ""));
                if (m != null)
                    classNames.Add(m.At(1));
                var uf = line.MatchGroups(Rx("^BaseClass=(.+)$", ""));
                if (uf != null)
                    userFormNames.Add(uf.At(1));
            }
        }

        // parse module info from dir
        var moduleInfos = ParseDirStream(dirData);
        foreach (var info in moduleInfos)
        {
            var streamKey = $"VBA/{Str(info.Name)}";
            var streamData = streamMap.GetValueOrDefault(streamKey);
            if (streamData == null)
                continue;
            var code = "";
            try
            {
                // Compressed source starts at offset (bytes before are p-code)
                var compressedSource = streamData.SliceRange(info.Offset);
                var decompressed = Ovba.DecompressOvba(compressedSource);
                code = dec.GetString(decompressed);
            }
            catch
            {
                // if decompression fails, try raw from offset
                code = dec.GetString(streamData.SliceRange(info.Offset));
            }

            // Strip attribute lines — expose only the user's code
            var stripped = StripAttributes(code);
            string type = userFormNames.Contains(info.Name) ? "userform" : (classNames.Contains(info.Name) ? "class" : info.Type);
            VbaModule mod = new VbaModule
            {
                Name = info.Name,
                Type = type,
                Code = stripped
            };
            // Preserve all designer streams for userforms
            if (type == "userform")
            {
                var formStreams = new Dictionary<string, byte[]>();
                foreach (var item3 in streamMap)
                {
                    var (key, data18) = item3;
                    if (key.StartsWith(info.Name + "/"))
                    {
                        var streamName = key.SubstringRange(info.Name.Length + 1);
                        formStreams[streamName] = data18;
                    }
                }

                if (formStreams.Count > 0)
                    mod.FormStreams = formStreams;
                // Also keep designerData for backward compat
                var designerKey = $"{Str(info.Name)}/f";
                var designerData = streamMap.GetValueOrDefault(designerKey);
                if (designerData != null)
                    mod.DesignerData = designerData;
            }

            vba.Modules.Add(mod);
        }

        vba._dirty = false;
        return vba;
    }
}

// ── dir stream parser ────────────────────────────────────────────────────────
public record ModuleInfo
{
    public string Name { get; set; }
    public string Type { get; set; }
    public int Offset { get; set; }
}

public static partial class VbaProjectFunctions
{
    internal static List<ModuleInfo> ParseDirStream(byte[] data)
    {
        List<ModuleInfo> modules = [];
        var pos = 0;
        ModuleInfo currentModule = null;
        while (pos + 6 <= data.Length)
        {
            var id = ReadU16(data, pos);
            var size = ReadU32(data, pos + 2);
            pos += 6;
            // PROJECTVERSION (0x0009) is special: Reserved=4, then MajorVersion(4)+MinorVersion(2)
            if (id == 9)
            {
                pos += 6;
                continue;
            }

            if (pos + size > data.Length)
                break;
            var body = data.SliceRange(pos, pos + size);
            pos += size;
            switch (id)
            {
                case 25:
                    {
                        currentModule = new ModuleInfo
                        {
                            Name = dec.GetString(body),
                            Type = "standard",
                            Offset = 0
                        };
                        break;
                    }

                case 49:
                    {
                        if (currentModule != null && body.Length >= 4)
                        {
                            currentModule.Offset = ReadU32(body, 0);
                        }

                        break;
                    }

                case 33:
                    {
                        if (currentModule != null)
                            currentModule.Type = "standard";
                        break;
                    }

                case 34:
                    {
                        if (currentModule != null)
                            currentModule.Type = "document";
                        break;
                    }

                case 43:
                    {
                        if (!string.IsNullOrEmpty(currentModule?.Name))
                        {
                            modules.Add(currentModule);
                        }

                        currentModule = null;
                        break;
                    }
            }
        }

        return modules;
    }

    // ── strip VB_Attribute lines from source ─────────────────────────────────────
    internal static string StripAttributes(string code)
    {
        var lines = code.SplitParts(Rx("\\r?\\n", ""));
        var start = lines.FindIndex((l) => !l.StartsWith("Attribute "));
        if (start < 0)
            return code;
        var trimmed = lines.SliceRange(start).JoinText("\n");
        return trimmed;
    }

    // ── UserForm designer helpers ────────────────────────────────────────────────
    /* MSForms UserForm CLSID {C62A69F0-16DC-11CE-9E98-00AA00574A4F} */
    internal static string USERFORM_CLSID_STR = "{C62A69F0-16DC-11CE-9E98-00AA00574A4F}";
    /*
     * Predefined ClsidCacheIndex values for well-known control types.
     * Values verified against real Excel reference file (allelements.xlsm).
     */
    internal static Dictionary<string, int> CLSID_CACHE_INDEX = new Dictionary<string, int>
    {
        ["Image"] = 12,
        ["Frame"] = 14,
        ["SpinButton"] = 16,
        ["CommandButton"] = 17,
        ["Label"] = 21,
        ["TextBox"] = 23,
        ["ListBox"] = 24,
        ["ComboBox"] = 25,
        ["CheckBox"] = 26,
        ["OptionButton"] = 27,
        ["ToggleButton"] = 28,
        ["ScrollBar"] = 47
    };
    /* Build the \x01CompObj stream for a UserForm storage */
    internal static byte[] BuildCompObj()
    {
        // Standard CompObj header for "Microsoft Forms 2.0 Form"
        return new byte[]
        {
            1,
            0,
            254,
            255,
            3,
            10,
            0,
            0,
            255,
            255,
            255,
            255,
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
            25,
            0,
            0,
            0,
            77,
            105,
            99,
            114,
            111,
            115,
            111,
            102,
            116,
            32,
            70,
            111,
            114,
            109,
            115,
            32,
            50,
            46,
            48,
            32,
            70,
            111,
            114,
            109,
            0,
            16,
            0,
            0,
            0,
            69,
            109,
            98,
            101,
            100,
            100,
            101,
            100,
            32,
            79,
            98,
            106,
            101,
            99,
            116,
            0,
            0,
            0,
            0,
            0,
            244,
            57,
            178,
            113,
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
            0
        };
    }

    /* Build the \x03VBFrame text stream for a UserForm */
    internal static string BuildVBFrameText(VbaModule m)
    {
        var lines = new List<string>
        {
            "VERSION 5.00",
            $"Begin {Str(USERFORM_CLSID_STR)} {Str(m.Name)} ",
            $"   Caption         =   \"{Str(m.Name)}\"",
            "   ClientHeight    =   3015",
            "   ClientLeft      =   120",
            "   ClientTop       =   465",
            "   ClientWidth     =   4560",
            "   StartUpPosition =   1  'CenterOwner",
            "   TypeInfoVer     =   2",
            "End"
        };
        return lines.JoinText("\r\n") + "\r\n";
    }

    /*
     * Build a valid MS-OFORMS FormControl binary for the "f" stream.
     * Follows [MS-OFORMS] 2.2.10 — FormControl + FormStreamData.
     *
     * Structure:
     *   FormControl header:  MinorVersion(1) + MajorVersion(1) + cbForm(2)
     *   FormControl body:    PropMask(4) + DataBlock + ExtraDataBlock  (cbForm bytes)
     *   FormStreamData:      ClassTable + FormObjectDepthTypeCount + SiteData
     *
     * FormPropMask bits (from [MS-OFORMS] 2.2.10.2):
     *   bit 0: Unused1, bit 1: fBackColor, bit 2: fForeColor, bit 3: fNextAvailableID,
     *   bit 4-5: Unused2, bit 6: fBooleanProperties, bit 7: Unused3,
     *   bit 8: fBorderStyle, bit 9: fMousePointer, bit 10: fScrollBars,
     *   bit 10: fDisplayedSize(ExtraData), bit 11: fLogicalSize(ExtraData),
     *   bit 12: fScrollPosition(ExtraData), bit 13: fGroupCnt, ...
     *   bit 26: fShapeCookie, bit 27: fDrawBuffer
     */
    internal static byte[] BuildFormControlBinary(VbaModule m)
    {
        var controls = m.Controls ?? [];
        var numControls = controls.Count;
        // Pre-build the 'o' stream for each control so we know fObjectStreamSize per control
        var oBlobs = controls.Select((ctrl) => BuildSingleControlOBlob(ctrl)).ToList();
        List<int> b = [];
        // ══ FormControl header ══════════════════════════════════════════════════
        b.Add(0);
        b.Add(4);
        var cbPos = b.Count;
        b.AddItems(0, 0);
        // PropMask (4 bytes) — [MS-OFORMS] 2.2.10.2 FormPropMask
        // bit 3: fNextAvailableID, bit 10: fDisplayedSize(ExtraData),
        // bit 11: fLogicalSize(ExtraData), bit 26: fShapeCookie, bit 27: fDrawBuffer
        var PROP_fNextAvailableID = 1 << 3;
        var PROP_fDisplayedSize = 1 << 10;
        var PROP_fLogicalSize = 1 << 11;
        var PROP_fShapeCookie = 1 << 26;
        var PROP_fDrawBuffer = 1 << 27;
        var propMask = PROP_fNextAvailableID | PROP_fDisplayedSize | PROP_fLogicalSize | PROP_fShapeCookie | PROP_fDrawBuffer;
        b.AddItems(propMask & 255, propMask >> 8 & 255, propMask >> 16 & 255, propMask >> 24 & 255);
        // DataBlock (properties in bit order, only for non-ExtraData bits):
        // bit 3: fNextAvailableID (DWORD) — next control ID to assign
        b.AddRange(U32le(numControls + 1).ToArray());
        // bit 26: fShapeCookie (DWORD)
        b.AddRange(U32le(0).ToArray());
        // bit 27: fDrawBuffer (DWORD) — standard value 32000
        b.AddRange(U32le(32000).ToArray());
        // ExtraDataBlock (properties in bit order, only for ExtraData bits):
        // bit 10: fDisplayedSize — Width(4) + Height(4) in HIMETRIC
        // Compute form dimensions from controls bounding box + margin
        var maxR = 200;
        var maxB = 120;
        foreach (var c in controls)
        {
            var r = (c.Left ?? 0) + (c.Width ?? 72);
            var bt = (c.Top ?? 0) + (c.Height ?? 24);
            if (r > maxR)
                maxR = r;
            if (bt > maxB)
                maxB = bt;
        }

        var formWidthHimetric = (maxR + 20) * 26;
        var formHeightHimetric = (maxB + 20) * 26;
        b.AddRange(U32le(formWidthHimetric).ToArray());
        b.AddRange(U32le(formHeightHimetric).ToArray());
        // bit 11: fLogicalSize — Width(4) + Height(4) in HIMETRIC (0,0 = same as displayed)
        b.AddRange(U32le(0).ToArray());
        b.AddRange(U32le(0).ToArray());
        // Back-patch cbForm (everything from PropMask to end of ExtraDataBlock)
        var cbForm = b.Count - 4;
        b[cbPos] = cbForm & 255;
        b[cbPos + 1] = cbForm >> 8 & 255;
        // ══ FormStreamData [MS-OFORMS] 2.2.10.5 ════════════════════════════════
        // No fMouseIcon, fFont, fPicture → skip GuidAndPicture/GuidAndFont
        // ClassTable: Since we did NOT set fBooleanProperties (bit 6),
        // FORM_FLAG_DONTSAVECLASSTABLE defaults to 0, so ClassTable IS written.
        // CountOfSiteClassInfo = 0 (we use predefined ClsidCacheIndex, no custom CLSIDs)
        b.AddRange(U16le(0).ToArray());
        // ══ FormObjectDepthTypeCount [MS-OFORMS] 2.2.10.7 ══════════════════════
        b.AddRange(U32le(numControls).ToArray());
        // CountOfBytes placeholder (DepthTypeCombo + SiteData)
        var cbBytesPos = b.Count;
        b.AddItems(0, 0, 0, 0);
        var countedStart = b.Count;
        // DepthTypeCombo: [MS-OFORMS] 2.2.10.7 — per-site encoding
        // Simple format: depth(1 byte) + 0x01(1 byte) = 1 site at given depth
        // All controls are top-level (depth=0)
        for (int i = 0; i < numControls; i++)
        {
            b.Add(0);
            b.Add(1);
        }

        // Pad DepthTypeCombo to 4-byte boundary from countedStart
        while ((b.Count - countedStart) % 4 != 0)
            b.Add(0);
        // ══ SiteData (OleSiteConcrete per control) [MS-OFORMS] 2.2.10.12 ══════
        for (int i = 0; i < numControls; i++)
        {
            var ctrl = controls.At(i);
            var nameBytes = enc.GetBytes(ctrl.Name);
            var cacheIdx = CLSID_CACHE_INDEX.GetOptional(ctrl.Type) ?? CLSID_CACHE_INDEX.GetValueOrDefault("CommandButton");
            // OleSiteConcrete header
            b.AddItems(0, 0);
            var cbSitePos = b.Count;
            b.AddItems(0, 0);
            // SitePropMask (4 bytes) [MS-OFORMS] 2.2.10.12.2:
            // bit 0: fName, bit 2: fID, bit 5: fObjectStreamSize,
            // bit 6: fTabIndex, bit 7: fClsidCacheIndex, bit 8: fPosition
            var siteMask = 1 << 0 | 1 << 2 | 1 << 5 | 1 << 6 | 1 << 7 | 1 << 8;
            b.AddItems(siteMask & 255, siteMask >> 8 & 255, siteMask >> 16 & 255, siteMask >> 24 & 255);
            // SiteDataBlock (properties in bit order, with padded alignment):
            // bit 0: fName — CountOfBytesWithCompressionFlag (4 bytes, bit 31 = ANSI)
            b.AddRange(U32le(nameBytes.Length | unchecked((int)2147483648u)).ToArray());
            // bit 2: fID (DWORD) — control ID (1-based)
            b.AddRange(U32le(i + 1).ToArray());
            // bit 5: fObjectStreamSize (DWORD) — size of this control's data in 'o' stream
            b.AddRange(U32le(oBlobs[i].Length).ToArray());
            // bit 6: fTabIndex (SHORT) — tab stop order
            b.AddItems(i & 255, i >> 8 & 255);
            // bit 7: fClsidCacheIndex (SHORT) — predefined control type index
            b.AddItems(cacheIdx & 255, cacheIdx >> 8 & 255);
            // SiteExtraDataBlock [MS-OFORMS] 2.2.10.12.4:
            // fName string data
            b.AddRange(nameBytes.Select(x => (int)x));
            while ((b.Count - countedStart) % 4 != 0)
                b.Add(0);
            // bit 8: fPosition — left(4) + top(4) in HIMETRIC
            var left = (ctrl.Left ?? 10 + i * 80) * 26;
            var top = (ctrl.Top ?? 10 + i * 30) * 26;
            b.AddRange(U32le(left).ToArray());
            b.AddRange(U32le(top).ToArray());
            // Back-patch cbSite (SitePropMask + SiteDataBlock + SiteExtraDataBlock)
            var cbSite = b.Count - cbSitePos - 2;
            b[cbSitePos] = cbSite & 255;
            b[cbSitePos + 1] = cbSite >> 8 & 255;
        }

        // Back-patch CountOfBytes (DepthTypeCombo + pad + SiteData)
        var cbBytes = b.Count - countedStart;
        b[cbBytesPos] = cbBytes & 255;
        b[cbBytesPos + 1] = cbBytes >> 8 & 255;
        b[cbBytesPos + 2] = cbBytes >> 16 & 255;
        b[cbBytesPos + 3] = cbBytes >> 24 & 255;
        return Bytes(b);
    }

    /*
     * Build control blob for a single control in the 'o' stream.
     * Dispatches to the appropriate builder based on control type.
     */
    internal static byte[] BuildSingleControlOBlob(VbaFormControl ctrl)
    {
        var cacheIdx = CLSID_CACHE_INDEX.GetOptional(ctrl.Type) ?? CLSID_CACHE_INDEX.GetValueOrDefault("CommandButton");
        // ClsidCacheIndex determines the binary format:
        //   17 → CommandButtonControl
        //   21 → LabelControl
        //   23-28 → MorphDataControl (TextBox, CheckBox, etc.)
        //   12 → ImageControl
        //   16 → SpinButtonControl
        //   47 → ScrollBarControl
        if (cacheIdx == 17)
            return BuildCommandButtonOBlob(ctrl);
        if (cacheIdx == 21)
            return BuildLabelOBlob(ctrl);
        // All MorphData indices: 23, 24, 25, 26, 27, 28
        return BuildMorphDataOBlob(ctrl);
    }

    /* Append standard TextProps block (Tahoma 8pt) to a byte array */
    internal static void AppendTextProps(List<int> b)
    {
        b.AddItems(0, 2);
        var cbTPPos = b.Count;
        b.AddItems(0, 0);
        // TextPropsPropMask [MS-OFORMS] 2.3.2:
        //   bit 0: fFontName, bit 1: fFontEffects, bit 2: fFontHeight,
        //   bit 3: unused, bit 4: fFontCharSet, bit 5: fFontPitchAndFamily,
        //   bit 6: fParagraphAlign, bit 7: fFontWeight
        // We set: fFontName(0) + fFontHeight(2) = 0x05
        b.AddItems(5, 0, 0, 0);
        // DataBlock (padded alignment):
        // bit 0: fFontName CCH (4 bytes with ANSI flag)
        var fontNameBytes = enc.GetBytes("Tahoma");
        b.AddRange(U32le(fontNameBytes.Length | unchecked((int)2147483648u)).ToArray());
        // bit 2: fFontHeight (4 bytes) — height in twips (1pt = 20 twips, 8pt = 160)
        b.AddItems(160, 0, 0, 0);
        // ExtraDataBlock: font name string
        b.AddRange(fontNameBytes.Select(x => (int)x));
        while (b.Count % 4 != 0)
            b.Add(0);
        var cbTP = b.Count - cbTPPos - 2;
        b[cbTPPos] = cbTP & 255;
        b[cbTPPos + 1] = cbTP >> 8 & 255;
    }

    /*
     * Build CommandButtonControl binary [MS-OFORMS] 2.2.1.1
     * Minimal format matching real Excel output: only fCaption + fSize.
     */
    internal static byte[] BuildCommandButtonOBlob(VbaFormControl ctrl)
    {
        List<int> b = [];
        var hasCaption = !string.IsNullOrEmpty(ctrl.Caption);
        b.AddItems(0, 2);
        var cbPos = b.Count;
        b.AddItems(0, 0);
        // PropMask (4 bytes): fCaption(3) + fSize(5) = 0x28
        var mask = 1 << 5;
        if (hasCaption)
            mask |= 1 << 3;
        b.AddItems(mask & 255, mask >> 8 & 255, mask >> 16 & 255, mask >> 24 & 255);
        // DataBlock (padded alignment):
        // bit 3: fCaption (CCH with ANSI flag)
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(U32le(capBytes.Length | unchecked((int)2147483648u)).ToArray());
        }

        // ExtraDataBlock:
        // fCaption string
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(capBytes.Select(x => (int)x));
            while (b.Count % 4 != 0)
                b.Add(0);
        }

        // bit 5: fSize — width(4) + height(4) in HIMETRIC
        var width = (ctrl.Width ?? 72) * 26;
        var height = (ctrl.Height ?? 24) * 26;
        b.AddRange(U32le(width).ToArray());
        b.AddRange(U32le(height).ToArray());
        // Back-patch cb
        var cb = b.Count - cbPos - 2;
        b[cbPos] = cb & 255;
        b[cbPos + 1] = cb >> 8 & 255;
        // StreamData: TextProps (no Picture, no MouseIcon)
        AppendTextProps(b);
        return Bytes(b);
    }

    /*
     * Build LabelControl binary [MS-OFORMS] 2.2.4.1
     * Minimal format matching real Excel output: only fCaption + fSize.
     */
    internal static byte[] BuildLabelOBlob(VbaFormControl ctrl)
    {
        List<int> b = [];
        var hasCaption = !string.IsNullOrEmpty(ctrl.Caption);
        b.AddItems(0, 2);
        var cbPos = b.Count;
        b.AddItems(0, 0);
        // PropMask: fCaption(3) + fSize(5) = 0x28
        var mask = 1 << 5;
        if (hasCaption)
            mask |= 1 << 3;
        b.AddItems(mask & 255, mask >> 8 & 255, mask >> 16 & 255, mask >> 24 & 255);
        // DataBlock (padded alignment):
        // bit 3: fCaption (CCH with ANSI flag)
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(U32le(capBytes.Length | unchecked((int)2147483648u)).ToArray());
        }

        // ExtraDataBlock:
        // fCaption string
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(capBytes.Select(x => (int)x));
            while (b.Count % 4 != 0)
                b.Add(0);
        }

        // bit 5: fSize — width(4) + height(4)
        var width = (ctrl.Width ?? 80) * 26;
        var height = (ctrl.Height ?? 18) * 26;
        b.AddRange(U32le(width).ToArray());
        b.AddRange(U32le(height).ToArray());
        // Back-patch cb
        var cb = b.Count - cbPos - 2;
        b[cbPos] = cb & 255;
        b[cbPos + 1] = cb >> 8 & 255;
        // StreamData: TextProps (no Picture, no MouseIcon)
        AppendTextProps(b);
        return Bytes(b);
    }

    /*
     * Build MorphDataControl binary [MS-OFORMS] 2.2.5.1
     * Used for TextBox, CheckBox, OptionButton, ComboBox, ListBox, ToggleButton.
     * Minimal format matching real Excel: fVariousPropertyBits + fSize, plus fCaption when needed.
     * MorphDataPropMask is 8 bytes (part1 + part2).
     */
    internal static byte[] BuildMorphDataOBlob(VbaFormControl ctrl)
    {
        List<int> b = [];
        var hasCaption = !string.IsNullOrEmpty(ctrl.Caption);
        b.AddItems(0, 2);
        var cbPos = b.Count;
        b.AddItems(0, 0);
        // MorphDataPropMask (8 bytes)
        // bit 0: fVariousPropertyBits, bit 8: fSize(ExtraData), bit 23: fCaption
        var part1 = 1 << 0 | 1 << 8;
        if (hasCaption)
            part1 |= 1 << 23;
        // Set bit 31 (Reserved) to match Excel's convention
        part1 |= 1 << 31;
        b.AddItems(part1 & 255, part1 >> 8 & 255, part1 >> 16 & 255, part1 >>> 24 & 255);
        b.AddItems(0, 0, 0, 0);
        // DataBlock (padded alignment):
        // bit 0: fVariousPropertyBits (4 bytes) — default flags
        b.AddItems(27, 72, 128, 44);
        // bit 23: fCaption (CCH with ANSI flag)
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(U32le(capBytes.Length | unchecked((int)2147483648u)).ToArray());
        }

        // ExtraDataBlock:
        // bit 8: fSize — width(4) + height(4) in HIMETRIC
        var width = (ctrl.Width ?? 72) * 26;
        var height = (ctrl.Height ?? 24) * 26;
        b.AddRange(U32le(width).ToArray());
        b.AddRange(U32le(height).ToArray());
        // Caption string data (if hasCaption)
        if (hasCaption)
        {
            var capBytes = enc.GetBytes(ctrl.Caption);
            b.AddRange(capBytes.Select(x => (int)x));
            while (b.Count % 4 != 0)
                b.Add(0);
        }

        // Back-patch cbMorphData
        var cb = b.Count - cbPos - 2;
        b[cbPos] = cb & 255;
        b[cbPos + 1] = cb >> 8 & 255;
        // StreamData: TextProps (no MouseIcon, no Picture)
        AppendTextProps(b);
        return Bytes(b);
    }

    /*
     * Build the "o" stream (OLE Object Blob) containing per-control embedded data.
     * Each control gets a type-specific control blob.
     */
    internal static byte[] BuildOleObjectBlob(VbaModule m)
    {
        var controls = m.Controls ?? [];
        if (controls.Count == 0)
            return new byte[0];
        List<byte[]> parts = new List<byte[]>
        {
        };
        foreach (var ctrl in controls)
        {
            parts.Add(BuildSingleControlOBlob(ctrl));
        }

        // Concatenate all control blobs
        var total = parts.Aggregate(0, (s, p) => s + p.Length);
        var result = new byte[total];
        var off = 0;
        foreach (var p in parts)
        {
            p.CopyTo(result, off);
            off += p.Length;
        }

        return result;
    }
}
