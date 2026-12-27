// Corresponds to src/core/Workbook.ts
using static ExcelForge.Conversions;
using static ExcelForge.WorkbookFunctions;

namespace ExcelForge;

// ── Slicer info collection ───────────────────────────────────────────
public record SlicerCacheEntry
{
    public string Name { get; set; }
    public string SourceName { get; set; }
    public string Type { get; set; }
    public string RId { get; set; }
    public int Idx { get; set; }
    public int? TableId { get; set; }
    public int? ColumnIndex { get; set; }
    public string SortOrder { get; set; }
    public string PivotTableName { get; set; }
    public int? PivotCacheId { get; set; }
    public int? TabId { get; set; }
    public List<string> Items { get; set; }
}

public record SheetSlicerEntry
{
    public List<TableSlicerInfo> TableSlicers { get; set; }
    public List<PivotSlicerInfo> PivotSlicers { get; set; }
    public string SlicerDefRId { get; set; }
    public int SlicerDefIdx { get; set; }
}

public class Workbook
{
    private List<Worksheet> Sheets = [];
    private List<NamedRange> NamedRanges = [];
    private List<Connection> Connections = [];
    private List<PowerQuery> PowerQueries = [];
    private List<ExternalLink> ExternalLinks = [];
    private List<CustomPivotStyle> CustomPivotStyles = [];
    private List<PivotSlicer> PivotSlicers = [];
    /* Theme definition (colors, fonts) */
    public Theme Theme { get; set; }
    /* Locale settings for number/date formatting */
    public LocaleSettings Locale { get; set; }
    /* Workbook calculation settings (auto/manual/iterative) */
    public CalcSettings CalcSettings { get; set; }
    public WorkbookProperties Properties { get; set; } = new WorkbookProperties();
    /*
   * Compression level for the output ZIP (DEFLATE).
   * 0 = no compression (STORE — fastest, largest file)
   * 1 = fastest compression
   * 6 = default (recommended — good balance of speed and size)
   * 9 = maximum compression (slowest, smallest file)
   * Default: 6
   */
    public int CompressionLevel { get; set; } = 6;
    /* Pin document timestamps for reproducible builds. Existing creation dates are preserved. */
    public DateTime? OutputTimestamp { get; set; }
    // ─── Extended / custom properties ─────────────────────────────────────────
    /* Core document properties (dc/cp namespace — docProps/core.xml) */
    public CoreProperties CoreProperties { get; set; } = new CoreProperties();
    /* Extended application properties (docProps/app.xml) */
    public ExtendedProperties ExtendedProperties { get; set; } = new ExtendedProperties();
    /* Custom document properties (docProps/custom.xml) */
    public List<CustomProperty> CustomProperties { get; set; } = new List<CustomProperty>();
    /* VBA macro project (set to enable .xlsm output) */
    public VbaProject VbaProject { get; set; }
    /* Save as .xltx template (changes the content type) */
    public bool IsTemplate { get; set; } = false;

    // ─── Internal state for round-trip patching ────────────────────────────────
    private ReadResult _readResult;
    private HashSet<int> _dirtySheets = [];
    private int _activeTabIndex = 0;
    /* Mark a sheet as modified so it will be re-serialised on write */
    public void MarkDirty(string sheetName)
    {
        var idx = Sheets.FindIndex(s => s.Name == sheetName);
        if (idx >= 0)
            MarkDirty(idx);
    }

    public void MarkDirty(int sheetIndex) => _dirtySheets.Add(sheetIndex);
    // ─── Static factory methods ────────────────────────────────────────────────
    /* Load an existing .xlsx from a Uint8Array (works in browser + Node.js + Deno) */
    public static async Task<Workbook> FromBytes(byte[] data)
    {
        var wb = new Workbook();
        var result = await WorkbookReader.ReadWorkbook(data);
        wb._readResult = result;
        wb.CoreProperties = result.Core;
        wb.ExtendedProperties = result.Extended;
        wb.CustomProperties = result.Custom;
        // Back-compat: mirror into legacy .properties
        wb.Properties = new WorkbookProperties
        {
            Title = result.Core.Title,
            Author = result.Core.Creator,
            Subject = result.Core.Subject,
            Description = result.Core.Description,
            Keywords = result.Core.Keywords,
            Company = result.Extended.Company,
            LastModifiedBy = result.Core.LastModifiedBy,
            Created = result.Core.Created,
            Modified = result.Core.Modified,
            Category = result.Core.Category,
            Status = result.Core.ContentStatus
        };
        wb.Sheets = result.Sheets.Select((s) => s.Ws).ToList();
        for (int i = 0; i < wb.Sheets.Count; i++)
        {
            var ws = wb.Sheets.At(i);
            ws.Workbook = wb;
            if (ws.View?.TabSelected == true)
                wb._activeTabIndex = i;
        }

        wb.NamedRanges = result.NamedRanges;
        wb.Connections = result.Connections;
        wb.PowerQueries = result.PowerQueries;
        // Parse VBA project if present
        var vbaData = result.UnknownParts.GetValueOrDefault("xl/vbaProject.bin");
        if (vbaData != null)
        {
            try
            {
                wb.VbaProject = VbaProject.FromBytes(vbaData);
            }
            catch
            {
            }
        }

        // Parse calcPr from workbook XML
        var calcPrMatch = result.WorkbookXml.MatchGroups(Rx("<calcPr([^>]*)\\/?>", ""));
        if (calcPrMatch != null)
        {
            var a = calcPrMatch.At(1);
            CalcSettings cs = new CalcSettings();
            var modeMatch = a.MatchGroups(Rx("calcMode=\"([^\"]+)\"", ""));
            if (modeMatch != null)
                cs.CalcMode = modeMatch.At(1);
            if (Rx("fullCalcOnLoad=\"1\"", "").IsMatch(a))
                cs.FullCalcOnLoad = true;
            else if (Rx("fullCalcOnLoad=\"0\"", "").IsMatch(a))
                cs.FullCalcOnLoad = false;
            if (Rx("iterate=\"1\"", "").IsMatch(a))
                cs.Iterate = true;
            var icMatch = a.MatchGroups(Rx("iterateCount=\"(\\d+)\"", ""));
            if (icMatch != null)
                cs.IterateCount = ParseInt(icMatch.At(1), 10);
            var idMatch = a.MatchGroups(Rx("iterateDelta=\"([^\"]+)\"", ""));
            if (idMatch != null)
                cs.IterateDelta = ParseFloat(idMatch.At(1));
            if (Rx("fullPrecision=\"1\"", "").IsMatch(a))
                cs.FullPrecision = true;
            else if (Rx("fullPrecision=\"0\"", "").IsMatch(a))
                cs.FullPrecision = false;
            if (Rx("calcOnSave=\"1\"", "").IsMatch(a))
                cs.CalcOnSave = true;
            else if (Rx("calcOnSave=\"0\"", "").IsMatch(a))
                cs.CalcOnSave = false;
            if (Rx("concurrentCalc=\"1\"", "").IsMatch(a))
                cs.ConcurrentCalc = true;
            else if (Rx("concurrentCalc=\"0\"", "").IsMatch(a))
                cs.ConcurrentCalc = false;
            if (cs != new CalcSettings())
                wb.CalcSettings = cs;
        }

        return wb;
    }

    /* Load from a base64-encoded .xlsx string */
    public static async Task<Workbook> FromBase64(string b64)
    {
        return await Workbook.FromBytes(Helpers.Base64ToBytes(b64));
    }

    /* Load from the filesystem (Node.js / Deno / Bun) */
    public static async Task<Workbook> FromFile(string path) => await FromBytes(await File.ReadAllBytesAsync(path));
    /* Load from a File or Blob (browser) */
    public static async Task<Workbook> FromBlob(Stream blob)
    {
        using var data = new MemoryStream();
        await blob.CopyToAsync(data);
        return await FromBytes(data.ToArray());
    }

    // ─── Sheet management ──────────────────────────────────────────────────────
    public Worksheet AddSheet(string name, WorksheetOptions options = null)
    {
        options ??= new WorksheetOptions();
        var ws = new Worksheet(name, options);
        ws.SheetIndex = Sheets.Count + 1;
        ws.Workbook = this;
        Sheets.Add(ws);
        _dirtySheets.Add(ws.SheetIndex - 1);
        return ws;
    }

    public Worksheet GetSheet(string name)
    {
        return Sheets.Find((s) => s.Name == name);
    }

    public Worksheet GetSheetByIndex(int idx)
    {
        return Sheets.At(idx);
    }

    public List<string> GetSheetNames()
    {
        return Sheets.Select((s) => s.Name).ToList();
    }

    public List<Worksheet> GetSheets()
    {
        return Sheets;
    }

    public Workbook RemoveSheet(string name)
    {
        Sheets = Sheets.Where((s) => s.Name != name).ToList();
        return this;
    }

    /* Make a sheet the active (selected) tab. Clears tabSelected on all other sheets. */
    public void SetActiveSheet(string sheetName) => SetActiveSheet(Sheets.FindIndex(s => s.Name == sheetName));
    public void SetActiveSheet(int idx)
    {
        if (idx < 0 || idx >= Sheets.Count)
            return;
        for (int i = 0; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            if (i == idx)
            {
                ws.View = (ws.View ?? new SheetView()

                ) with
                {
                    TabSelected = true
                };
            }
            else if (ws.View?.TabSelected == true)
            {
                ws.View = ws.View with
                {
                    TabSelected = false
                };
            }
        }

        _activeTabIndex = idx;
    }

    /*
   * Add a chart sheet — a dedicated sheet that is entirely a chart.
   * The chart fills the whole sheet area.
   */
    public Worksheet AddChartSheet(string name, Chart chart)
    {
        var ws = AddSheet(name);
        ws.IsChartSheet = true;
        ws.AddChart(chart);
        return ws;
    }

    /*
   * Add a dialog sheet (Excel 5 dialog).
   * Dialog sheets can contain form controls and legacy dialog elements.
   */
    public Worksheet AddDialogSheet(string name)
    {
        var ws = AddSheet(name);
        ws.IsDialogSheet = true;
        return ws;
    }

    /*
   * Copy an existing worksheet (with all cell data, styles, merges) to a new sheet.
   */
    public Worksheet CopySheet(string sourceName, string newName)
    {
        var src = GetSheet(sourceName);
        if (src == null)
            throw new InvalidOperationException($"Sheet \"{Str(sourceName)}\" not found");
        var ws = AddSheet(newName);
        // Copy cell data
        var cells = src.ReadAllCells();
        foreach (var item1 in cells)
        {
            var row = item1.Row;
            var col = item1.Col;
            var cell = item1.Cell;
            var target = new Cell();
            if (cell.Value != null)
                target.Value = cell.Value;
            if (!string.IsNullOrEmpty(cell.Formula))
                target.Formula = cell.Formula;
            if (!string.IsNullOrEmpty(cell.ArrayFormula))
                target.ArrayFormula = cell.ArrayFormula;
            if (cell.RichText != null)
                target.RichText = cell.RichText.Select((r) => r with { Font = r.Font != null ? r.Font with { } : null }).ToList();
            if (cell.Style != null)
                target.Style = cell.Style with
                {
                };
            if (cell.Comment != null)
                target.Comment = cell.Comment with
                {
                };
            if (cell.Hyperlink != null)
                target.Hyperlink = cell.Hyperlink with
                {
                };
            target.CalculateCell = cell.CalculateCell;
            target.AlwaysCalculateArray = cell.AlwaysCalculateArray;
            target.ArrayFormulaRef = cell.ArrayFormulaRef;
            target._sharedIdx = cell._sharedIdx;
            target._sharedRef = cell._sharedRef;
            target._dynamic = cell._dynamic;
            ws.SetCell(row, col, target);
        }

        // Copy merges
        foreach (var m in src.GetMerges())
        {
            ws.Merge(m.StartRow, m.StartCol, m.EndRow, m.EndCol);
        }

        // Copy column defs
        var range = src.GetUsedRange();
        if (range != null)
        {
            for (int c = range.StartCol; c <= range.EndCol; c++)
            {
                var cd = src.GetColumn(c);
                if (cd != null)
                    ws.SetColumn(c, cd with { });
            }
        }

        // Copy page setup and other properties
        if (src.PageSetup != null)
            ws.PageSetup = src.PageSetup with
            {
            };
        if (!string.IsNullOrEmpty(src.PrintArea))
            ws.PrintArea = src.PrintArea;
        return ws;
    }

    /* Custom table styles for tables */
    private Dictionary<string, TableStyleDefinition> _customTableStyles = [];
    /* Register a custom table style that can be referenced by tables. */
    public Workbook RegisterTableStyle(string name, TableStyleDefinition def)
    {
        _customTableStyles[name] = def;
        return this;
    }

    // ─── Named ranges ──────────────────────────────────────────────────────────
    public Workbook AddNamedRange(NamedRange nr)
    {
        NamedRanges.Add(nr);
        return this;
    }

    public List<NamedRange> GetNamedRanges()
    {
        return NamedRanges;
    }

    public NamedRange GetNamedRange(string name)
    {
        return NamedRanges.Find((nr) => nr.Name == name);
    }

    public Workbook RemoveNamedRange(string name)
    {
        NamedRanges = NamedRanges.Where((nr) => nr.Name != name).ToList();
        return this;
    }

    // ─── Connections ──────────────────────────────────────────────────────────
    public Workbook AddConnection(Connection conn)
    {
        Connections.Add(conn);
        return this;
    }

    public List<Connection> GetConnections()
    {
        return Connections;
    }

    public Connection GetConnection(string name)
    {
        return Connections.Find((c) => c.Name == name);
    }

    public Workbook RemoveConnection(string name)
    {
        Connections = Connections.Where((c) => c.Name != name).ToList();
        return this;
    }

    // ─── Power Query ────────────────────────────────────────────────────────
    public List<PowerQuery> GetPowerQueries()
    {
        return PowerQueries;
    }

    public PowerQuery GetPowerQuery(string name)
    {
        return PowerQueries.Find((q) => q.Name == name);
    }

    // ─── Custom property helpers ───────────────────────────────────────────────
    public CustomProperty GetCustomProperty(string name)
    {
        return CustomProperties.Find((p) => p.Name == name);
    }

    public Workbook SetCustomProperty(string name, CustomPropValue value)
    {
        var idx = CustomProperties.FindIndex((p) => p.Name == name);
        if (idx >= 0)
            CustomProperties[idx] = new CustomProperty
            {
                Name = name,
                Value = value
            };
        else
            CustomProperties.Add(new CustomProperty { Name = name, Value = value });
        return this;
    }

    public Workbook RemoveCustomProperty(string name)
    {
        CustomProperties = CustomProperties.Where((p) => p.Name != name).ToList();
        return this;
    }

    // ─── External Links ────────────────────────────────────────────────────────
    public Workbook AddExternalLink(ExternalLink link)
    {
        ExternalLinks.Add(link);
        return this;
    }

    public List<ExternalLink> GetExternalLinks()
    {
        return ExternalLinks;
    }

    // ─── Custom Pivot Styles ───────────────────────────────────────────────────
    public Workbook RegisterPivotStyle(CustomPivotStyle style)
    {
        CustomPivotStyles.Add(style);
        return this;
    }

    // ─── Pivot Slicers ─────────────────────────────────────────────────────────
    public Workbook AddPivotSlicer(PivotSlicer slicer)
    {
        PivotSlicers.Add(slicer);
        return this;
    }

    public List<PivotSlicer> GetPivotSlicers()
    {
        return PivotSlicers;
    }

    // ─── Build ─────────────────────────────────────────────────────────────────
    /*
   * Build the final XLSX Uint8Array.
   *
   * • If loaded from an existing file → patch-only mode:
   *   – Sheets marked dirty (via markDirty()) are re-serialised
   *   – All unknown parts (pivot tables, VBA, drawings, macros…) are kept verbatim
   *   – Properties are patched on top of the original XML
   *
   * • If created from scratch → full build mode
   */
    public async Task<byte[]> Build()
    {
        SyncLegacyProperties();
        return await (_readResult != null ? BuildPatched() : BuildFresh());
    }

    // ── Patch-mode ────────────────────────────────────────────────────────────
    private async Task<byte[]> BuildPatched()
    {
        var rr = _readResult;
        List<ZipEntry> entries = [];
        var hasDirty = _dirtySheets.Count > 0;
        var styles = new StyleRegistry();
        var shared = new SharedStrings();
        // When any sheet is dirty we must re-serialise ALL sheets so that every
        // sheet uses the same fresh style-registry / shared-strings indices.
        // When nothing is dirty we preserve the original styles & shared strings.
        var sheetXmls = new Dictionary<int, string>();
        // Map of original table column names keyed by "sheetIdx:tableIdx" — saved before sync
        var origTableColNames = new Dictionary<string, List<string>>();
        if (hasDirty)
        {
            // Sync table column names with actual header row cell values before serialising,
            // so that both the sheet XML and table XML are consistent.
            for (int i = 0; i < Sheets.Count; i++)
            {
                var ws = Sheets.At(i);
                var tables = ws.GetTables();
                for (int ti = 0; ti < tables.Count; ti++)
                {
                    var tbl = tables.At(ti);
                    // Save original names before mutation
                    origTableColNames[$"{Str(i)}:{Str(ti)}"] = tbl.Columns.Select((c) => c.Name).ToList();
                    var parts3 = Helpers.ParseRange(tbl.Ref);
                    var startRow = parts3.StartRow;
                    var startCol = parts3.StartCol;
                    var usedNames = new HashSet<string>();
                    for (int ci = 0; ci < tbl.Columns.Count; ci++)
                    {
                        var cell = ws.GetCell(startRow, startCol + ci);
                        var cellVal = cell.Value;
                        string strVal = null;
                        if (cellVal == null)
                        {
                            strVal = null;
                        }
                        else if (cellVal is CellValue.Date(var date))
                        {
                            strVal = IsoDateString(date);
                        }
                        else if (cellVal is CellValue.Error(var error))
                        {
                            strVal = Str(error.Error);
                        }
                        else
                        {
                            strVal = Str(cellVal);
                        }

                        var baseName = strVal ?? tbl.Columns.At(ci).Name;
                        // Ensure uniqueness (Excel auto-renames duplicates with numeric suffix)
                        var finalName = baseName;
                        var dup = 2;
                        while (usedNames.Contains(finalName))
                        {
                            finalName = $"{Str(baseName)}{Str(dup++)}";
                        }

                        usedNames.Add(finalName);
                        // Update both table column name and header cell
                        tbl.Columns.At(ci).Name = finalName;
                        if (cellVal == null)
                        {
                            cell.Value = finalName;
                        }
                        else if (cellVal is not CellValue.Text(var text))
                        {
                            cell.Value = finalName;
                        }
                        else if (text != finalName)
                        {
                            cell.Value = finalName;
                        }
                    }
                }
            }

            // Preserve original dxf entries so table dataDxfId references remain valid.
            // Extract raw <dxf>...</dxf> inner content from the original styles XML.
            var dxfRe = Rx("<dxf>([\\s\\S]*?)<\\/dxf>|<dxf\\/>", "g");
            List<string> rawDxfs = [];
            foreach (var m in dxfRe.MatchRows(rr.StylesXml))
                rawDxfs.Add(m.At(1) ?? "");
            if (rawDxfs.Count != 0)
                styles.PrependRawDxfs(rawDxfs);
            for (int i = 0; i < Sheets.Count; i++)
            {
                sheetXmls[i] = Sheets.At(i).ToXml(styles, shared);
            }
        }

        // ── Core properties ────────────────────────────────────────────────────
        entries.Add(new ZipEntry { Name = "docProps/core.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildCoreXml(new CoreProperties { Title = CoreProperties.Title ?? rr.Core?.Title, Subject = CoreProperties.Subject ?? rr.Core?.Subject, Creator = CoreProperties.Creator ?? rr.Core?.Creator, Keywords = CoreProperties.Keywords ?? rr.Core?.Keywords, Description = CoreProperties.Description ?? rr.Core?.Description, LastModifiedBy = CoreProperties.LastModifiedBy ?? rr.Core?.LastModifiedBy, Revision = CoreProperties.Revision ?? rr.Core?.Revision, Created = CoreProperties.Created ?? rr.Core?.Created, Modified = CoreProperties.Modified ?? rr.Core?.Modified, Category = CoreProperties.Category ?? rr.Core?.Category, ContentStatus = CoreProperties.ContentStatus ?? rr.Core?.ContentStatus, Language = CoreProperties.Language ?? rr.Core?.Language, Identifier = CoreProperties.Identifier ?? rr.Core?.Identifier, Version = CoreProperties.Version ?? rr.Core?.Version } with { Created = (CoreProperties.Created ?? rr.Core.Created) ?? OutputTimestamp, Modified = OutputTimestamp ?? DateTime.UtcNow })) });
        // ── Extended properties ────────────────────────────────────────────────
        entries.Add(new ZipEntry { Name = "docProps/app.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildAppXml(new ExtendedProperties { Application = ExtendedProperties.Application ?? rr.Extended?.Application, AppVersion = ExtendedProperties.AppVersion ?? rr.Extended?.AppVersion, Company = ExtendedProperties.Company ?? rr.Extended?.Company, Manager = ExtendedProperties.Manager ?? rr.Extended?.Manager, DocSecurity = ExtendedProperties.DocSecurity ?? rr.Extended?.DocSecurity, ScaleCrop = ExtendedProperties.ScaleCrop ?? rr.Extended?.ScaleCrop, LinksUpToDate = ExtendedProperties.LinksUpToDate ?? rr.Extended?.LinksUpToDate, SharedDoc = ExtendedProperties.SharedDoc ?? rr.Extended?.SharedDoc, HyperlinksChanged = ExtendedProperties.HyperlinksChanged ?? rr.Extended?.HyperlinksChanged, HeadingPairs = ExtendedProperties.HeadingPairs ?? rr.Extended?.HeadingPairs, TitlesOfParts = ExtendedProperties.TitlesOfParts ?? rr.Extended?.TitlesOfParts, Characters = ExtendedProperties.Characters ?? rr.Extended?.Characters, CharactersByWord = ExtendedProperties.CharactersByWord ?? rr.Extended?.CharactersByWord, Words = ExtendedProperties.Words ?? rr.Extended?.Words, Lines = ExtendedProperties.Lines ?? rr.Extended?.Lines, Paragraphs = ExtendedProperties.Paragraphs ?? rr.Extended?.Paragraphs, Pages = ExtendedProperties.Pages ?? rr.Extended?.Pages, Slides = ExtendedProperties.Slides ?? rr.Extended?.Slides, Notes = ExtendedProperties.Notes ?? rr.Extended?.Notes, HiddenSlides = ExtendedProperties.HiddenSlides ?? rr.Extended?.HiddenSlides, MmClips = ExtendedProperties.MmClips ?? rr.Extended?.MmClips, Template = ExtendedProperties.Template ?? rr.Extended?.Template, PresentationFormat = ExtendedProperties.PresentationFormat ?? rr.Extended?.PresentationFormat, TotalTime = ExtendedProperties.TotalTime ?? rr.Extended?.TotalTime, DigitalSignature = ExtendedProperties.DigitalSignature ?? rr.Extended?.DigitalSignature, HyperlinkBase = ExtendedProperties.HyperlinkBase ?? rr.Extended?.HyperlinkBase } with { TitlesOfParts = Sheets.Select((s) => s.Name).ToList(), HeadingPairs = HeadingPairs() }, rr.ExtendedUnknownRaw)) });
        // ── Custom properties ──────────────────────────────────────────────────
        List<CustomProperty> customProps = CustomProperties.Count > 0 ? CustomProperties : (rr.HasCustomProps ? rr.Custom : null);
        if (customProps != null && customProps.Count > 0)
        {
            entries.Add(new ZipEntry { Name = "docProps/custom.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildCustomXml(customProps)) });
        }

        // ── Workbook XML (patch sheet names + add new sheets) ─────────────────
        entries.Add(new ZipEntry { Name = "xl/workbook.xml", Data = Helpers.StrToBytes(PatchWorkbookXml(rr.WorkbookXml, rr)) });
        // ── Connections ─────────────────────────────────────────────────────────
        var connectionsXml = ConnectionsXml(rr.ConnectionsXml);
        if (!string.IsNullOrEmpty(connectionsXml))
        {
            entries.Add(new ZipEntry { Name = "xl/connections.xml", Data = Helpers.StrToBytes(connectionsXml) });
        }

        // ── Styles & shared strings ────────────────────────────────────────────
        if (hasDirty)
        {
            // All sheets re-serialised → use fresh registries
            entries.Add(new ZipEntry { Name = "xl/styles.xml", Data = Helpers.StrToBytes(styles.ToXml()) });
            entries.Add(new ZipEntry { Name = "xl/sharedStrings.xml", Data = Helpers.StrToBytes(shared.ToXml()) });
        }
        else
        {
            // No sheets modified → preserve originals so indices remain valid
            entries.Add(new ZipEntry { Name = "xl/styles.xml", Data = Helpers.StrToBytes(rr.StylesXml) });
            entries.Add(new ZipEntry { Name = "xl/sharedStrings.xml", Data = Helpers.StrToBytes(rr.SharedXml) });
        }

        // ── Sheets ────────────────────────────────────────────────────────────
        for (int i = 0; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            string folder = ws.IsChartSheet ? "chartsheets" : (ws.IsDialogSheet ? "dialogsheets" : "worksheets");
            var path = $"xl/{Str(folder)}/sheet{Str(i + 1)}.xml";
            if (hasDirty)
            {
                if (ws.IsChartSheet)
                {
                    entries.Add(new ZipEntry { Name = path, Data = Helpers.StrToBytes(ws.ToChartSheetXml()) });
                }
                else if (ws.IsDialogSheet)
                {
                    entries.Add(new ZipEntry { Name = path, Data = Helpers.StrToBytes(ws.ToDialogSheetXml(styles, shared)) });
                }
                else
                {
                    entries.Add(new ZipEntry { Name = path, Data = Helpers.StrToBytes(sheetXmls.GetValueOrDefault(i) ?? "") });
                }
            }
            else
            {
                // Preserve original sheet verbatim (unknownParts are already in originalXml)
                entries.Add(new ZipEntry { Name = path, Data = Helpers.StrToBytes(rr.Sheets.At(i)?.OriginalXml ?? "") });
            }
        }

        // ── Table XMLs — preserve originals verbatim, only regenerate truly new tables ──
        var allTablePaths = new HashSet<string>();
        for (int i = 0; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            var tables = ws.GetTables();
            var paths = rr.Sheets.At(i)?.TablePaths ?? [];
            var xmls = rr.Sheets.At(i)?.TableXmls ?? [];
            for (int j = 0; j < tables.Count; j++)
            {
                var tblPath = paths.At(j);
                if (!string.IsNullOrEmpty(tblPath))
                {
                    allTablePaths.Add(tblPath);
                    if (j < xmls.Count)
                    {
                        // Preserve original table XML — update ref and column names if changed
                        var xml = xmls.At(j);
                        var origRefMatch = xml.MatchGroups(Rx("\\bref=\"([^\"]+)\"", ""));
                        if (origRefMatch != null && origRefMatch.At(1) != tables.At(j).Ref)
                        {
                            xml = xml.ReplaceMatch($"ref=\"{origRefMatch.At(1)}\"", $"ref=\"{Str(tables.At(j).Ref)}\"");
                        }

                        // Sync column names in the XML with the updated in-memory names
                        if (hasDirty)
                        {
                            var origNames = origTableColNames.GetValueOrDefault($"{Str(i)}:{Str(j)}");
                            if (origNames != null)
                            {
                                for (int ci = 0; ci < tables.At(j).Columns.Count; ci++)
                                {
                                    var origName = origNames.At(ci);
                                    var newName = tables.At(j).Columns.At(ci).Name;
                                    if ((!string.IsNullOrEmpty(origName)) && origName != newName)
                                    {
                                        xml = xml.ReplaceMatch($"name=\"{Helpers.EscapeXml(origName)}\"", $"name=\"{Helpers.EscapeXml(newName)}\"");
                                    }
                                }
                            }
                        }

                        entries.Add(new ZipEntry { Name = tblPath, Data = Helpers.StrToBytes(xml) });
                    }
                    else
                    {
                        // New table without original XML — generate from scratch
                        var idMatch = tblPath.MatchGroups(Rx("table(\\d+)\\.xml$", ""));
                        int tableId = idMatch != null ? ParseInt(idMatch.At(1), 10) : j + 1;
                        entries.Add(new ZipEntry { Name = tblPath, Data = Helpers.StrToBytes(TableBuilder.BuildTableXml(tables.At(j), tableId)) });
                    }
                }
            }
        }

        // ── Unknown parts — verbatim ──────────────────────────────────────────
        foreach (var item4 in rr.UnknownParts)
        {
            var (path, data) = item4;
            // Skip table files already emitted above
            if (allTablePaths.Contains(path))
                continue;
            // Skip vbaProject.bin if we're managing VBA ourselves
            if (path == "xl/vbaProject.bin" && VbaProject != null)
                continue;
            // Skip rels files already emitted from allRels
            if (rr.AllRels.ContainsKey(path))
                continue;
            // Drop calcChain.xml when sheets are dirty (Excel rebuilds it)
            if (hasDirty && path == "xl/calcChain.xml")
                continue;
            entries.Add(new ZipEntry { Name = path, Data = data });
        }

        // ── VBA project ─────────────────────────────────────────────────────
        if (VbaProject != null)
        {
            EnsureVbaSheetModules();
            entries.Add(new ZipEntry { Name = "xl/vbaProject.bin", Data = VbaProject.Build() });
        }

        // ── Rels ──────────────────────────────────────────────────────────────
        entries.Add(new ZipEntry { Name = "_rels/.rels", Data = Helpers.StrToBytes(BuildRootRels(customProps != null && customProps.Count > 0)) });
        entries.Add(new ZipEntry { Name = "xl/_rels/workbook.xml.rels", Data = Helpers.StrToBytes(BuildWorkbookRels(rr, hasDirty)) });
        foreach (var item6 in rr.AllRels)
        {
            var (relPath, relMap) = item6;
            if (relPath == "xl/_rels/workbook.xml.rels" || relPath == "_rels/.rels")
                continue;
            entries.Add(new ZipEntry { Name = relPath, Data = Helpers.StrToBytes(RelsToXml(relMap)) });
        }

        // ── Content types ──────────────────────────────────────────────────────
        entries.Add(new ZipEntry { Name = "[Content_Types].xml", Data = Helpers.StrToBytes(PatchContentTypes(rr.ContentTypesXml, customProps != null && customProps.Count > 0, hasDirty)) });
        return Zip.BuildZip(entries, new ZipOptions { Level = CompressionLevel });
    }

    // ── Fresh build ───────────────────────────────────────────────────────────
    private async Task<byte[]> BuildFresh()
    {
        var styles = new StyleRegistry();
        var shared = new SharedStrings();
        List<ZipEntry> entries = [];
        // Register custom table styles
        foreach (var item8 in _customTableStyles)
        {
            var (name, def) = item8;
            styles.RegisterTableStyle(name, def);
        }

        var globalRId = 1;
        foreach (var ws in Sheets)
        {
            ws.RId = $"rId{Str(globalRId++)}";
        }

        List<AllImageInfo> allImages = [];
        List<AllChartInfo> allCharts = [];
        List<AllTableInfo> allTables = [];
        List<AllPivotTableInfo> allPivotTables = [];
        var sheetImageRIds = new Dictionary<Worksheet, List<string>>();
        var sheetChartRIds = new Dictionary<Worksheet, List<string>>();
        var sheetTableRIds = new Dictionary<Worksheet, List<string>>();
        var sheetPivotRIds = new Dictionary<Worksheet, List<string>>();
        var imgCtr = 1;
        var chartCtr = 1;
        var tableCtr = 1;
        var vmlCtr = 1;
        var pivotCtr = 1;
        var pivotCacheIdCtr = 0;
        var ctrlPropGlobal = 0;
        var oleObjGlobal = 0;
        foreach (var ws in Sheets)
        {
            var imgs = ws.GetImages();
            var charts = ws.GetCharts();
            var tables = ws.GetTables();
            List<string> imgRIds = [];
            List<string> chartRIds = [];
            List<string> tblRIds = [];
            if (imgs.Count != 0 || charts.Count != 0 || ws.GetShapes().Count != 0 || ws.GetWordArt().Count != 0 || ws.GetMathEquations().Count != 0 || ws.GetTableSlicers().Count != 0 || ws.GetOleObjects().Count != 0)
                ws.DrawingRId = $"rId{Str(globalRId++)}";
            var controls = ws.GetFormControls();
            // legacyDrawing needed for comments OR form controls (they share VML)
            if (ws.GetComments().Count != 0 || controls.Count != 0)
                ws.LegacyDrawingRId = $"rId{Str(globalRId++)}";
            foreach (var img in imgs)
            {
                var r = $"rId{Str(globalRId++)}";
                imgRIds.Add(r);
                allImages.Add(new AllImageInfo { Ws = ws, Img = img, Ext = ImageExt(img.Format), Idx = imgCtr++ });
            }

            for (int i = 0; i < charts.Count; i++)
            {
                var r = $"rId{Str(globalRId++)}";
                chartRIds.Add(r);
                allCharts.Add(new AllChartInfo { Ws = ws, ChartIdx = i, GlobalIdx = chartCtr++ });
            }

            for (int i = 0; i < tables.Count; i++)
            {
                var r = $"rId{Str(globalRId++)}";
                tblRIds.Add(r);
                allTables.Add(new AllTableInfo { Ws = ws, TableIdx = i, GlobalTableId = tableCtr++ });
            }

            // Allocate OLE object rIds
            List<string> oleRIds = [];
            List<string> oleIconRIds = [];
            foreach (var ole in ws.GetOleObjects())
            {
                oleRIds.Add($"rId{Str(globalRId++)}");
                if (ole.IconData != null)
                    oleIconRIds.Add($"rId{Str(globalRId++)}");
                else
                    oleIconRIds.Add("");
            }

            ws.OleRIds = oleRIds;
            ws.OleIconRIds = oleIconRIds;
            // Allocate ctrlProp rIds for each form control
            List<string> ctrlPropRIds = [];
            for (int ci = 0; ci < controls.Count; ci++)
                ctrlPropRIds.Add($"rId{Str(globalRId++)}");
            ws.CtrlPropRIds = ctrlPropRIds;
            sheetImageRIds[ws] = imgRIds;
            sheetChartRIds[ws] = chartRIds;
            sheetTableRIds[ws] = tblRIds;
            ws.TableRIds = tblRIds;
            List<string> ptRIds = [];
            foreach (var pt in ws.GetPivotTables())
            {
                var pivotRId = $"rId{Str(globalRId++)}";
                var cacheRId = $"rId{Str(globalRId++)}";
                ptRIds.Add(pivotRId);
                allPivotTables.Add(new AllPivotTableInfo { Ws = ws, Pt = pt, PivotIdx = pivotCtr++, CacheId = pivotCacheIdCtr++, PivotRId = pivotRId, CacheRId = cacheRId });
            }

            sheetPivotRIds[ws] = ptRIds;
        }

        // ── Cell images (in-cell pictures via richData) ──────────────────────
        List<AllCellImageInfo> allCellImages = [];
        var cellImgCtr = imgCtr;
        var vmCounter = 1;
        foreach (var ws in Sheets)
        {
            ws.CellImageVm = new Dictionary<string, int>();
            foreach (var ci in ws.GetCellImages())
            {
                var ext = ImageExt(ci.Format);
                allCellImages.Add(new AllCellImageInfo { Img = ci, Ext = ext, Idx = cellImgCtr++ });
                ws.CellImageVm[ci.Cell] = vmCounter++;
                // Ensure the cell exists in the cells map so it gets emitted with vm attr
                ws.GetCellByRef(ci.Cell);
            }
        }

        var hasCellImages = allCellImages.Count > 0;
        // ── Slicer info collection ───────────────────────────────────────────
        var sheetSlicerMap = new Dictionary<Worksheet, SheetSlicerEntry>();
        List<SlicerCacheEntry> allSlicerCaches = [];
        var slicerDefCtr = 0;
        var slicerCacheCtr = 0;
        // Collect table slicers per sheet
        foreach (var ws in Sheets)
        {
            var tSlicers = ws.GetTableSlicers();
            if (tSlicers.Count != 0)
            {
                sheetSlicerMap[ws] = new SheetSlicerEntry
                {
                    TableSlicers = new List<TableSlicerInfo>(),
                    PivotSlicers = new List<PivotSlicerInfo>(),
                    SlicerDefRId = "",
                    SlicerDefIdx = 0
                };
            }
        }

        // Map pivot slicers to sheets via pivot table name
        foreach (var ps in PivotSlicers)
        {
            foreach (var ws in Sheets)
            {
                if (ws.GetPivotTables().Any((p) => p.Name == ps.PivotTableName))
                {
                    if (!sheetSlicerMap.ContainsKey(ws))
                    {
                        sheetSlicerMap[ws] = new SheetSlicerEntry
                        {
                            TableSlicers = new List<TableSlicerInfo>(),
                            PivotSlicers = new List<PivotSlicerInfo>(),
                            SlicerDefRId = "",
                            SlicerDefIdx = 0
                        };
                    }

                    break;
                }
            }
        }

        // Allocate rIds and populate slicer cache info
        foreach (var item10 in sheetSlicerMap)
        {
            var (ws, info) = item10;
            if (string.IsNullOrEmpty(ws.DrawingRId))
                ws.DrawingRId = $"rId{Str(globalRId++)}";
            info.SlicerDefRId = $"rId{Str(globalRId++)}";
            info.SlicerDefIdx = ++slicerDefCtr;
            ws.SlicerRId = info.SlicerDefRId;
            List<SlicerDrawingInfo> drawingInfo = [];
            // Table slicers
            foreach (var s in ws.GetTableSlicers())
            {
                var table = ws.GetTables().Find((t) => t.Name == s.TableName);
                var tableEntry = allTables.Find((t) => t.Ws == ws && ws.GetTables().At(t.TableIdx) == table);
                var tableId = tableEntry?.GlobalTableId ?? 1;
                int columnIndex = table != null ? (table.Columns?.FindIndex((c) => c.Name == s.ColumnName) ?? 0) + 1 : 1;
                info.TableSlicers.Add(new TableSlicerInfo { Slicer = s, TableId = tableId, ColumnIndex = columnIndex });
                drawingInfo.Add(new SlicerDrawingInfo { Name = s.Name, Cell = s.Cell });
                allSlicerCaches.Add(new SlicerCacheEntry { Name = s.Name + "_cache", SourceName = s.ColumnName, Type = "table", RId = $"rId{Str(globalRId++)}", Idx = ++slicerCacheCtr, TableId = tableId, ColumnIndex = columnIndex, SortOrder = s.SortOrder ?? "ascending" });
            }

            // Pivot slicers on this sheet
            foreach (var ps in PivotSlicers)
            {
                var pt = ws.GetPivotTables().Find((p) => p.Name == ps.PivotTableName);
                if (pt == null)
                    continue;
                var ptEntry = allPivotTables.Find((p) => p.Ws == ws && p.Pt == pt);
                var sheetIdx = Sheets.IndexOf(ws) + 1;
                // Get unique values for the slicer field from source data
                List<string> items = [];
                var sourceWs = Sheets.Find((s) => s.Name == pt.SourceSheet);
                if (sourceWs != null)
                {
                    var sourceData = sourceWs.ReadRange(pt.SourceRef);
                    var headers = (sourceData.At(0) ?? []).Select((v) => Str(v ?? "")).ToList();
                    var fieldIdx = headers.IndexOf(ps.FieldName);
                    if (fieldIdx >= 0)
                    {
                        var uniqueSet = new HashSet<string>();
                        for (int r = 1; r < sourceData.Count; r++)
                            uniqueSet.Add(Str(sourceData.At(r).At(fieldIdx) ?? ""));
                        items = (List<string>)[.. uniqueSet];
                    }
                }

                info.PivotSlicers.Add(new PivotSlicerInfo { Slicer = ps, PivotCacheId = ptEntry?.CacheId ?? 0 });
                drawingInfo.Add(new SlicerDrawingInfo { Name = ps.Name, Cell = ps.Cell });
                allSlicerCaches.Add(new SlicerCacheEntry { Name = ps.Name + "_cache", SourceName = ps.FieldName, Type = "pivot", RId = $"rId{Str(globalRId++)}", Idx = ++slicerCacheCtr, PivotTableName = ps.PivotTableName, PivotCacheId = ptEntry?.CacheId ?? 0, TabId = sheetIdx, Items = items });
            }

            ws.SlicerDrawingInfo = drawingInfo;
        }

        var hasSlicers = sheetSlicerMap.Count > 0;
        var hasCustom = CustomProperties.Count > 0;
        var hasVba = VbaProject != null;
        // Content types
        var imgCTs = new HashSet<string>();
        foreach (var ext in allImages.Select(i => i.Ext).Concat(allCellImages.Select(i => i.Ext)))
        {
            var ct = ImageContentType(ext);
            imgCTs.Add($"<Default Extension=\"{Str(ext)}\" ContentType=\"{Str(ct)}\"/>");
        }

        var sheetsWithComments = Sheets.Where((ws) => ws.GetComments().Count > 0).ToList();
        var sheetsWithVml = Sheets.Where((ws) => (ws.GetComments().Count != 0 ? ws.GetComments().Count : ws.GetFormControls().Count) > 0).ToList();
        string vmlCT = sheetsWithVml.Count != 0 ? "<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>" : "";
        var vmlIdx = 0;
        var commentsCTs = sheetsWithComments.Select(_ => $"<Override PartName=\"/xl/comments{Str(++vmlIdx)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"/>").JoinText("");
        // ctrlProp content types — skip dialog sheets (they use pure VML)
        var ctrlPropCtr = 0;
        List<string> ctrlPropCTs = [];
        foreach (var ws in Sheets)
        {
            if (ws.IsDialogSheet)
                continue;
            for (int ci = 0; ci < ws.GetFormControls().Count; ci++)
            {
                ctrlPropCTs.Add($"<Override PartName=\"/xl/ctrlProps/ctrlProp{Str(++ctrlPropCtr)}.xml\" ContentType=\"application/vnd.ms-excel.controlproperties+xml\"/>");
            }
        }

        // OLE embeddings content type
        var hasOleObjects = Sheets.Any((ws) => ws.GetOleObjects().Count > 0);
        string oleCT = hasOleObjects ? "<Default Extension=\"bin\" ContentType=\"application/vnd.openxmlformats-officedocument.oleObject\"/>" : "";
        entries.Add(new ZipEntry { Name = "[Content_Types].xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">\n<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>\n<Default Extension=\"xml\" ContentType=\"application/xml\"/>\n{Str(vmlCT)}\n{Str(oleCT)}\n{((List<string>)[.. imgCTs]).JoinText("")}\n<Override PartName=\"/xl/workbook.xml\" ContentType=\"{Str(hasVba ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : (IsTemplate ? "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"))}\"/>\n{Str(hasVba ? "<Override PartName=\"/xl/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/>" : "")}\n<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>\n<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>\n<Override PartName=\"/xl/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>\n{Sheets.Where((ws) => !ws.IsChartSheet && !ws.IsDialogSheet).Select((ws) => { var idx = Sheets.IndexOf(ws); return $"<Override PartName=\"/xl/worksheets/sheet{Str(idx + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>"; }).JoinText("")}\n{Sheets.Where((ws) => ws.IsChartSheet).Select((ws) => { var idx = Sheets.IndexOf(ws); return $"<Override PartName=\"/xl/chartsheets/sheet{Str(idx + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml\"/>"; }).JoinText("")}\n{Sheets.Where((ws) => ws.IsDialogSheet).Select((ws) => { var idx = Sheets.IndexOf(ws); return $"<Override PartName=\"/xl/dialogsheets/sheet{Str(idx + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml\"/>"; }).JoinText("")}\n{Sheets.Where((ws) => ws.DrawingRId != "").Select((_, i) => $"<Override PartName=\"/xl/drawings/drawing{Str(i + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawing+xml\"/>").JoinText("")}\n{allCharts.Select((item14) => { var parts15 = item14; var globalIdx = item14.GlobalIdx; return $"<Override PartName=\"/xl/charts/chart{Str(globalIdx)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chart+xml\"/>"; }).JoinText("")}\n{allTables.Select((item16) => { var parts17 = item16; var globalTableId = item16.GlobalTableId; return $"<Override PartName=\"/xl/tables/table{Str(globalTableId)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>"; }).JoinText("")}\n{allPivotTables.Select((p) => $"<Override PartName=\"/xl/pivotTables/pivotTable{Str(p.PivotIdx)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml\"/>").JoinText("\n")}\n{allPivotTables.Select((p) => $"<Override PartName=\"/xl/pivotCache/pivotCacheDefinition{Str(p.PivotIdx)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml\"/>").JoinText("\n")}\n{allPivotTables.Select((p) => $"<Override PartName=\"/xl/pivotCache/pivotCacheRecords{Str(p.PivotIdx)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml\"/>").JoinText("\n")}\n{Str(commentsCTs)}\n{ctrlPropCTs.JoinText("")}\n<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>\n<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>\n{Str(hasCustom ? "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>" : "")}\n{Str(Connections.Count != 0 ? "<Override PartName=\"/xl/connections.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml\"/>" : "")}\n{ExternalLinks.Select((_, i) => $"<Override PartName=\"/xl/externalLinks/externalLink{Str(i + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml\"/>").JoinText("\n")}\n{sheetSlicerMap.Values.Select((info) => $"<Override PartName=\"/xl/slicers/slicer{Str(info.SlicerDefIdx)}.xml\" ContentType=\"application/vnd.ms-excel.slicer+xml\"/>").JoinText("\n")}\n{allSlicerCaches.Select((sc) => $"<Override PartName=\"/xl/slicerCaches/slicerCache{Str(sc.Idx)}.xml\" ContentType=\"application/vnd.ms-excel.slicerCache+xml\"/>").JoinText("\n")}\n{Sheets.SelectMany((ws) => ws.GetQueryTables()).Select((_, i) => $"<Override PartName=\"/xl/queryTables/queryTable{Str(i + 1)}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml\"/>").JoinText("\n")}\n{Str(hasCellImages ? "<Override PartName=\"/xl/metadata.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml\"/>\n<Override PartName=\"/xl/richData/rdrichvalue.xml\" ContentType=\"application/vnd.ms-excel.rdrichvalue+xml\"/>\n<Override PartName=\"/xl/richData/rdRichValueStructure.xml\" ContentType=\"application/vnd.ms-excel.rdrichvaluestructure+xml\"/>\n<Override PartName=\"/xl/richData/richValueRel.xml\" ContentType=\"application/vnd.ms-excel.richvaluerel+xml\"/>\n<Override PartName=\"/xl/richData/rdRichValueTypes.xml\" ContentType=\"application/vnd.ms-excel.rdrichvaluetypes+xml\"/>\n<Override PartName=\"/xl/richData/rdarray.xml\" ContentType=\"application/vnd.ms-excel.rdarray+xml\"/>" : "")}\n</Types>") });
        entries.Add(new ZipEntry { Name = "_rels/.rels", Data = Helpers.StrToBytes(BuildRootRels(hasCustom)) });
        entries.Add(new ZipEntry { Name = "xl/_rels/workbook.xml.rels", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{Sheets.Select((ws, i) => { string type = ws.IsChartSheet ? "chartsheet" : (ws.IsDialogSheet ? "dialogsheet" : "worksheet"); string folder = ws.IsChartSheet ? "chartsheets" : (ws.IsDialogSheet ? "dialogsheets" : "worksheets"); return $"<Relationship Id=\"{Str(ws.RId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{Str(type)}\" Target=\"{Str(folder)}/sheet{Str(i + 1)}.xml\"/>"; }).JoinText("")}\n<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>\n<Relationship Id=\"rIdShared\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>\n<Relationship Id=\"rIdTheme\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/>\n{allPivotTables.Select((p) => $"<Relationship Id=\"{Str(p.CacheRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition{Str(p.PivotIdx)}.xml\"/>").JoinText("\n")}\n{allSlicerCaches.Select((sc) => $"<Relationship Id=\"{Str(sc.RId)}\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicerCache\" Target=\"slicerCaches/slicerCache{Str(sc.Idx)}.xml\"/>").JoinText("\n")}\n{Str(hasVba ? "<Relationship Id=\"rIdVBA\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/>" : "")}\n{Str(Connections.Count != 0 ? "<Relationship Id=\"rIdConns\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections\" Target=\"connections.xml\"/>" : "")}\n{ExternalLinks.Select((_, i) => $"<Relationship Id=\"rIdExtLink{Str(i + 1)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" Target=\"externalLinks/externalLink{Str(i + 1)}.xml\"/>").JoinText("\n")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdMeta\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata\" Target=\"metadata.xml\"/>" : "")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdRichValueRel\" Type=\"http://schemas.microsoft.com/office/2022/10/relationships/richValueRel\" Target=\"richData/richValueRel.xml\"/>" : "")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdRichValue\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue\" Target=\"richData/rdrichvalue.xml\"/>" : "")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdRichValueStruct\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure\" Target=\"richData/rdRichValueStructure.xml\"/>" : "")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdRichValueTypes\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes\" Target=\"richData/rdRichValueTypes.xml\"/>" : "")}\n{Str(hasCellImages ? "<Relationship Id=\"rIdRdArray\" Type=\"http://schemas.microsoft.com/office/2017/06/relationships/rdArray\" Target=\"richData/rdarray.xml\"/>" : "")}\n</Relationships>") });
        // ── VBA project binary ──────────────────────────────────────────────
        if (hasVba)
        {
            EnsureVbaSheetModules();
            entries.Add(new ZipEntry { Name = "xl/vbaProject.bin", Data = VbaProject.Build() });
        }

        var wbPrAttrs = new List<string>
        {
            Properties.Date1904 == true ? "date1904=\"1\"" : "",
            hasVba ? "codeName=\"ThisWorkbook\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        var date1904 = $"<workbookPr{Str(!string.IsNullOrEmpty(wbPrAttrs) ? " " + wbPrAttrs : "")}/>";
        var namedRangesXml = DefinedNamesXml(allSlicerCaches);
        string pivotCachesXml = allPivotTables.Count != 0 ? $"<pivotCaches>{allPivotTables.Select((p) => $"<pivotCache cacheId=\"{Str(p.CacheId)}\" r:id=\"{Str(p.CacheRId)}\"/>").JoinText("")}</pivotCaches>" : "";
        entries.Add(new ZipEntry { Name = "xl/workbook.xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n{Str(date1904)}\n<bookViews><workbookView xWindow=\"0\" yWindow=\"0\" windowWidth=\"14400\" windowHeight=\"8260\"{Str(_activeTabIndex != 0 ? $" activeTab=\"{Str(_activeTabIndex)}\"" : "")}/></bookViews>\n<sheets>{Sheets.Select((ws, i) => $"<sheet name=\"{Helpers.EscapeXml(ws.Name)}\" sheetId=\"{Str(i + 1)}\" r:id=\"{Str(ws.RId)}\"{Str((!string.IsNullOrEmpty(ws.Options?.State)) && ws.Options.State != "visible" ? $" state=\"{Str(ws.Options.State)}\"" : "")}/>").JoinText("")}</sheets>\n{Str(namedRangesXml)}\n{CalcPrXml()}\n{Str(pivotCachesXml)}\n{Str(hasSlicers ? ((Func<string>)(() => { var tableSlicers = allSlicerCaches.Where((sc) => sc.Type == "table").ToList(); var pivotSlicers = allSlicerCaches.Where((sc) => sc.Type == "pivot").ToList(); var xml = "<extLst>"; if (pivotSlicers.Count != 0) xml += $"<ext uri=\"{{BBE1A952-AA13-448e-AADC-164F8A28A991}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:slicerCaches>{pivotSlicers.Select((sc) => $"<x14:slicerCache r:id=\"{Str(sc.RId)}\"/>").JoinText("")}</x14:slicerCaches></ext>"; if (tableSlicers.Count != 0) xml += $"<ext uri=\"{{46BE6895-7355-4a93-B00E-2C351335B9C9}}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x15:slicerCaches>{tableSlicers.Select((sc) => $"<x14:slicerCache r:id=\"{Str(sc.RId)}\"/>").JoinText("")}</x15:slicerCaches></ext>"; xml += "</extLst>"; return xml; }))() : "")}\n</workbook>") });
        // ── Connections ─────────────────────────────────────────────────────────
        if (Connections.Count != 0)
        {
            entries.Add(new ZipEntry { Name = "xl/connections.xml", Data = Helpers.StrToBytes(ConnectionsXml()) });
        }

        // Per-sheet
        for (int i = 0; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            var imgRIds = sheetImageRIds.GetValueOrDefault(ws) ?? [];
            var cRIds = sheetChartRIds.GetValueOrDefault(ws) ?? [];
            var tblEntries = allTables.Where((t) => t.Ws == ws).ToList();
            var tblRIds_ = sheetTableRIds.GetValueOrDefault(ws) ?? [];
            // Determine sheet path based on type
            string sheetFolder = ws.IsChartSheet ? "chartsheets" : (ws.IsDialogSheet ? "dialogsheets" : "worksheets");
            var sheetPath = $"xl/{Str(sheetFolder)}/sheet{Str(i + 1)}.xml";
            // Generate appropriate XML based on sheet type
            if (ws.IsChartSheet)
            {
                entries.Add(new ZipEntry { Name = sheetPath, Data = Helpers.StrToBytes(ws.ToChartSheetXml()) });
            }
            else if (ws.IsDialogSheet)
            {
                entries.Add(new ZipEntry { Name = sheetPath, Data = Helpers.StrToBytes(ws.ToDialogSheetXml(styles, shared)) });
            }
            else
            {
                entries.Add(new ZipEntry { Name = sheetPath, Data = Helpers.StrToBytes(ws.ToXml(styles, shared)) });
            }

            List<string> wsRels = [];
            if (!string.IsNullOrEmpty(ws.DrawingRId))
            {
                var dIdx = Sheets.Where((s, j) => j <= i && s.DrawingRId != "").ToList().Count;
                wsRels.Add($"<Relationship Id=\"{Str(ws.DrawingRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing\" Target=\"../drawings/drawing{Str(dIdx)}.xml\"/>");
            }

            for (int j = 0; j < ws.GetImages().Count; j++)
            {
                var g = allImages.Where((x) => x.Ws == ws).ToList().At(j);
                if (g != null)
                    wsRels.Add($"<Relationship Id=\"{imgRIds.At(j)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image{Str(g.Idx)}.{Str(g.Ext)}\"/>");
            }

            for (int j = 0; j < tblEntries.Count; j++)
            {
                wsRels.Add($"<Relationship Id=\"{tblRIds_.At(j)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/table\" Target=\"../tables/table{Str(tblEntries.At(j).GlobalTableId)}.xml\"/>");
            }

            var ptRIds_ = sheetPivotRIds.GetValueOrDefault(ws) ?? [];
            var ptEntries = allPivotTables.Where((p) => p.Ws == ws).ToList();
            for (int j = 0; j < ptEntries.Count; j++)
            {
                wsRels.Add($"<Relationship Id=\"{ptRIds_.At(j)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\" Target=\"../pivotTables/pivotTable{Str(ptEntries.At(j).PivotIdx)}.xml\"/>");
            }

            // Slicer definition relationship
            var slicerInfo = sheetSlicerMap.GetValueOrDefault(ws);
            if (slicerInfo != null)
            {
                wsRels.Add($"<Relationship Id=\"{Str(slicerInfo.SlicerDefRId)}\" Type=\"http://schemas.microsoft.com/office/2007/relationships/slicer\" Target=\"../slicers/slicer{Str(slicerInfo.SlicerDefIdx)}.xml\"/>");
            }

            var sheetComments = ws.GetComments();
            var sheetControls = ws.GetFormControls();
            if ((sheetComments.Count != 0 || sheetControls.Count != 0) && (!string.IsNullOrEmpty(ws.LegacyDrawingRId)))
            {
                var vIdx = vmlCtr++;
                wsRels.Add($"<Relationship Id=\"{Str(ws.LegacyDrawingRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"../drawings/vmlDrawing{Str(vIdx)}.vml\"/>");
                if (sheetComments.Count != 0)
                {
                    var commRId = $"rId{Str(globalRId++)}";
                    wsRels.Add($"<Relationship Id=\"{Str(commRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"../comments{Str(vIdx)}.xml\"/>");
                    entries.Add(new ZipEntry { Name = $"xl/comments{Str(vIdx)}.xml", Data = Helpers.StrToBytes(BuildCommentsXml(sheetComments)) });
                }

                // Build comment VML shapes
                var commentShapes = sheetComments.Select((item18, ci) =>
                {
                    var row = item18.Row;
                    var col = item18.Col;
                    {
                        var left = (col + 1) * 64;
                        var top = (row - 1) * 20;
                        var sid = 1025 + i * 1000 + ci;
                        return $"<v:shape id=\"_x0000_s{Str(sid)}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:{Str(left)}pt;margin-top:{Str(top)}pt;width:108pt;height:59.25pt;z-index:{Str(ci + 1)};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">\n<v:fill color2=\"#ffffe1\"/>\n<v:shadow color=\"black\" obscured=\"t\"/>\n<v:path o:connecttype=\"none\"/>\n<v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"/></v:textbox>\n<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{Str(col + 1)},15,{Str(row - 1)},10,{Str(col + 3)},15,{Str(row + 4)},4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{Str(row - 1)}</x:Row><x:Column>{Str(col - 1)}</x:Column></x:ClientData>\n</v:shape>";
                    }
                }).ToList();
                // Build form control VML shapes — IDs must match <control shapeId> in Worksheet._formControlsXml()
                var ctrlBaseId = 1025 + ws.SheetIndex * 1000 + sheetComments.Count;
                var controlShapes = sheetControls.Select((ctrl, ci) => FormControlBuilder.BuildFormControlVmlShape(ctrl, ctrlBaseId + ci)).ToList();
                entries.Add(new ZipEntry { Name = $"xl/drawings/vmlDrawing{Str(vIdx)}.vml", Data = Helpers.StrToBytes(FormControlBuilder.BuildVmlWithControls(commentShapes, controlShapes)) });
                // ctrlProp rels and files — skip for dialog sheets (dialog controls are purely VML-based)
                if (!ws.IsDialogSheet)
                {
                    var ctrlRIds = ws.CtrlPropRIds;
                    for (int ci = 0; ci < sheetControls.Count; ci++)
                    {
                        var ctrlPropIdx = ++ctrlPropGlobal;
                        wsRels.Add($"<Relationship Id=\"{ctrlRIds.At(ci)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp\" Target=\"../ctrlProps/ctrlProp{Str(ctrlPropIdx)}.xml\"/>");
                        entries.Add(new ZipEntry { Name = $"xl/ctrlProps/ctrlProp{Str(ctrlPropIdx)}.xml", Data = Helpers.StrToBytes(FormControlBuilder.BuildCtrlPropXml(sheetControls.At(ci))) });
                    }
                }
            }

            // ── OLE object rels and embedding files ─────────────────────────────
            var oleObjects = ws.GetOleObjects();
            for (int oi = 0; oi < oleObjects.Count; oi++)
            {
                var ole = oleObjects.At(oi);
                var oleIdx = ++oleObjGlobal;
                var oleRId = ws.OleRIds.At(oi);
                if (ole.LinkToFile == true)
                {
                    // Linked OLE — external relationship (no embedded data)
                    wsRels.Add($"<Relationship Id=\"{Str(oleRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"{Helpers.EscapeXml(ole.LinkPath ?? "")}\" TargetMode=\"External\"/>");
                }
                else
                {
                    // Embedded OLE — package the data as a binary embedding
                    var embName = $"xl/embeddings/oleObject{Str(oleIdx)}.bin";
                    wsRels.Add($"<Relationship Id=\"{Str(oleRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject\" Target=\"../embeddings/oleObject{Str(oleIdx)}.bin\"/>");
                    byte[] oleData = ole.Data == null ? new byte[0] : ole.Data;
                    entries.Add(new ZipEntry { Name = embName, Data = oleData });
                }

                // Icon image for OLE object
                if (ole.IconData != null)
                {
                    var iconExt = ole.IconFormat ?? "emf";
                    var iconIdx = imgCtr++;
                    var iconRId = ws.OleIconRIds.At(oi);
                    wsRels.Add($"<Relationship Id=\"{Str(iconRId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image{Str(iconIdx)}.{Str(iconExt)}\"/>");
                    byte[] iconData = ole.IconData;
                    entries.Add(new ZipEntry { Name = $"xl/media/image{Str(iconIdx)}.{Str(iconExt)}", Data = iconData });
                }
            }

            if (wsRels.Count != 0)
            {
                entries.Add(new ZipEntry { Name = $"xl/{Str(sheetFolder)}/_rels/sheet{Str(i + 1)}.xml.rels", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{wsRels.JoinText("\n")}\n</Relationships>") });
            }

            if (!string.IsNullOrEmpty(ws.DrawingRId))
            {
                var dIdx = Sheets.Where((s, j) => j <= i && s.DrawingRId != "").ToList().Count;
                entries.Add(new ZipEntry { Name = $"xl/drawings/drawing{Str(dIdx)}.xml", Data = Helpers.StrToBytes(ws.ToDrawingXml(imgRIds, cRIds)) });
                List<string> dRels = [];
                for (int j = 0; j < ws.GetImages().Count; j++)
                {
                    var g = allImages.Where((x) => x.Ws == ws).ToList().At(j);
                    if (g != null)
                        dRels.Add($"<Relationship Id=\"{imgRIds.At(j)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image{Str(g.Idx)}.{Str(g.Ext)}\"/>");
                }

                for (int j = 0; j < ws.GetCharts().Count; j++)
                {
                    var g = allCharts.Where((x) => x.Ws == ws).ToList().At(j);
                    if (g != null)
                        dRels.Add($"<Relationship Id=\"{cRIds.At(j)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart{Str(g.GlobalIdx)}.xml\"/>");
                }

                if (dRels.Count != 0)
                {
                    entries.Add(new ZipEntry { Name = $"xl/drawings/_rels/drawing{Str(dIdx)}.xml.rels", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{dRels.JoinText("\n")}\n</Relationships>") });
                }
            }
        }

        foreach (var item20 in allImages)
        {
            var img = item20.Img;
            var ext = item20.Ext;
            var idx = item20.Idx;
            entries.Add(new ZipEntry { Name = $"xl/media/image{Str(idx)}.{Str(ext)}", Data = img.Data });
        }

        // ── Cell image media + richData files ────────────────────────────────
        if (hasCellImages)
        {
            List<string> cellImgRIds = [];
            List<string> cellImgRels = [];
            for (int ci = 0; ci < allCellImages.Count; ci++)
            {
                var parts22 = allCellImages.At(ci);
                var img = parts22.Img;
                var ext = parts22.Ext;
                var idx = parts22.Idx;
                var rId = $"rId{Str(ci + 1)}";
                cellImgRIds.Add(rId);
                cellImgRels.Add($"<Relationship Id=\"{Str(rId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"/xl/media/image{Str(idx)}.{Str(ext)}\"/>");
                entries.Add(new ZipEntry { Name = $"xl/media/image{Str(idx)}.{Str(ext)}", Data = img.Data });
            }

            entries.Add(new ZipEntry { Name = "xl/metadata.xml", Data = Helpers.StrToBytes(BuildMetadataXml(allCellImages.Count)) });
            entries.Add(new ZipEntry { Name = "xl/richData/rdrichvalue.xml", Data = Helpers.StrToBytes(BuildRichValueXml(allCellImages.Count)) });
            entries.Add(new ZipEntry { Name = "xl/richData/richValueRel.xml", Data = Helpers.StrToBytes(BuildRichValueRelXml(cellImgRIds)) });
            entries.Add(new ZipEntry { Name = "xl/richData/rdRichValueStructure.xml", Data = Helpers.StrToBytes(BuildRichValueStructureXml()) });
            entries.Add(new ZipEntry { Name = "xl/richData/rdRichValueTypes.xml", Data = Helpers.StrToBytes(BuildRichValueTypesXml()) });
            entries.Add(new ZipEntry { Name = "xl/richData/rdarray.xml", Data = Helpers.StrToBytes("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?><arrayData xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\" count=\"0\"></arrayData>") });
            entries.Add(new ZipEntry { Name = "xl/richData/_rels/richValueRel.xml.rels", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{cellImgRels.JoinText("\n")}\n</Relationships>") });
        }

        foreach (var item23 in allCharts)
        {
            var ws = item23.Ws;
            var chartIdx = item23.ChartIdx;
            var globalIdx = item23.GlobalIdx;
            entries.Add(new ZipEntry { Name = $"xl/charts/chart{Str(globalIdx)}.xml", Data = Helpers.StrToBytes(ChartBuilder.BuildChartXml(ws.GetCharts().At(chartIdx))) });
        }

        foreach (var item25 in allTables)
        {
            var ws = item25.Ws;
            var tableIdx = item25.TableIdx;
            var globalTableId = item25.GlobalTableId;
            entries.Add(new ZipEntry { Name = $"xl/tables/table{Str(globalTableId)}.xml", Data = Helpers.StrToBytes(TableBuilder.BuildTableXml(ws.GetTables().At(tableIdx), globalTableId)) });
        }

        foreach (var item27 in allPivotTables)
        {
            var ws = item27.Ws;
            var pt = item27.Pt;
            var pivotIdx = item27.PivotIdx;
            var cId = item27.CacheId;
            var sourceWs = Sheets.Find((s) => s.Name == pt.SourceSheet);
            List<List<CellValue>> sourceData = sourceWs != null ? sourceWs.ReadRange(pt.SourceRef) : [[]];
            var parts29 = PivotTableBuilder.BuildPivotTableFiles(pt, sourceData, pivotIdx, cId);
            var pivotTableXml = parts29.PivotTableXml;
            var cacheDefXml = parts29.CacheDefXml;
            var cacheRecordsXml = parts29.CacheRecordsXml;
            string wbRel(string type, string target)
            {
                return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{Str(type)}\" Target=\"{Str(target)}\"/>\n</Relationships>";
            }

            entries.Add(new ZipEntry { Name = $"xl/pivotTables/pivotTable{Str(pivotIdx)}.xml", Data = Helpers.StrToBytes(pivotTableXml) });
            entries.Add(new ZipEntry { Name = $"xl/pivotTables/_rels/pivotTable{Str(pivotIdx)}.xml.rels", Data = Helpers.StrToBytes(wbRel("pivotCacheDefinition", $"../pivotCache/pivotCacheDefinition{Str(pivotIdx)}.xml")) });
            entries.Add(new ZipEntry { Name = $"xl/pivotCache/pivotCacheDefinition{Str(pivotIdx)}.xml", Data = Helpers.StrToBytes(cacheDefXml) });
            entries.Add(new ZipEntry { Name = $"xl/pivotCache/_rels/pivotCacheDefinition{Str(pivotIdx)}.xml.rels", Data = Helpers.StrToBytes(wbRel("pivotCacheRecords", $"pivotCacheRecords{Str(pivotIdx)}.xml")) });
            entries.Add(new ZipEntry { Name = $"xl/pivotCache/pivotCacheRecords{Str(pivotIdx)}.xml", Data = Helpers.StrToBytes(cacheRecordsXml) });
        }

        entries.Add(new ZipEntry { Name = "xl/styles.xml", Data = Helpers.StrToBytes(styles.ToXml()) });
        entries.Add(new ZipEntry { Name = "xl/sharedStrings.xml", Data = Helpers.StrToBytes(shared.ToXml()) });
        // ── Theme ──────────────────────────────────────────────────────────────
        entries.Add(new ZipEntry { Name = "xl/theme/theme1.xml", Data = Helpers.StrToBytes(BuildThemeXml()) });
        // ── External Links ──────────────────────────────────────────────────────
        for (int i = 0; i < ExternalLinks.Count; i++)
        {
            var link = ExternalLinks.At(i);
            var idx = i + 1;
            var sheetsXml = link.Sheets.Select((s) =>
            {
                var dNames = s.DefinedNames?.Select((d) => $"<definedName name=\"{Helpers.EscapeXml(d.Name)}\" refersTo=\"{Helpers.EscapeXml(d.Ref)}\"/>").JoinText("") ?? "";
                return $"<sheetName val=\"{Helpers.EscapeXml(s.Name)}\"/>{Str(!string.IsNullOrEmpty(dNames) ? $"<sheetDataSet>{Str(dNames)}</sheetDataSet>" : "")}";
            }).JoinText("");
            entries.Add(new ZipEntry { Name = $"xl/externalLinks/externalLink{Str(idx)}.xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<externalLink xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n<externalBook r:id=\"rId1\"><sheetNames>{Str(sheetsXml)}</sheetNames></externalBook>\n</externalLink>") });
            entries.Add(new ZipEntry { Name = $"xl/externalLinks/_rels/externalLink{Str(idx)}.xml.rels", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath\" Target=\"{Helpers.EscapeXml(link.Target)}\" TargetMode=\"External\"/>\n</Relationships>") });
        }

        // ── Slicers (per-sheet definitions + caches) ───────────────────────────
        foreach (var item30 in sheetSlicerMap)
        {
            var (ws, info) = item30;
            List<string> allSheetSlicerItems = [];
            // Table slicer items
            foreach (var ts in info.TableSlicers)
            {
                var s = ts.Slicer;
                allSheetSlicerItems.Add($"<slicer name=\"{Helpers.EscapeXml(s.Name)}\" cache=\"{Helpers.EscapeXml(s.Name + "_cache")}\" caption=\"{Helpers.EscapeXml(s.Caption ?? s.ColumnName)}\" rowHeight=\"241300\" columnCount=\"{Str(s.ColumnCount ?? 1)}\" style=\"{Str(s.Style ?? "SlicerStyleLight1")}\"/>");
            }

            // Pivot slicer items
            foreach (var ps in info.PivotSlicers)
            {
                var s = ps.Slicer;
                allSheetSlicerItems.Add($"<slicer name=\"{Helpers.EscapeXml(s.Name)}\" cache=\"{Helpers.EscapeXml(s.Name + "_cache")}\" caption=\"{Helpers.EscapeXml(s.Caption ?? s.FieldName)}\" rowHeight=\"241300\" columnCount=\"{Str(s.ColumnCount ?? 1)}\" style=\"{Str(s.Style ?? "SlicerStyleLight1")}\"/>");
            }

            entries.Add(new ZipEntry { Name = $"xl/slicers/slicer{Str(info.SlicerDefIdx)}.xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<slicers xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" mc:Ignorable=\"x\">\n{allSheetSlicerItems.JoinText("\n")}\n</slicers>") });
        }

        // Slicer caches (all types unified)
        foreach (var sc in allSlicerCaches)
        {
            string cacheBody = default;
            if (sc.Type == "table")
            {
                cacheBody = $"<extLst><x:ext uri=\"{{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"><x15:tableSlicerCache tableId=\"{Str(sc.TableId)}\" column=\"{Str(sc.ColumnIndex)}\" sortOrder=\"{Str(sc.SortOrder ?? "ascending")}\"/></x:ext></extLst>";
            }
            else
            {
                var itemsXml = (sc.Items ?? []).Select((_, xi) => $"<i x=\"{Str(xi)}\" s=\"1\"/>").JoinText("");
                cacheBody = $"<pivotTables><pivotTable tabId=\"{Str(sc.TabId)}\" name=\"{Helpers.EscapeXml(sc.PivotTableName ?? "")}\"/></pivotTables>" + ((sc.Items?.Count ?? 0) != 0 ? $"<data><tabular pivotCacheId=\"{Str(sc.PivotCacheId)}\" showMissing=\"0\"><items count=\"{Str(sc.Items.Count)}\">{Str(itemsXml)}</items></tabular></data>" : "");
            }

            entries.Add(new ZipEntry { Name = $"xl/slicerCaches/slicerCache{Str(sc.Idx)}.xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<slicerCacheDefinition xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x\" name=\"{Helpers.EscapeXml(sc.Name)}\" sourceName=\"{Helpers.EscapeXml(sc.SourceName)}\">\n{Str(cacheBody)}\n</slicerCacheDefinition>") });
        }

        // ── Query Tables ────────────────────────────────────────────────────────
        var allQueryTables = Sheets.SelectMany((ws) => ws.GetQueryTables()).ToList();
        for (int i = 0; i < allQueryTables.Count; i++)
        {
            var qt = allQueryTables.At(i);
            entries.Add(new ZipEntry { Name = $"xl/queryTables/queryTable{Str(i + 1)}.xml", Data = Helpers.StrToBytes($"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<queryTable xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" name=\"{Helpers.EscapeXml(qt.Name)}\" connectionId=\"{Str(qt.ConnectionId)}\" autoFormatId=\"16\" applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"0\">\n<queryTableRefresh nextId=\"{Str((qt.Columns?.Count ?? 0) + 1)}\">\n<queryTableFields count=\"{Str(qt.Columns?.Count ?? 0)}\">\n{(qt.Columns ?? []).Select((c, ci) => $"<queryTableField id=\"{Str(ci + 1)}\" name=\"{Helpers.EscapeXml(c)}\" tableColumnId=\"{Str(ci + 1)}\"/>").JoinText("\n")}\n</queryTableFields>\n</queryTableRefresh>\n</queryTable>") });
        }

        var cp = CoreProperties with
        {
            Created = (CoreProperties.Created ?? OutputTimestamp) ?? DateTime.UtcNow,
            Modified = OutputTimestamp ?? DateTime.UtcNow
        };
        if (string.IsNullOrEmpty(cp.Creator) && (!string.IsNullOrEmpty(Properties.Author)))
            cp.Creator = Properties.Author;
        entries.Add(new ZipEntry { Name = "docProps/core.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildCoreXml(cp)) });
        entries.Add(new ZipEntry { Name = "docProps/app.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildAppXml(ExtendedProperties with { Application = ExtendedProperties.Application ?? "ExcelForge", Company = ExtendedProperties.Company ?? Properties.Company, TitlesOfParts = Sheets.Select((s) => s.Name).ToList(), HeadingPairs = HeadingPairs() })) });
        if (hasCustom)
            entries.Add(new ZipEntry { Name = "docProps/custom.xml", Data = Helpers.StrToBytes(ExcelForge.Properties.BuildCustomXml(CustomProperties)) });
        return Zip.BuildZip(entries, new ZipOptions { Level = CompressionLevel });
    }

    // ─── Internal helpers ──────────────────────────────────────────────────────
    private List<HeadingPair> HeadingPairs()
    {
        var normalCount = Sheets.Where((ws) => !ws.IsChartSheet && !ws.IsDialogSheet).ToList().Count;
        var chartCount = Sheets.Where((ws) => ws.IsChartSheet).ToList().Count;
        var dialogCount = Sheets.Where((ws) => ws.IsDialogSheet).ToList().Count;
        List<HeadingPair> pairs = [];
        if (normalCount != 0)
            pairs.Add(new HeadingPair { Name = "Worksheets", Count = normalCount });
        if (chartCount != 0)
            pairs.Add(new HeadingPair { Name = "Charts", Count = chartCount });
        if (dialogCount != 0)
            pairs.Add(new HeadingPair { Name = "Dialogs", Count = dialogCount });
        if (pairs.Count == 0)
            pairs.Add(new HeadingPair { Name = "Worksheets", Count = 0 });
        return pairs;
    }

    private void SyncLegacyProperties()
    {
        var p = Properties;
        if (!string.IsNullOrEmpty(p.Title))
            CoreProperties.Title ??= p.Title;
        if (!string.IsNullOrEmpty(p.Author))
            CoreProperties.Creator ??= p.Author;
        if (!string.IsNullOrEmpty(p.Subject))
            CoreProperties.Subject ??= p.Subject;
        if (!string.IsNullOrEmpty(p.Description))
            CoreProperties.Description ??= p.Description;
        if (!string.IsNullOrEmpty(p.Keywords))
            CoreProperties.Keywords ??= p.Keywords;
        if (!string.IsNullOrEmpty(p.Company))
            ExtendedProperties.Company ??= p.Company;
        if (!string.IsNullOrEmpty(p.LastModifiedBy))
            CoreProperties.LastModifiedBy ??= p.LastModifiedBy;
        if (p.Created != null)
            CoreProperties.Created ??= p.Created;
        if (!string.IsNullOrEmpty(p.Category))
            CoreProperties.Category ??= p.Category;
        if (!string.IsNullOrEmpty(p.Status))
            CoreProperties.ContentStatus ??= p.Status;
    }

    /* Ensure the VBA project has a document module for each worksheet. */
    private void EnsureVbaSheetModules()
    {
        if (VbaProject == null)
            return;
        // If the VBA project already has enough document modules (from an existing file),
        // don't add more — the existing code names may differ from display names.
        var existingDocModules = VbaProject.Modules.Where((m) => m.Type == "document" && m.Name != "ThisWorkbook").ToList();
        if (existingDocModules.Count >= Sheets.Count)
            return;
        foreach (var ws in Sheets)
        {
            var sheetCodeName = ws.Name.ReplaceMatch(Rx("[^A-Za-z0-9_]", "g"), "_");
            if (VbaProject.GetModule(sheetCodeName) == null)
            {
                VbaProject.AddModule(new VbaModule { Name = sheetCodeName, Type = "document", Code = "" });
            }
        }
    }

    private string PatchWorkbookXml(string originalXml, ReadResult rr = null)
    {
        var xml = originalXml;
        var origCount = rr?.Sheets.Count ?? Sheets.Count;
        for (int i = 0; i < Math.Min(Sheets.Count, origCount); i++)
        {
            xml = xml.ReplaceMatch(Rx($"(<sheet[^>]+sheetId=\"{Str(i + 1)}\"[^>]+)name=\"[^\"]*\""), $"$1name=\"{Helpers.EscapeXml(Sheets.At(i).Name)}\"");
        }

        // Add <sheet> entries for newly added sheets
        if (rr != null && Sheets.Count > origCount)
        {
            // Compute next available rId and sheetId
            var maxRId = 0;
            foreach (var item32 in rr.WorkbookRels)
            {
                var id = item32.Key;
                var n = ParseInt(id.ReplaceMatch(Rx("\\D", "g"), ""), 10);
                if (n > maxRId)
                    maxRId = n;
            }

            var maxSheetId = 0;
            foreach (var s in rr.Sheets)
            {
                var n = ParseInt(s.SheetId, 10);
                if (n > maxSheetId)
                    maxSheetId = n;
            }

            List<string> newSheetTags = [];
            for (int i = origCount; i < Sheets.Count; i++)
            {
                var ws = Sheets.At(i);
                var rId = $"rId{Str(++maxRId)}";
                var sheetId = ++maxSheetId;
                ws.RId = rId;
                ws.SheetIndex = sheetId;
                string stateAttr = ws.Options?.State == "hidden" ? " state=\"hidden\"" : (ws.Options?.State == "veryHidden" ? " state=\"veryHidden\"" : "");
                newSheetTags.Add($"<sheet name=\"{Helpers.EscapeXml(ws.Name)}\" sheetId=\"{Str(sheetId)}\" r:id=\"{Str(rId)}\"{Str(stateAttr)}/>");
            }

            xml = xml.ReplaceMatch("</sheets>", newSheetTags.JoinText("") + "</sheets>");
        }

        // Ensure codeName on workbookPr when VBA is present
        if (VbaProject != null && !xml.Contains("codeName="))
        {
            xml = xml.ReplaceMatch("<workbookPr", "<workbookPr codeName=\"ThisWorkbook\"");
            // If there's no workbookPr at all, add one before bookViews
            if (!xml.Contains("<workbookPr"))
            {
                xml = xml.ReplaceMatch("<bookViews", "<workbookPr codeName=\"ThisWorkbook\"/><bookViews");
            }
        }

        // Replace <definedNames> section with current named ranges
        var dnXml = DefinedNamesXml();
        if (xml.Contains("<definedNames"))
        {
            xml = xml.ReplaceMatch(Rx("<definedNames[\\s\\S]*?<\\/definedNames>", ""), dnXml);
        }
        else if (!string.IsNullOrEmpty(dnXml))
        {
            // Insert after </sheets>
            xml = xml.ReplaceMatch("</sheets>", $"</sheets>{Str(dnXml)}");
        }

        // Patch calcPr if calc settings are provided
        if (CalcSettings != null)
        {
            var newCalcPr = CalcPrXml();
            if (xml.Contains("<calcPr"))
            {
                xml = xml.ReplaceMatch(Rx("<calcPr[^>]*\\/>|<calcPr[^>]*>[\\s\\S]*?<\\/calcPr>", ""), newCalcPr);
            }
            else
            {
                xml = xml.ReplaceMatch("</workbook>", $"{Str(newCalcPr)}</workbook>");
            }
        }

        return xml;
    }

    private string DefinedNamesXml(List<SlicerCacheEntry> slicerCaches = null)
    {
        // Collect print areas from sheets
        List<NamedRange> printAreaNames = [];
        foreach (var ws in Sheets)
        {
            if (!string.IsNullOrEmpty(ws.PrintArea))
            {
                string @ref = ws.PrintArea.Contains("!") ? ws.PrintArea : $"'{Str(ws.Name)}'!{Str(ws.PrintArea)}";
                printAreaNames.Add(new NamedRange { Name = "_xlnm.Print_Area", Ref = @ref, Scope = ws.Name });
            }
        }

        // Add slicer cache defined names
        List<NamedRange> slicerNames = (slicerCaches ?? []).Select((sc) => new NamedRange { Name = sc.Name, Ref = "#N/A" }).ToList();
        var all = (List<NamedRange>)[.. NamedRanges, .. printAreaNames, .. slicerNames];
        if (all.Count == 0)
            return "";
        return $"<definedNames>{all.Select((nr) => { var attrs = $"name=\"{Helpers.EscapeXml(nr.Name)}\""; if (!string.IsNullOrEmpty(nr.Scope)) { var idx = Sheets.FindIndex((s) => s.Name == nr.Scope); if (idx >= 0) attrs += $" localSheetId=\"{Str(idx)}\""; } if (!string.IsNullOrEmpty(nr.Comment)) attrs += $" comment=\"{Helpers.EscapeXml(nr.Comment)}\""; return $"<definedName {Str(attrs)}>{Helpers.EscapeXml(nr.Ref)}</definedName>"; }).JoinText("")}</definedNames>";
    }

    /* Build the `<calcPr>` XML element from calcSettings */
    private string CalcPrXml()
    {
        var cs = CalcSettings;
        var attrs = "calcId=\"191028\"";
        if (cs != null)
        {
            if (cs.CalcMode == "manual")
                attrs += " calcMode=\"manual\"";
            else if (cs.CalcMode == "autoNoTable")
                attrs += " calcMode=\"autoNoTable\"";
            if (cs.FullCalcOnLoad == true)
                attrs += " fullCalcOnLoad=\"1\"";
            if (cs.Iterate == true)
            {
                attrs += " iterate=\"1\"";
                if (cs.IterateCount != null)
                    attrs += $" iterateCount=\"{Str(cs.IterateCount)}\"";
                if (cs.IterateDelta != null)
                    attrs += $" iterateDelta=\"{Str(cs.IterateDelta)}\"";
            }

            if (cs.FullPrecision == false)
                attrs += " fullPrecision=\"0\"";
            if (cs.CalcOnSave == false)
                attrs += " calcOnSave=\"0\"";
            if (cs.ConcurrentCalc == false)
                attrs += " concurrentCalc=\"0\"";
        }

        return $"<calcPr {Str(attrs)}/>";
    }

    /*
   * Build or patch connections.xml.
   * If originalXml is provided and no new connections were added, preserve original.
   * Otherwise generate fresh XML from connections array.
   */
    private string ConnectionsXml(string originalXml = null)
    {
        if (Connections.Count == 0)
            return "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<connections xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">{Connections.Select((c) =>
        {// Use preserved raw XML for round-tripped connections
            if (!string.IsNullOrEmpty(c.RawXml)) return c.RawXml; // Generate fresh XML for new connections
            var attrs = $" id=\"{Str(c.Id)}\" name=\"{Helpers.EscapeXml(c.Name)}\" type=\"{Str(WorkbookReader.ConnTypeToNum(c.Type))}\" refreshedVersion=\"6\""; if (!string.IsNullOrEmpty(c.Description)) attrs += $" description=\"{Helpers.EscapeXml(c.Description)}\""; if (c.RefreshOnLoad == true) attrs += " refreshOnLoad=\"1\""; if (c.Background == true) attrs += " background=\"1\""; if (c.SaveData == true) attrs += " saveData=\"1\""; if (c.KeepAlive == true) attrs += " keepAlive=\"1\""; if ((c.Interval ?? 0) != 0) attrs += $" interval=\"{Str(c.Interval)}\""; string dbPr = (!string.IsNullOrEmpty(c.ConnectionString)) || (!string.IsNullOrEmpty(c.Command)) ? $"<dbPr{Str(!string.IsNullOrEmpty(c.ConnectionString) ? $" connection=\"{Helpers.EscapeXml(c.ConnectionString)}\"" : "")}{Str(!string.IsNullOrEmpty(c.Command) ? $" command=\"{Helpers.EscapeXml(c.Command)}\"" : "")}{Str(!string.IsNullOrEmpty(c.CommandType) ? $" commandType=\"{Str(WorkbookReader.CmdTypeToNum(c.CommandType))}\"" : "")}/>" : ""; return $"<connection{Str(attrs)}>{Str(dbPr)}</connection>";
        }).JoinText("")}</connections>";
    }

    private string BuildWorkbookRels(ReadResult rr, bool dropCalcChain = false)
    {
        var rels = rr.WorkbookRels.Where((item36) =>
        {
            var (_, rel) = item36;
            return !(dropCalcChain && rel.Type.Contains("/calcChain"));
        }).Select((item34) =>
        {
            var (id, rel) = item34;
            return $"<Relationship Id=\"{Str(id)}\" Type=\"{Str(rel.Type)}\" Target=\"{Str(rel.Target)}\"/>";
        }).ToList();
        // Add rels for newly added sheets (rId assigned by _patchWorkbookXml)
        var origCount = rr.Sheets.Count;
        for (int i = origCount; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            string folder = ws.IsChartSheet ? "chartsheets" : (ws.IsDialogSheet ? "dialogsheets" : "worksheets");
            string type = ws.IsChartSheet ? "chartsheet" : (ws.IsDialogSheet ? "dialogsheet" : "worksheet");
            rels.Add($"<Relationship Id=\"{Str(ws.RId)}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{Str(type)}\" Target=\"{Str(folder)}/sheet{Str(i + 1)}.xml\"/>");
        }

        if (!rr.WorkbookRels.Values.Any((r) => r.Type.Contains("/styles")))
            rels.Add("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
        if (!rr.WorkbookRels.Values.Any((r) => r.Type.Contains("/sharedStrings")))
            rels.Add("<Relationship Id=\"rIdShared\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>");
        if (VbaProject != null && !rr.WorkbookRels.Values.Any((r) => r.Type.Contains("vbaProject")))
            rels.Add("<Relationship Id=\"rIdVBA\" Type=\"http://schemas.microsoft.com/office/2006/relationships/vbaProject\" Target=\"vbaProject.bin\"/>");
        if (Connections.Count != 0 && !rr.WorkbookRels.Values.Any((r) => r.Type.Contains("/connections")))
            rels.Add("<Relationship Id=\"rIdConns\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections\" Target=\"connections.xml\"/>");
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{rels.JoinText("\n")}\n</Relationships>";
    }

    private string RelsToXml(Dictionary<string, RelEntry> relMap)
    {
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n{relMap.Select((item38) => { var (id, r) = item38; return $"<Relationship Id=\"{Helpers.EscapeXml(id)}\" Type=\"{Helpers.EscapeXml(r.Type)}\" Target=\"{Helpers.EscapeXml(r.Target)}\"{Str(!string.IsNullOrEmpty(r.TargetMode) ? $" TargetMode=\"{Helpers.EscapeXml(r.TargetMode)}\"" : "")}/>"; }).JoinText("\n")}\n</Relationships>";
    }

    private string BuildThemeXml()
    {
        var t = Theme;
        var majorFont = t?.MajorFont ?? "Calibri Light";
        var minorFont = t?.MinorFont ?? "Calibri";
        var defaultColors = new List<DefaultColorInfo>
        {
            new DefaultColorInfo
            {
                Name = "dk1",
                Color = "000000"
            },
            new DefaultColorInfo
            {
                Name = "lt1",
                Color = "FFFFFF"
            },
            new DefaultColorInfo
            {
                Name = "dk2",
                Color = "44546A"
            },
            new DefaultColorInfo
            {
                Name = "lt2",
                Color = "E7E6E6"
            },
            new DefaultColorInfo
            {
                Name = "accent1",
                Color = "4472C4"
            },
            new DefaultColorInfo
            {
                Name = "accent2",
                Color = "ED7D31"
            },
            new DefaultColorInfo
            {
                Name = "accent3",
                Color = "A5A5A5"
            },
            new DefaultColorInfo
            {
                Name = "accent4",
                Color = "FFC000"
            },
            new DefaultColorInfo
            {
                Name = "accent5",
                Color = "5B9BD5"
            },
            new DefaultColorInfo
            {
                Name = "accent6",
                Color = "70AD47"
            },
            new DefaultColorInfo
            {
                Name = "hlink",
                Color = "0563C1"
            },
            new DefaultColorInfo
            {
                Name = "folHlink",
                Color = "954F72"
            }
        };
        var colors = t?.Colors?.Select((c) =>
        {
            var hex = c.Color.ReplaceMatch(Rx("^#", ""), "");
            if (hex.Length == 8)
                hex = hex.SubstringRange(2);
            return new DefaultColorInfo
            {
                Name = c.Name,
                Color = hex
            };
        }).ToList() ?? defaultColors;
        var colorElements = colors.Select((c) =>
        {
            if (c.Name == "dk1" || c.Name == "lt1")
            {
                return $"<a:{Str(c.Name)}><a:sysClr val=\"{Str(c.Name == "dk1" ? "windowText" : "window")}\" lastClr=\"{Str(c.Color)}\"/></a:{Str(c.Name)}>";
            }

            return $"<a:{Str(c.Name)}><a:srgbClr val=\"{Str(c.Color)}\"/></a:{Str(c.Name)}>";
        }).JoinText("");
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<a:theme xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" name=\"{Helpers.EscapeXml(t?.Name ?? "Office Theme")}\">\n<a:themeElements>\n<a:clrScheme name=\"Office\">{Str(colorElements)}</a:clrScheme>\n<a:fontScheme name=\"Office\">\n<a:majorFont><a:latin typeface=\"{Helpers.EscapeXml(majorFont)}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:majorFont>\n<a:minorFont><a:latin typeface=\"{Helpers.EscapeXml(minorFont)}\"/><a:ea typeface=\"\"/><a:cs typeface=\"\"/></a:minorFont>\n</a:fontScheme>\n<a:fmtScheme name=\"Office\">\n<a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:lumMod val=\"110000\"/><a:satMod val=\"105000\"/><a:tint val=\"67000\"/></a:schemeClr></a:gs><a:gs pos=\"50000\"><a:schemeClr val=\"phClr\"><a:lumMod val=\"105000\"/><a:satMod val=\"103000\"/><a:tint val=\"73000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:lumMod val=\"105000\"/><a:satMod val=\"109000\"/><a:tint val=\"81000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:satMod val=\"103000\"/><a:lumMod val=\"102000\"/><a:tint val=\"94000\"/></a:schemeClr></a:gs><a:gs pos=\"50000\"><a:schemeClr val=\"phClr\"><a:satMod val=\"110000\"/><a:lumMod val=\"100000\"/><a:shade val=\"100000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:lumMod val=\"99000\"/><a:satMod val=\"120000\"/><a:shade val=\"78000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill></a:fillStyleLst>\n<a:lnStyleLst><a:ln w=\"6350\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln><a:ln w=\"12700\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln><a:ln w=\"19050\" cap=\"flat\" cmpd=\"sng\" algn=\"ctr\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:prstDash val=\"solid\"/><a:miter lim=\"800000\"/></a:ln></a:lnStyleLst>\n<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad=\"57150\" dist=\"19050\" dir=\"5400000\" algn=\"ctr\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"63000\"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>\n<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill><a:solidFill><a:schemeClr val=\"phClr\"><a:tint val=\"95000\"/><a:satMod val=\"170000\"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape=\"1\"><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"phClr\"><a:tint val=\"93000\"/><a:satMod val=\"150000\"/><a:shade val=\"98000\"/><a:lumMod val=\"102000\"/></a:schemeClr></a:gs><a:gs pos=\"50000\"><a:schemeClr val=\"phClr\"><a:tint val=\"98000\"/><a:satMod val=\"130000\"/><a:shade val=\"90000\"/><a:lumMod val=\"103000\"/></a:schemeClr></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"phClr\"><a:shade val=\"63000\"/><a:satMod val=\"120000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill></a:bgFillStyleLst>\n</a:fmtScheme>\n</a:themeElements>\n<a:objectDefaults/>\n<a:extraClrSchemeLst/>\n</a:theme>";
    }

    private string BuildRootRels(bool hasCustom)
    {
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>\n<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties\" Target=\"docProps/core.xml\"/>\n<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties\" Target=\"docProps/app.xml\"/>\n{Str(hasCustom ? "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties\" Target=\"docProps/custom.xml\"/>" : "")}\n</Relationships>";
    }

    private string PatchContentTypes(string originalXml, bool addCustom, bool dropCalcChain = false)
    {
        var xml = originalXml;
        if (dropCalcChain)
            xml = xml.ReplaceMatch(Rx("<Override[^>]*calcChain[^>]*\\/>", "g"), "");
        if (!xml.Contains("sharedStrings"))
            xml = xml.ReplaceMatch("</Types>", "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>\n</Types>");
        if (addCustom && !xml.Contains("custom-properties"))
            xml = xml.ReplaceMatch("</Types>", "<Override PartName=\"/docProps/custom.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.custom-properties+xml\"/>\n</Types>");
        if (VbaProject != null)
        {
            // Add vbaProject.bin content type override if missing
            if (!xml.Contains("vbaProject.bin"))
                xml = xml.ReplaceMatch("</Types>", "<Override PartName=\"/xl/vbaProject.bin\" ContentType=\"application/vnd.ms-office.vbaProject\"/>\n</Types>");
            // Switch workbook content type to macro-enabled
            xml = xml.ReplaceMatch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.ms-excel.sheet.macroEnabled.main+xml");
        }

        if (IsTemplate && VbaProject == null)
        {
            xml = xml.ReplaceMatch("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml");
        }

        if (Connections.Count != 0 && !xml.Contains("connections.xml"))
            xml = xml.ReplaceMatch("</Types>", "<Override PartName=\"/xl/connections.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml\"/>\n</Types>");
        // Add content type overrides for newly added sheets
        for (int i = 0; i < Sheets.Count; i++)
        {
            var ws = Sheets.At(i);
            string folder = ws.IsChartSheet ? "chartsheets" : (ws.IsDialogSheet ? "dialogsheets" : "worksheets");
            string ct = ws.IsChartSheet ? "application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml" : (ws.IsDialogSheet ? "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
            var partName = $"/xl/{Str(folder)}/sheet{Str(i + 1)}.xml";
            if (!xml.Contains(partName))
                xml = xml.ReplaceMatch("</Types>", $"<Override PartName=\"{Str(partName)}\" ContentType=\"{Str(ct)}\"/>\n</Types>");
        }

        return xml;
    }

    // ─── Output ────────────────────────────────────────────────────────────────
    public async Task<string> BuildBase64()
    {
        var bytes = await Build();
        var bin = "";
        for (int i = 0; i < bytes.Length; i++)
            bin += CharString(bytes[i]);
        return Btoa(bin);
    }

    public async Task WriteFile(string path) => await File.WriteAllBytesAsync(path, await Build());
    // ─── Comments helpers ──────────────────────────────────────────────────────
    private string BuildCommentsXml(List<CellComment> comments)
    {
        var authors = (List<string>)[.. new HashSet<string>(comments.Select((c) => c.Comment.Author ?? "").ToList())];
        var authorsXml = authors.Select((a) => $"<author>{Helpers.EscapeXml(a)}</author>").JoinText("");
        var commentsXml = comments.Select((item40) =>
        {
            var row = item40.Row;
            var col = item40.Col;
            var comment = item40.Comment;
            {
                var @ref = $"{Helpers.ColIndexToLetter(col)}{Str(row)}";
                var authorIdx = authors.IndexOf(comment.Author ?? "");
                string textXml = default;
                if (comment.RichText != null && comment.RichText.Count > 0)
                {
                    textXml = comment.RichText.Select((run) =>
                    {
                        var rPr = "";
                        if (run.Font != null)
                        {
                            var f = run.Font;
                            if (f.Bold == true)
                                rPr += "<b/>";
                            if (f.Italic == true)
                                rPr += "<i/>";
                            if ((!string.IsNullOrEmpty(f.Underline)) && f.Underline != "none")
                                rPr += $"<u val=\"{Str(f.Underline == "single" ? "single" : f.Underline)}\"/>";
                            if (f.Strike == true)
                                rPr += "<strike/>";
                            if (IsNonzero(f.Size))
                                rPr += $"<sz val=\"{Str(f.Size)}\"/>";
                            if (!string.IsNullOrEmpty(f.Color))
                                rPr += $"<color rgb=\"{Str(f.Color)}\"/>";
                            if (!string.IsNullOrEmpty(f.Name))
                                rPr += $"<rFont val=\"{Helpers.EscapeXml(f.Name)}\"/>";
                            if (f.Family != null)
                                rPr += $"<family val=\"{Str(f.Family)}\"/>";
                        }

                        string rPrTag = !string.IsNullOrEmpty(rPr) ? $"<rPr>{Str(rPr)}</rPr>" : "";
                        return $"<r>{Str(rPrTag)}<t xml:space=\"preserve\">{Helpers.EscapeXml(run.Text)}</t></r>";
                    }).JoinText("");
                }
                else
                {
                    textXml = $"<r><t>{Helpers.EscapeXml(comment.Text)}</t></r>";
                }

                return $"<comment ref=\"{Str(@ref)}\" authorId=\"{Str(authorIdx)}\"><text>{Str(textXml)}</text></comment>";
            }
        }).JoinText("");
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\n<authors>{Str(authorsXml)}</authors>\n<commentList>{Str(commentsXml)}</commentList>\n</comments>";
    }

    private string BuildVmlXml(List<CellComment> comments, int sheetIdx)
    {
        var shapes = comments.Select((item42, i) =>
        {
            var row = item42.Row;
            var col = item42.Col;
            {
                // Position the comment box roughly 2 columns right and 0 rows above the cell
                var left = (col + 1) * 64;
                var top = (row - 1) * 20;
                return $"<v:shape id=\"_x0000_s{Str(1025 + sheetIdx * 1000 + i)}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:{Str(left)}pt;margin-top:{Str(top)}pt;width:108pt;height:59.25pt;z-index:{Str(i + 1)};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">\n<v:fill color2=\"#ffffe1\"/>\n<v:shadow color=\"black\" obscured=\"t\"/>\n<v:path o:connecttype=\"none\"/>\n<v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"/></v:textbox>\n<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>{Str(col + 1)},15,{Str(row - 1)},10,{Str(col + 3)},15,{Str(row + 4)},4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{Str(row - 1)}</x:Row><x:Column>{Str(col - 1)}</x:Column></x:ClientData>\n</v:shape>";
            }
        }).JoinText("\n");
        return $"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>\n<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>\n{Str(shapes)}\n</xml>";
    }

    public Task Download(string filename = "workbook.xlsx") => WriteFile(filename);
}

public static partial class WorkbookFunctions
{
    /* Map image file extension to MIME content type */
    internal static string ImageContentType(string ext)
    {
        switch (ext)
        {
            case "jpg":
                {
                    return "image/jpeg";
                }

            case "png":
                {
                    return "image/png";
                }

            case "gif":
                {
                    return "image/gif";
                }

            case "bmp":
                {
                    return "image/bmp";
                }

            case "tiff":
                {
                    return "image/tiff";
                }

            case "emf":
                {
                    return "image/x-emf";
                }

            case "wmf":
                {
                    return "image/x-wmf";
                }

            case "svg":
                {
                    return "image/svg+xml";
                }

            case "ico":
                {
                    return "image/x-icon";
                }

            case "webp":
                {
                    return "image/webp";
                }

            default:
                {
                    return $"image/{Str(ext)}";
                }
        }
    }

    /* Map ImageFormat to file extension used in the ZIP */
    internal static string ImageExt(string format)
    {
        return format == "jpeg" ? "jpg" : format;
    }

    // ─── Cell Image (richData) XML builders ─────────────────────────────────────
    internal static string BuildMetadataXml(int count)
    {
        var bks = Enumerable.Range(0, count).Select((_, i) => $"<bk><extLst><ext uri=\"{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}\"><xlrd:rvb i=\"{Str(i)}\"/></ext></extLst></bk>").JoinText("");
        var cellBks = Enumerable.Range(0, count).Select((_, i) => $"<bk><rc t=\"1\" v=\"{Str(i)}\"/></bk>").JoinText("");
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + "<metadata xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"" + " xmlns:xlrd=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\">" + "<metadataTypes count=\"1\">" + "<metadataType name=\"XLRICHVALUE\" minSupportedVersion=\"120000\" copy=\"1\" pasteAll=\"1\" pasteValues=\"1\" merge=\"1\" splitFirst=\"1\" rowColShift=\"1\" clearFormats=\"1\" clearComments=\"1\" assign=\"1\" coerce=\"1\"/>" + "</metadataTypes>" + $"<futureMetadata name=\"XLRICHVALUE\" count=\"{Str(count)}\">{Str(bks)}</futureMetadata>" + $"<valueMetadata count=\"{Str(count)}\">{Str(cellBks)}</valueMetadata>" + "</metadata>";
    }

    internal static string BuildRichValueXml(int count)
    {
        var rvs = Enumerable.Range(0, count).Select((_, i) => $"<rv s=\"0\"><v>{Str(i)}</v><v>5</v><v></v></rv>").JoinText("");
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + $"<rvData xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" count=\"{Str(count)}\">{Str(rvs)}</rvData>";
    }

    internal static string BuildRichValueRelXml(List<string> rIds)
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + "<richValueRels xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel\"" + " xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" + rIds.Select((id) => $"<rel r:id=\"{Str(id)}\"/>").JoinText("") + "</richValueRels>";
    }

    internal static string BuildRichValueStructureXml()
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + "<rvStructures xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata\" count=\"1\">" + "<s t=\"_localImage\"><k n=\"_rvRel:LocalImageIdentifier\" t=\"i\"/><k n=\"CalcOrigin\" t=\"i\"/><k n=\"Text\" t=\"s\"/></s>" + "</rvStructures>";
    }

    internal static string BuildRichValueTypesXml()
    {
        return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + "<rvTypesInfo xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2\"" + " xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"" + " mc:Ignorable=\"x\"" + " xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" + "<global><keyFlags>" + "<key name=\"_Self\"><flag name=\"ExcludeFromFile\" value=\"1\"/><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_DisplayString\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_Flags\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_Format\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_SubLabel\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_Attribution\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_Icon\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_Display\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_CanonicalPropertyNames\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "<key name=\"_ClassificationId\"><flag name=\"ExcludeFromCalcComparison\" value=\"1\"/></key>" + "</keyFlags></global>" + "<types></types>" + "</rvTypesInfo>";
    }
}

public record TableSlicerInfo
{
    public TableSlicer Slicer { get; set; }
    public int TableId { get; set; }
    public int ColumnIndex { get; set; }
}

public record PivotSlicerInfo
{
    public PivotSlicer Slicer { get; set; }
    public int PivotCacheId { get; set; }
}

public record FontInfo
{
    public string Name { get; set; }
    public double? Size { get; set; }
    public bool? Bold { get; set; }
    public bool? Italic { get; set; }
    public string Underline { get; set; }
    public bool? Strike { get; set; }
    public string Color { get; set; }
    public string Scheme { get; set; }
    public int? Charset { get; set; }
    public int? Family { get; set; }
    public string VertAlign { get; set; }
}

public record TableStyleDefinition
{
    public CellStyle HeaderRow { get; set; }
    public CellStyle DataRow1 { get; set; }
    public CellStyle DataRow2 { get; set; }
    public CellStyle TotalRow { get; set; }
}

public record AllImageInfo
{
    public Worksheet Ws { get; set; }
    public Image Img { get; set; }
    public string Ext { get; set; }
    public int Idx { get; set; }
}

public record AllChartInfo
{
    public Worksheet Ws { get; set; }
    public int ChartIdx { get; set; }
    public int GlobalIdx { get; set; }
}

public record AllTableInfo
{
    public Worksheet Ws { get; set; }
    public int TableIdx { get; set; }
    public int GlobalTableId { get; set; }
}

public record AllPivotTableInfo
{
    public Worksheet Ws { get; set; }
    public PivotTable Pt { get; set; }
    public int PivotIdx { get; set; }
    public int CacheId { get; set; }
    public string PivotRId { get; set; }
    public string CacheRId { get; set; }
}

public record AllCellImageInfo
{
    public CellImage Img { get; set; }
    public string Ext { get; set; }
    public int Idx { get; set; }
}

public record SlicerDrawingInfo
{
    public string Name { get; set; }
    public string Cell { get; set; }
}

public record DefaultColorInfo
{
    public string Name { get; set; }
    public string Color { get; set; }
}

public record CellComment
{
    public int Row { get; set; }
    public int Col { get; set; }
    public Comment Comment { get; set; }
}
