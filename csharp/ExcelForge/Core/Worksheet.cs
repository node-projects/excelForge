// Corresponds to src/core/Worksheet.ts
using static ExcelForge.Conversions;
using static ExcelForge.WorksheetFunctions;

namespace ExcelForge;

public static partial class WorksheetFunctions
{
    /* Escape XML element content (only &, <, > — quotes are valid in element text) */
    internal static Regex _xmlContentRe = Rx("[&<>]", "g");
    internal static Dictionary<string, string> _xmlContentEsc = new Dictionary<string, string>
    {
        ["&"] = "&amp;",
        ["<"] = "&lt;",
        [">"] = "&gt;"
    };
    internal static string EscapeXmlContent(string s)
    {
        return _xmlContentRe.IsMatch(s) ? s.ReplaceMatch(_xmlContentRe, (ch) => _xmlContentEsc.GetValueOrDefault(ch)) : s;
    }

    /* Emit a <color> element handling theme:X, #hex, and AARRGGBB formats */
    internal static string ColorEl(string c)
    {
        if (c.StartsWith("theme:"))
        {
            var rest = c.SliceRange(6);
            var tintIdx = rest.IndexOf(":tint:");
            if (tintIdx >= 0)
            {
                var theme = rest.SliceRange(0, tintIdx);
                var tint = rest.SliceRange(tintIdx + 6);
                return $"<color theme=\"{Str(theme)}\" tint=\"{Str(tint)}\"/>";
            }

            return $"<color theme=\"{Str(rest)}\"/>";
        }

        string rgb = c.StartsWith("#") ? "FF" + c.SliceRange(1) : c;
        return $"<color rgb=\"{Str(rgb)}\"/>";
    }

    // SUBTOTAL function numbers (101–110 ignore hidden rows, matching Excel table behaviour)
    internal static Dictionary<string, int> SUBTOTAL_FN = new Dictionary<string, int>
    {
        ["average"] = 101,
        ["count"] = 102,
        ["countNums"] = 103,
        ["max"] = 104,
        ["min"] = 105,
        ["stdDev"] = 107,
        ["sum"] = 109,
        ["var"] = 110,
        ["vars"] = 111
    };
}

public class Worksheet
{
    public string Name { get; set; }

    private Dictionary<int, Dictionary<int, Cell>> Cells = [];
    private List<MergeRange> Merges = [];
    private List<Image> Images = [];
    private List<CellImage> CellImages = [];
    private List<Chart> Charts = [];
    private List<ConditionalFormat> ConditionalFormats = [];
    private List<Table> Tables = [];
    private List<PivotTable> PivotTables = [];
    private List<Sparkline> Sparklines = [];
    private List<FormControl> FormControls = [];
    private List<Shape> Shapes = [];
    private List<WordArt> WordArt = [];
    private List<QueryTable> QueryTables = [];
    private List<TableSlicer> TableSlicers = [];
    private List<MathEquation> MathEquations = [];
    private List<OleObject> OleObjects = [];
    private Dictionary<int, ColumnDef> ColDefs = [];
    private Dictionary<int, RowDef> RowDefs = [];
    private Dictionary<string, DataValidation> DataValidations = [];
    private List<PageBreak> RowBreaks = [];
    private List<PageBreak> ColBreaks = [];
    /* Raw XML fragments for elements we don't parse */
    private List<string> PreservedXml = [];
    /* Counter for shared formula indices */
    private int _nextSharedIdx = 0;
    public WorksheetOptions Options { get; set; }
    public SheetView View { get; set; }
    public FreezePane FreezePane { get; set; }
    public SplitPane SplitPane { get; set; }
    public SheetProtection Protection { get; set; }
    public PageSetup PageSetup { get; set; }
    public PageMargins PageMargins { get; set; }
    public HeaderFooter HeaderFooter { get; set; }
    public PrintOptions PrintOptions { get; set; }
    public AutoFilter AutoFilter { get; set; }
    /* True when this sheet is a chart sheet (entire sheet is a single chart) */
    internal bool IsChartSheet { get; set; } = false;
    /* True when this sheet is a dialog sheet (Excel 5 dialog) */
    internal bool IsDialogSheet { get; set; } = false;
    // assigned by workbook
    public int SheetIndex { get; set; } = 0;
    public string RId { get; set; } = "";
    public string DrawingRId { get; set; } = "";
    public string LegacyDrawingRId { get; set; } = "";
    public List<string> TableRIds { get; set; } = new List<string>();
    public List<string> CtrlPropRIds { get; set; } = new List<string>();
    public string SlicerRId { get; set; } = "";
    /* Back-reference to the owning workbook — set by Workbook when the sheet is added/loaded */
    internal Workbook Workbook { get; set; }
    /* Slicer info for drawing XML generation — set by Workbook._buildFresh() */
    internal List<SlicerDrawingInfo> SlicerDrawingInfo { get; set; } = new List<SlicerDrawingInfo>();

    public Worksheet(string name, WorksheetOptions options = null)
    {
        options ??= new WorksheetOptions();
        Name = name;
        Options = options with
        {
            Name = name
        };
    }

    // ─── Workbook-level convenience methods ──────────────────────────────────────
    /* Mark this sheet as dirty so it will be re-serialised on write. */
    public void MarkDirty()
    {
        Workbook?.MarkDirty(Name);
    }

    /* Make this sheet the active (selected) tab in the workbook. */
    public void SetActive()
    {
        Workbook?.SetActiveSheet(Name);
    }

    public Cell GetCell(int row, int col)
    {
        var rowMap = Cells.GetValueOrDefault(row);
        if (rowMap == null)
        {
            rowMap = new Dictionary<int, Cell>();
            Cells[row] = rowMap;
        }

        var cell = rowMap.GetValueOrDefault(col);
        if (cell == null)
        {
            cell = new Cell();
            rowMap[col] = cell;
        }

        return cell;
    }

    public Cell GetCellByRef(string @ref)
    {
        var parts1 = Helpers.CellRefToIndices(@ref);
        var row = parts1.Row;
        var col = parts1.Col;
        return GetCell(row, col);
    }

    public Worksheet SetCell(int row, int col, Cell cell)
    {
        var rowMap = Cells.GetValueOrDefault(row);
        if (rowMap == null)
        {
            rowMap = new Dictionary<int, Cell>();
            Cells[row] = rowMap;
        }

        rowMap[col] = cell;
        return this;
    }

    public Worksheet SetValue(int row, int col, CellValue value)
    {
        var cell = GetCell(row, col);
        // Clear properties that take precedence during serialisation
        cell.Formula = null;
        cell.ArrayFormula = null;
        cell.RichText = null;
        cell._sharedIdx = null;
        cell._sharedRef = null;
        cell._dynamic = false;
        cell.Value = value;
        return this;
    }

    public Worksheet SetFormula(int row, int col, string formula)
    {
        var cell = GetCell(row, col);
        // Clear properties that take precedence or conflict during serialisation
        cell.ArrayFormula = null;
        cell.RichText = null;
        cell._sharedIdx = null;
        cell._sharedRef = null;
        cell._dynamic = false;
        cell.Formula = formula;
        return this;
    }

    /* Set a dynamic array formula (spill formula) on a cell. The formula will spill results automatically. */
    public Worksheet SetDynamicArrayFormula(int row, int col, string formula)
    {
        var cell = GetCell(row, col);
        // Clear properties that conflict during serialisation
        cell.Formula = null;
        cell.RichText = null;
        cell._sharedIdx = null;
        cell._sharedRef = null;
        cell.ArrayFormula = formula;
        cell._dynamic = true;
        return this;
    }

    /* Set a shared formula. The master cell defines the formula; dependent cells reference it by index. */
    public Worksheet SetSharedFormula(int masterRow, int masterCol, string formula, string rangeRef)
    {
        var si = _nextSharedIdx++;
        var master = GetCell(masterRow, masterCol);
        master.Formula = formula;
        master._sharedRef = rangeRef;
        master._sharedIdx = si;
        // Set dependent cells
        var parts2 = Helpers.ParseRange(rangeRef);
        var startRow = parts2.StartRow;
        var startCol = parts2.StartCol;
        var endRow = parts2.EndRow;
        var endCol = parts2.EndCol;
        for (int r = startRow; r <= endRow; r++)
        {
            for (int c = startCol; c <= endCol; c++)
            {
                if (r == masterRow && c == masterCol)
                    continue;
                var dep = GetCell(r, c);
                dep._sharedIdx = si;
            }
        }

        return this;
    }

    public Worksheet SetStyle(int row, int col, CellStyle style)
    {
        GetCell(row, col).Style = style;
        return this;
    }

    /* Write a 2D array starting at (startRow, startCol) */
    public Worksheet WriteArray(int startRow, int startCol, List<List<CellValue>> data)
    {
        for (int r = 0; r < data.Count; r++)
        {
            for (int c = 0; c < data.At(r).Count; c++)
            {
                SetValue(startRow + r, startCol + c, data.At(r).At(c));
            }
        }

        return this;
    }

    /* Write a column of values */
    public Worksheet WriteColumn(int startRow, int col, List<CellValue> values)
    {
        values.ForEach((v, i) => SetValue(startRow + i, col, v));
        return this;
    }

    /* Write a row of values */
    public Worksheet WriteRow(int row, int startCol, List<CellValue> values)
    {
        values.ForEach((v, i) => SetValue(row, startCol + i, v));
        return this;
    }

    // ─── Columns & Rows ──────────────────────────────────────────────────────────
    public Worksheet SetColumn(int col, ColumnDef def)
    {
        ColDefs[col] = def;
        return this;
    }

    public Worksheet SetColumnWidth(int col, double width)
    {
        var d = ColDefs.GetValueOrDefault(col) ?? new ColumnDef();
        ColDefs[col] = d with
        {
            Width = width,
            CustomWidth = true
        };
        return this;
    }

    public Worksheet SetRow(int row, RowDef def)
    {
        RowDefs[row] = def;
        return this;
    }

    public Worksheet SetRowHeight(int row, double height)
    {
        var d = RowDefs.GetValueOrDefault(row) ?? new RowDef();
        RowDefs[row] = d with
        {
            Height = height
        };
        return this;
    }

    // ─── Merges ──────────────────────────────────────────────────────────────────
    public Worksheet Merge(int startRow, int startCol, int endRow, int endCol)
    {
        Merges.Add(new MergeRange { StartRow = startRow, StartCol = startCol, EndRow = endRow, EndCol = endCol });
        return this;
    }

    public Worksheet MergeByRef(string @ref)
    {
        var parts3 = @ref.SplitParts(":");
        var s = parts3.At(0);
        var e = parts3.At(1);
        var sc = Helpers.CellRefToIndices(s);
        var ec = Helpers.CellRefToIndices(e);
        return Merge(sc.Row, sc.Col, ec.Row, ec.Col);
    }

    public List<MergeRange> GetMerges()
    {
        return Merges;
    }

    // ─── Images ──────────────────────────────────────────────────────────────────
    public Worksheet AddImage(Image img)
    {
        Images.Add(img);
        return this;
    }

    public List<Image> GetImages()
    {
        return Images;
    }

    // ─── Cell Images (In-Cell Pictures) ───────────────────────────────────────
    public Worksheet AddCellImage(CellImage img)
    {
        CellImages.Add(img);
        return this;
    }

    public List<CellImage> GetCellImages()
    {
        return CellImages;
    }

    /*
   * Map of cell ref → vm index (1-based) for cell images.
   * Set externally by Workbook during build to inject vm attributes into cell XML.
   */
    internal Dictionary<string, int> CellImageVm { get; set; } = new Dictionary<string, int>();

    /* Return all cells that have a comment, keyed by "col,row" */
    public List<CellComment> GetComments()
    {
        List<CellComment> @out = new List<CellComment>();
        foreach (var item4 in Cells)
        {
            var (r, rowMap) = item4;
            foreach (var item6 in rowMap)
            {
                var (c, cell) = item6;
                if (cell.Comment != null)
                {
                    @out.Add(new CellComment { Row = r, Col = c, Comment = cell.Comment });
                }
            }
        }

        return @out;
    }

    // ─── Charts ──────────────────────────────────────────────────────────────────
    public Worksheet AddChart(Chart chart)
    {
        Charts.Add(chart);
        return this;
    }

    public List<Chart> GetCharts()
    {
        return Charts;
    }

    // ─── Conditional Formatting ──────────────────────────────────────────────────
    public Worksheet AddConditionalFormat(ConditionalFormat cf)
    {
        ConditionalFormats.Add(cf);
        return this;
    }

    public List<ConditionalFormat> GetConditionalFormats()
    {
        return ConditionalFormats;
    }

    public Dictionary<string, DataValidation> GetDataValidations()
    {
        return DataValidations;
    }

    // ─── Tables ──────────────────────────────────────────────────────────────────
    public Worksheet AddTable(Table table)
    {
        Tables.Add(table);
        if (table.TotalsRow == true && (table.Columns?.Count ?? 0) != 0)
        {
            var parts8 = Helpers.ParseRange(table.Ref);
            var startRow = parts8.StartRow;
            var startCol = parts8.StartCol;
            var endRow = parts8.EndRow;
            var dataStart = startRow + 1;
            var dataEnd = endRow - 1;
            table.Columns.ForEach((col, i) =>
            {
                var colIdx = startCol + i;
                if (!string.IsNullOrEmpty(col.TotalsRowLabel))
                {
                    SetValue(endRow, colIdx, col.TotalsRowLabel);
                }
                else if ((!string.IsNullOrEmpty(col.TotalsRowFunction)) && col.TotalsRowFunction != "none")
                {
                    var fn = SUBTOTAL_FN.GetOptional(col.TotalsRowFunction);
                    if (fn != null)
                    {
                        var letter = Helpers.ColIndexToLetter(colIdx);
                        SetFormula(endRow, colIdx, $"SUBTOTAL({Str(fn)},{Str(letter)}{Str(dataStart)}:{Str(letter)}{Str(dataEnd)})");
                    }
                }
            });
        }

        return this;
    }

    public List<Table> GetTables()
    {
        return Tables;
    }

    // ─── Pivot Tables ────────────────────────────────────────────────────────────
    public Worksheet AddPivotTable(PivotTable pt)
    {
        PivotTables.Add(pt);
        return this;
    }

    public List<PivotTable> GetPivotTables()
    {
        return PivotTables;
    }

    /* Read all cell values from a range as a 2-D array (row-major). */
    public List<List<CellValue>> ReadRange(string @ref)
    {
        var parts9 = Helpers.ParseRange(@ref);
        var startRow = parts9.StartRow;
        var startCol = parts9.StartCol;
        var endRow = parts9.EndRow;
        var endCol = parts9.EndCol;
        List<List<CellValue>> result = [];
        for (int r = startRow; r <= endRow; r++)
        {
            List<CellValue> row = [];
            var rowMap = Cells.GetValueOrDefault(r);
            for (int c = startCol; c <= endCol; c++)
            {
                var cell = rowMap?.GetValueOrDefault(c);
                row.Add(cell?.Value ?? null);
            }

            result.Add(row);
        }

        return result;
    }

    /* Iterate all populated cells. */
    public List<CellEntry> ReadAllCells()
    {
        List<CellEntry> @out = new List<CellEntry>();
        foreach (var item10 in Cells)
        {
            var (r, rowMap) = item10;
            foreach (var item12 in rowMap)
            {
                var (c, cell) = item12;
                @out.Add(new CellEntry { Row = r, Col = c, Cell = cell });
            }
        }

        return @out;
    }

    /* Get the used range dimensions. */
    public CellRange GetUsedRange()
    {
        var minR = int.MaxValue;
        var maxR = 0;
        var minC = int.MaxValue;
        var maxC = 0;
        foreach (var item14 in Cells)
        {
            var (r, rowMap) = item14;
            foreach (var item16 in rowMap)
            {
                var c = item16.Key;
                if (r < minR)
                    minR = r;
                if (r > maxR)
                    maxR = r;
                if (c < minC)
                    minC = c;
                if (c > maxC)
                    maxC = c;
            }
        }

        return maxR == 0 ? null : new CellRange
        {
            StartRow = minR,
            StartCol = minC,
            EndRow = maxR,
            EndCol = maxC
        };
    }

    /* Get column definition */
    public ColumnDef GetColumn(int col)
    {
        return ColDefs.GetValueOrDefault(col);
    }

    /* Get row definition */
    public RowDef GetRow(int row)
    {
        return RowDefs.GetValueOrDefault(row);
    }

    // ─── Insert/Delete Rows & Columns ──────────────────────────────────────────
    /* Insert `count` empty rows at the given row index (1-based). Existing rows shift down. */
    public Worksheet InsertRows(int atRow, int count)
    {
        // Shift cell data
        var rows = Cells.Keys.Where((r) => r >= atRow).ToList().Sorted((a, b) => b - a);
        foreach (var r in rows)
        {
            var rowMap = Cells.GetValueOrDefault(r);
            Cells.Remove(r);
            Cells[r + count] = rowMap;
        }

        // Shift row defs
        var rdKeys = RowDefs.Keys.Where((r) => r >= atRow).ToList().Sorted((a, b) => b - a);
        foreach (var r in rdKeys)
        {
            var d = RowDefs.GetValueOrDefault(r);
            RowDefs.Remove(r);
            RowDefs[r + count] = d;
        }

        // Shift merges
        foreach (var m in Merges)
        {
            if (m.StartRow >= atRow)
                m.StartRow += count;
            if (m.EndRow >= atRow)
                m.EndRow += count;
        }

        return this;
    }

    /* Delete `count` rows starting at the given row index (1-based). Rows below shift up. */
    public Worksheet DeleteRows(int atRow, int count)
    {
        for (int r = atRow; r < atRow + count; r++)
        {
            Cells.Remove(r);
            RowDefs.Remove(r);
        }

        var rows = Cells.Keys.Where((r) => r >= atRow + count).ToList().Sorted((a, b) => a - b);
        foreach (var r in rows)
        {
            var rowMap = Cells.GetValueOrDefault(r);
            Cells.Remove(r);
            Cells[r - count] = rowMap;
        }

        var rdKeys = RowDefs.Keys.Where((r) => r >= atRow + count).ToList().Sorted((a, b) => a - b);
        foreach (var r in rdKeys)
        {
            var d = RowDefs.GetValueOrDefault(r);
            RowDefs.Remove(r);
            RowDefs[r - count] = d;
        }

        // Adjust merges
        Merges = Merges.Where((m) => !(m.StartRow >= atRow && m.EndRow < atRow + count)).ToList();
        foreach (var m in Merges)
        {
            if (m.StartRow >= atRow + count)
                m.StartRow -= count;
            if (m.EndRow >= atRow + count)
                m.EndRow -= count;
        }

        return this;
    }

    /* Insert `count` empty columns at the given column index (1-based). Existing columns shift right. */
    public Worksheet InsertColumns(int atCol, int count)
    {
        foreach (var item18 in Cells)
        {
            var (_, rowMap) = item18;
            var cols = rowMap.Keys.Where((c) => c >= atCol).ToList().Sorted((a, b) => b - a);
            foreach (var c in cols)
            {
                var cell = rowMap.GetValueOrDefault(c);
                rowMap.Remove(c);
                rowMap[c + count] = cell;
            }
        }

        var cdKeys = ColDefs.Keys.Where((c) => c >= atCol).ToList().Sorted((a, b) => b - a);
        foreach (var c in cdKeys)
        {
            var d = ColDefs.GetValueOrDefault(c);
            ColDefs.Remove(c);
            ColDefs[c + count] = d;
        }

        foreach (var m in Merges)
        {
            if (m.StartCol >= atCol)
                m.StartCol += count;
            if (m.EndCol >= atCol)
                m.EndCol += count;
        }

        return this;
    }

    // ─── Copy/Move Ranges ────────────────────────────────────────────────────────
    /* Copy cells from a source range to a target position. */
    public Worksheet CopyRange(string srcRef, int targetRow, int targetCol)
    {
        var parts20 = Helpers.ParseRange(srcRef);
        var startRow = parts20.StartRow;
        var startCol = parts20.StartCol;
        var endRow = parts20.EndRow;
        var endCol = parts20.EndCol;
        for (int r = startRow; r <= endRow; r++)
        {
            for (int c = startCol; c <= endCol; c++)
            {
                var src = GetCell(r, c);
                var dr = targetRow + (r - startRow);
                var dc = targetCol + (c - startCol);
                if (src.Value != null)
                    SetValue(dr, dc, src.Value);
                if (!string.IsNullOrEmpty(src.Formula))
                    SetFormula(dr, dc, src.Formula);
                if (src.Style != null)
                    SetStyle(dr, dc, src.Style with { });
            }
        }

        return this;
    }

    /* Move cells from a source range to a target position (clears source). */
    public Worksheet MoveRange(string srcRef, int targetRow, int targetCol)
    {
        var parts21 = Helpers.ParseRange(srcRef);
        var startRow = parts21.StartRow;
        var startCol = parts21.StartCol;
        var endRow = parts21.EndRow;
        var endCol = parts21.EndCol;
        // Copy first
        CopyRange(srcRef, targetRow, targetCol);
        // Clear source (only cells not overlapping with target)
        var tEndRow = targetRow + (endRow - startRow);
        var tEndCol = targetCol + (endCol - startCol);
        for (int r = startRow; r <= endRow; r++)
        {
            for (int c = startCol; c <= endCol; c++)
            {
                var dr = targetRow + (r - startRow);
                var dc = targetCol + (c - startCol);
                if (dr == r && dc == c)
                    continue;
                var rowMap = Cells.GetValueOrDefault(r);
                if (rowMap != null)
                    rowMap.Remove(c);
            }
        }

        return this;
    }

    // ─── Sort Ranges ─────────────────────────────────────────────────────────────
    /* Sort a range of cells by a column. `sortCol` is 1-based. */
    public Worksheet SortRange(string @ref, int sortCol, string order = "asc")
    {
        var parts22 = Helpers.ParseRange(@ref);
        var startRow = parts22.StartRow;
        var startCol = parts22.StartCol;
        var endRow = parts22.EndRow;
        var endCol = parts22.EndCol;
        // Collect rows as arrays of cells
        List<RowInfo> rows = [];
        for (int r = startRow; r <= endRow; r++)
        {
            var rowMap = Cells.GetValueOrDefault(r);
            var subset = new Dictionary<int, Cell>();
            for (int c = startCol; c <= endCol; c++)
            {
                var cell = rowMap?.GetValueOrDefault(c);
                if (cell != null)
                    subset[c] = cell with
                    {
                    };
            }

            rows.Add(new RowInfo { RowIdx = r, Cells = subset });
        }

        // Sort by sortCol value
        rows.Sorted((a, b) =>
        {
            var va = a.Cells.GetValueOrDefault(sortCol)?.Value;
            var vb = b.Cells.GetValueOrDefault(sortCol)?.Value;
            var na = va is CellValue.Number or CellValue.Text ? va : "";
            var nb = vb is CellValue.Number or CellValue.Text ? vb : "";
            double cmp = na is CellValue.Number(var numberA) && nb is CellValue.Number(var numberB)
                ? numberA - numberB
                : string.CompareOrdinal(Str(na), Str(nb));
            return order == "desc" ? -cmp : cmp;
        });
        // Write sorted rows back
        for (int i = 0; i < rows.Count; i++)
        {
            var r = startRow + i;
            for (int c = startCol; c <= endCol; c++)
            {
                var cell = rows.At(i).Cells.GetValueOrDefault(c);
                var rowMap = Cells.GetValueOrDefault(r) ?? new Dictionary<int, Cell>();
                if (!Cells.ContainsKey(r))
                    Cells[r] = rowMap;
                if (cell != null)
                    rowMap[c] = cell;
                else
                    rowMap.Remove(c);
            }
        }

        return this;
    }

    // ─── Fill Operations ──────────────────────────────────────────────────────────
    /* Fill a column with a numeric sequence. */
    public Worksheet FillNumber(int startRow, int col, int count, int startValue = 0, double step = 1)
    {
        for (int i = 0; i < count; i++)
        {
            SetValue(startRow + i, col, startValue + i * step);
        }

        return this;
    }

    /* Fill a column with dates. */
    public Worksheet FillDate(int startRow, int col, int count, DateTime startDate, string unit = "day", double step = 1)
    {
        for (int i = 0; i < count; i++)
        {
            var d = MakeDate(startDate);
            switch (unit)
            {
                case "day":
                    {
                        d = d.AddDays(i * step);
                        break;
                    }

                case "week":
                    {
                        d = d.AddDays(i * step * 7);
                        break;
                    }

                case "month":
                    {
                        d = d.AddMonths((int)(i * step));
                        break;
                    }

                case "year":
                    {
                        d = d.AddYears((int)(i * step));
                        break;
                    }
            }

            SetValue(startRow + i, col, d);
        }

        return this;
    }

    /* Fill a column by cycling through a list of values. */
    public Worksheet FillList(int startRow, int col, List<CellValue> list, int count)
    {
        for (int i = 0; i < count; i++)
        {
            SetValue(startRow + i, col, list.At(i % list.Count));
        }

        return this;
    }

    // ─── AutoFit Columns ─────────────────────────────────────────────────────────
    /* Approximate autofit based on character count (no font metrics, assumes ~1.2 chars/unit). */
    public Worksheet AutoFitColumns(double minWidth = 8, double maxWidth = 60)
    {
        var range = GetUsedRange();
        if (range == null)
            return this;
        for (int c = range.StartCol; c <= range.EndCol; c++)
        {
            var maxLen = 0;
            for (int r = range.StartRow; r <= range.EndRow; r++)
            {
                var cell = Cells.GetValueOrDefault(r)?.GetValueOrDefault(c);
                if (cell?.Value != null)
                {
                    var s = Str(cell.Value);
                    if (s.Length > maxLen)
                        maxLen = s.Length;
                }

                if (cell?.RichText != null)
                {
                    var s = cell.RichText.Select((r) => r.Text).JoinText("");
                    if (s.Length > maxLen)
                        maxLen = s.Length;
                }
            }

            if (maxLen > 0)
            {
                var w = Math.Max(minWidth, Math.Min(maxWidth, maxLen * 1.2 + 2));
                SetColumn(c, (ColDefs.GetValueOrDefault(c) ?? new ColumnDef { }) with { Width = w, CustomWidth = true });
            }
        }

        return this;
    }

    // ─── Row Duplicate / Splice ───────────────────────────────────────────────────
    /* Duplicate a row and insert the copy at targetRow. */
    public Worksheet DuplicateRow(int sourceRow, int targetRow)
    {
        InsertRows(targetRow, 1);
        var srcMap = Cells.GetValueOrDefault(sourceRow >= targetRow ? sourceRow + 1 : sourceRow);
        if (srcMap != null)
        {
            var newMap = new Dictionary<int, Cell>();
            foreach (var item23 in srcMap)
            {
                var (c, cell) = item23;
                newMap[c] = cell with
                {
                    Style = cell.Style != null ? cell.Style with
                    {
                    }

                    : null
                };
            }

            Cells[targetRow] = newMap;
        }

        // Copy row def
        var srcDef = RowDefs.GetValueOrDefault(sourceRow >= targetRow ? sourceRow + 1 : sourceRow);
        if (srcDef != null)
            RowDefs[targetRow] = srcDef with
            {
            };
        return this;
    }

    /* Splice rows: delete `deleteCount` rows at `startRow`, then insert `newRows` data. */
    public Worksheet SpliceRows(int startRow, int deleteCount, List<List<CellValue>> newRows = null)
    {
        if (deleteCount > 0)
            DeleteRows(startRow, deleteCount);
        if (newRows != null && newRows.Count > 0)
        {
            InsertRows(startRow, newRows.Count);
            for (int i = 0; i < newRows.Count; i++)
            {
                WriteRow(startRow + i, 1, newRows.At(i));
            }
        }

        return this;
    }

    // ─── Advanced Auto Filters ────────────────────────────────────────────────────
    /* Set autoFilter with optional column filter criteria. */
    public Worksheet SetAutoFilter(string @ref, AutoFilterOptions opts = null)
    {
        AutoFilter = new AutoFilter
        {
            Ref = @ref
        };
        if (opts?.Columns != null)
        {
            FilterColumns = opts.Columns;
        }

        return this;
    }

    /* Internal: advanced filter column definitions */
    internal List<FilterColumn> FilterColumns { get; set; }

    // ─── Sparklines ──────────────────────────────────────────────────────────────
    public Worksheet AddSparkline(Sparkline s)
    {
        Sparklines.Add(s);
        return this;
    }

    public List<Sparkline> GetSparklines()
    {
        return Sparklines;
    }

    // ─── Data Validation ─────────────────────────────────────────────────────────
    public Worksheet AddDataValidation(string sqref, DataValidation dv)
    {
        DataValidations[sqref] = dv;
        return this;
    }

    // ─── Page Breaks ────────────────────────────────────────────────────────────
    public Worksheet AddRowBreak(int row, bool manual = true)
    {
        RowBreaks.Add(new PageBreak { Id = row, Manual = manual });
        return this;
    }

    public Worksheet AddColBreak(int col, bool manual = true)
    {
        ColBreaks.Add(new PageBreak { Id = col, Manual = manual });
        return this;
    }

    public List<PageBreak> GetRowBreaks()
    {
        return RowBreaks;
    }

    public List<PageBreak> GetColBreaks()
    {
        return ColBreaks;
    }

    // ─── Form Controls ─────────────────────────────────────────────────────────
    public Worksheet AddFormControl(FormControl ctrl)
    {
        // Resolve 'to' from width/height if omitted (approx 64px/col, 20px/row)
        if (ctrl.To == null && (IsNonzero(ctrl.Width) || IsNonzero(ctrl.Height)))
        {
            var COL_PX = 64;
            var ROW_PX = 20;
            var w = ctrl.Width ?? 100;
            var h = ctrl.Height ?? 30;
            var endColFrac = ctrl.From.Col + w / (double)COL_PX;
            var endRowFrac = ctrl.From.Row + h / (double)ROW_PX;
            ctrl = ctrl with
            {
                To = new FormControlAnchor
                {
                    Col = (int)Math.Floor((double)endColFrac),
                    Row = (int)Math.Floor((double)endRowFrac),
                    ColOff = Round(endColFrac % 1 * COL_PX),
                    RowOff = Round(endRowFrac % 1 * ROW_PX)
                }
            };
        }

        FormControls.Add(ctrl);
        return this;
    }

    public List<FormControl> GetFormControls()
    {
        return FormControls;
    }

    // ─── Shapes ──────────────────────────────────────────────────────────────────
    public Worksheet AddShape(Shape shape)
    {
        Shapes.Add(shape);
        return this;
    }

    public List<Shape> GetShapes()
    {
        return Shapes;
    }

    // ─── OLE Objects ─────────────────────────────────────────────────────────────
    public Worksheet AddOleObject(OleObject obj)
    {
        OleObjects.Add(obj);
        return this;
    }

    public List<OleObject> GetOleObjects()
    {
        return OleObjects;
    }

    // ─── WordArt ─────────────────────────────────────────────────────────────────
    public Worksheet AddWordArt(WordArt wa)
    {
        WordArt.Add(wa);
        return this;
    }

    public List<WordArt> GetWordArt()
    {
        return WordArt;
    }

    // ─── Query Tables ────────────────────────────────────────────────────────────
    public Worksheet AddQueryTable(QueryTable qt)
    {
        QueryTables.Add(qt);
        return this;
    }

    public List<QueryTable> GetQueryTables()
    {
        return QueryTables;
    }

    // ─── Table Slicers ───────────────────────────────────────────────────────────
    public Worksheet AddTableSlicer(TableSlicer slicer)
    {
        TableSlicers.Add(slicer);
        return this;
    }

    public List<TableSlicer> GetTableSlicers()
    {
        return TableSlicers;
    }

    // ─── Math Equations ──────────────────────────────────────────────────────────
    public Worksheet AddMathEquation(MathEquation eq)
    {
        MathEquations.Add(eq);
        return this;
    }

    public List<MathEquation> GetMathEquations()
    {
        return MathEquations;
    }

    // ─── Print Area ──────────────────────────────────────────────────────────────
    /* Print area reference, e.g. "A1:D10" or "$A$1:$D$10".
   *  Converted to a _xlnm.Print_Area defined name at build time. */
    public string PrintArea { get; set; }

    // ─── Ignore Error Rules ──────────────────────────────────────────────────────
    private List<IgnoreErrorInfo> IgnoreErrors = [];
    /* Add an ignoredError rule to suppress green triangles for the given range. */
    public Worksheet AddIgnoredError(string sqref, IgnoreErrorInfo opts)
    {
        IgnoreErrors.Add(opts with { Sqref = sqref });
        return this;
    }

    public List<IgnoreErrorInfo> GetIgnoredErrors()
    {
        return IgnoreErrors;
    }

    // ─── Preserved XML (round-trip) ─────────────────────────────────────────────
    public Worksheet AddPreservedXml(string xml)
    {
        PreservedXml.Add(xml);
        return this;
    }

    // ─── Freeze / Split ──────────────────────────────────────────────────────────
    public Worksheet Freeze(int? row = null, int? col = null)
    {
        FreezePane = new FreezePane
        {
            Row = row,
            Col = col
        };
        return this;
    }

    // ─── XML Generation ──────────────────────────────────────────────────────────
    public string ToXml(StyleRegistry styles, SharedStrings shared)
    {
        // <sheetPr> — fitToPage lives here per OOXML spec §18.3.1.82
        var fitToPage = PageSetup?.FitToPage;
        var tabColor = Options?.TabColor;
        string sheetPrXml = fitToPage == true || (!string.IsNullOrEmpty(tabColor)) ? $"<sheetPr>{Str(!string.IsNullOrEmpty(tabColor) ? $"<tabColor rgb=\"{Str(tabColor)}\"/>" : "")}{Str(fitToPage == true ? "<pageSetUpPr fitToPage=\"1\"/>" : "")}</sheetPr>" : "";
        var sheetViewXml = SheetViewXml();
        var colsXml = ColsXml(styles);
        var sheetDataXml = SheetDataXml(styles, shared);
        var mergesXml = MergesXml();
        var cfXml = ConditionalFormatXml(styles);
        var dvXml = DataValidationsXml();
        // Skip worksheet-level autoFilter if a table covers the same range (table has its own)
        string autoFilterXml = AutoFilter != null && !Tables.Any((t) => t.Ref == AutoFilter.Ref) ? AutoFilterXml() : "";
        string tablePartsXml = Tables.Count != 0 ? $"<tableParts count=\"{Str(Tables.Count)}\">{TableRIds.Select((rId) => $"<tablePart r:id=\"{Str(rId)}\"/>").JoinText("")}</tableParts>" : "";
        string drawingXml = !string.IsNullOrEmpty(DrawingRId) ? $"<drawing r:id=\"{Str(DrawingRId)}\"/>" : "";
        string legacyDrawingXml = !string.IsNullOrEmpty(LegacyDrawingRId) ? $"<legacyDrawing r:id=\"{Str(LegacyDrawingRId)}\"/>" : "";
        var controlsXml = FormControlsXml();
        var oleObjectsXml = OleObjectsXml();
        var sparklineXml = SparklineXml();
        var customIconExtXml = CustomIconExtXml();
        string slicerExtXml = !string.IsNullOrEmpty(SlicerRId) ? $"<ext uri=\"{{A8765BA9-456A-4dab-B4F3-ACF838C121DE}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:slicerList><x14:slicer r:id=\"{Str(SlicerRId)}\"/></x14:slicerList></ext>" : "";
        var extensions = sparklineXml + customIconExtXml + slicerExtXml;
        var ignoredErrorsXml = IgnoredErrorsXml();
        var protectionXml = ProtectionXml();
        var pageSetupXml = PageSetupXml();
        var pageMarginsXml = PageMarginsXml();
        var headerFooterXml = HeaderFooterXml();
        var printOptionsXml = PrintOptionsXml();
        var rowBreaksXml = PageBreaksXml("rowBreaks", RowBreaks, 16383);
        var colBreaksXml = PageBreaksXml("colBreaks", ColBreaks, 1048575);
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"\n  xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"\n  xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\"\n  xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"\n  xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">\n{Str(sheetPrXml)}\n{Str(sheetViewXml)}\n{Str(colsXml)}\n{Str(sheetDataXml)}\n{Str(protectionXml)}\n{Str(autoFilterXml)}\n{Str(mergesXml)}\n{Str(cfXml)}\n{Str(dvXml)}\n{Str(printOptionsXml)}\n{Str(pageMarginsXml)}\n{Str(pageSetupXml)}\n{Str(headerFooterXml)}\n{Str(rowBreaksXml)}\n{Str(colBreaksXml)}\n{Str(ignoredErrorsXml)}\n{Str(drawingXml)}\n{Str(legacyDrawingXml)}\n{Str(oleObjectsXml)}\n{Str(controlsXml)}\n{Str(tablePartsXml)}\n{PreservedXml.JoinText("\n")}\n{Str(!string.IsNullOrEmpty(extensions) ? $"<extLst>{Str(extensions)}</extLst>" : "")}\n</worksheet>";
    }

    /* Generate XML for a chart sheet (dedicated sheet = entire chart). */
    public string ToChartSheetXml()
    {
        var pageMarginsXml = PageMarginsXml();
        var pageSetupXml = PageSetupXml();
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n<sheetPr/>\n<sheetViews><sheetView zoomScale=\"99\" workbookViewId=\"0\" zoomToFit=\"1\"/></sheetViews>\n{Str(!string.IsNullOrEmpty(pageMarginsXml) ? pageMarginsXml : "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.78740157499999996\" bottom=\"0.78740157499999996\" header=\"0.3\" footer=\"0.3\"/>")}\n{Str(pageSetupXml)}\n<drawing r:id=\"{Str(DrawingRId)}\"/>\n</chartsheet>";
    }

    /* Generate XML for a dialog sheet (Excel 5 dialog). */
    public string ToDialogSheetXml(StyleRegistry _styles, SharedStrings _shared)
    {
        var pageMarginsXml = PageMarginsXml();
        string legacyDrawingXml = !string.IsNullOrEmpty(LegacyDrawingRId) ? $"<legacyDrawing r:id=\"{Str(LegacyDrawingRId)}\"/>" : "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<dialogsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n<sheetViews><sheetView showRowColHeaders=\"0\" showZeros=\"0\" showOutlineSymbols=\"0\" workbookViewId=\"0\"/></sheetViews>\n<sheetFormatPr baseColWidth=\"10\" defaultColWidth=\"1\" defaultRowHeight=\"5.65\" customHeight=\"1\"/>\n<sheetProtection sheet=\"1\"/>\n{Str(!string.IsNullOrEmpty(pageMarginsXml) ? pageMarginsXml : "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.78740157499999996\" bottom=\"0.78740157499999996\" header=\"0.3\" footer=\"0.3\"/>")}\n{Str(legacyDrawingXml)}\n</dialogsheet>";
    }

    private string SheetViewXml()
    {
        var v = View ?? new SheetView();
        List<string> attrs = new List<string>
        {
            "workbookViewId=\"0\"",
            v.ShowGridLines == false ? "showGridLines=\"0\"" : "",
            v.ShowRowColHeaders == false ? "showRowColHeaders=\"0\"" : "",
            v.ZoomScale != null ? $"zoomScale=\"{Str(v.ZoomScale)}\"" : "",
            v.RightToLeft == true ? "rightToLeft=\"1\"" : "",
            v.TabSelected == true ? "tabSelected=\"1\"" : "",
            !string.IsNullOrEmpty(v.View) ? $"view=\"{Str(v.View)}\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).ToList();
        var paneXml = "";
        if (FreezePane != null)
        {
            var parts25 = FreezePane;
            var row = parts25.Row ?? 0;
            var col = parts25.Col ?? 0;
            string topLeft = row != 0 && col != 0 ? Helpers.IndicesToCellRef(row + 1, col + 1) : (row != 0 ? Helpers.IndicesToCellRef(row + 1, 1) : Helpers.IndicesToCellRef(1, col + 1));
            string activePane = row != 0 && col != 0 ? "bottomRight" : (row != 0 ? "bottomLeft" : "topRight");
            paneXml = $"<pane xSplit=\"{Str(col)}\" ySplit=\"{Str(row)}\" topLeftCell=\"{Str(topLeft)}\" activePane=\"{Str(activePane)}\" state=\"frozen\"/>\n<selection pane=\"{Str(activePane)}\" activeCell=\"{Str(topLeft)}\" sqref=\"{Str(topLeft)}\"/>";
        }

        return $"<sheetViews><sheetView {attrs.JoinText(" ")}>{Str(paneXml)}</sheetView></sheetViews>";
    }

    private string ColsXml(StyleRegistry styles)
    {
        if (ColDefs.Count == 0)
            return "";
        var sorted = ColDefs.ToList().Sorted((a, b) => a.Key - b.Key);
        var items = sorted.Select((item26) =>
        {
            var (idx, def) = item26;
            {
                int styleIdx = def.Style != null ? styles.Register(def.Style) : 0;
                return $"<col min=\"{Str(idx)}\" max=\"{Str(idx)}\"" + (IsNonzero(def.Width) ? $" width=\"{Str(def.Width)}\" customWidth=\"1\"" : "") + Str(def.Hidden == true ? " hidden=\"1\"" : "") + Str(def.BestFit == true ? " bestFit=\"1\"" : "") + ((def.OutlineLevel ?? 0) != 0 ? $" outlineLevel=\"{Str(def.OutlineLevel)}\"" : "") + Str(def.Collapsed == true ? " collapsed=\"1\"" : "") + (styleIdx != 0 ? $" style=\"{Str(styleIdx)}\"" : "") + "/>";
            }
        }).ToList();
        return $"<cols>{items.JoinText("")}</cols>";
    }

    private string SheetDataXml(StyleRegistry styles, SharedStrings shared)
    {
        var sortedRows = Cells.ToList().Sorted((a, b) => a.Key - b.Key);
        List<string> @out = new List<string>
        {
            "<sheetData>"
        };
        for (int ri = 0; ri < sortedRows.Count; ri++)
        {
            var (rowIdx, colMap) = sortedRows.At(ri);
            var rowDef = RowDefs.GetValueOrDefault(rowIdx);
            int rowStyleIdx = rowDef?.Style != null ? styles.Register(rowDef.Style) : 0;
            var attrs = $"r=\"{Str(rowIdx)}\"";
            if (IsNonzero(rowDef?.Height))
                attrs += $" ht=\"{Str(rowDef.Height)}\" customHeight=\"1\"";
            if (rowDef?.Hidden == true)
                attrs += " hidden=\"1\"";
            if ((rowDef?.OutlineLevel ?? 0) != 0)
                attrs += $" outlineLevel=\"{Str(rowDef.OutlineLevel)}\"";
            if (rowDef?.Collapsed == true)
                attrs += " collapsed=\"1\"";
            if (rowStyleIdx != 0)
                attrs += $" s=\"{Str(rowStyleIdx)}\" customFormat=\"1\"";
            if (rowDef?.ThickTop == true)
                attrs += " thickTop=\"1\"";
            if (rowDef?.ThickBot == true)
                attrs += " thickBot=\"1\"";
            @out.Add($"<row {Str(attrs)}>");
            var sortedCells = colMap.ToList().Sorted((a, b) => a.Key - b.Key);
            for (int ci = 0; ci < sortedCells.Count; ci++)
            {
                @out.Add(CellXml(rowIdx, sortedCells.At(ci).Key, sortedCells.At(ci).Value, styles, shared));
            }

            @out.Add("</row>");
        }

        @out.Add("</sheetData>");
        return @out.JoinText("");
    }

    private string CellXml(int row, int col, Cell cell, StyleRegistry styles, SharedStrings shared)
    {
        var @ref = $"{Helpers.ColIndexToLetter(col)}{Str(row)}";
        int styleIdx = cell.Style != null ? styles.Register(cell.Style) : 0;
        string sAttr = styleIdx != 0 ? $" s=\"{Str(styleIdx)}\"" : "";
        var vmIdx = CellImageVm.GetOptional(@ref);
        string vmAttr = vmIdx != null ? $" vm=\"{Str(vmIdx)}\"" : "";
        // Array formula (including dynamic)
        if (!string.IsNullOrEmpty(cell.ArrayFormula))
        {
            var fml = $"<f t=\"array\" ref=\"{Str(@ref)}\">{EscapeXmlContent(cell.ArrayFormula)}</f>";
            return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}>{Str(fml)}<v>0</v></c>";
        }

        // Shared formula (master or dependent)
        if (cell._sharedIdx != null)
        {
            var si1 = cell._sharedIdx;
            var sharedRef = cell._sharedRef;
            if ((!string.IsNullOrEmpty(cell.Formula)) && (!string.IsNullOrEmpty(sharedRef)))
            {
                // Master cell
                var fml = $"<f t=\"shared\" ref=\"{Str(sharedRef)}\" si=\"{Str(si1)}\">{EscapeXmlContent(cell.Formula)}</f>";
                return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}>{Str(fml)}</c>";
            }

            // Dependent cell
            return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}><f t=\"shared\" si=\"{Str(si1)}\"/></c>";
        }

        // Formula
        if (!string.IsNullOrEmpty(cell.Formula))
        {
            var fml = $"<f>{EscapeXmlContent(cell.Formula)}</f>";
            return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}>{Str(fml)}</c>";
        }

        // Rich text
        if (cell.RichText != null)
        {
            var si2 = shared.InternRichText(cell.RichText);
            return $"<c r=\"{Str(@ref)}\" t=\"s\"{Str(sAttr)}{Str(vmAttr)}><v>{Str(si2)}</v></c>";
        }

        var v = cell.Value;
        if (v == null)
        {
            // Cell image with no value — emit as error cell (Excel expects t="e" + #VALUE! for cell pictures)
            if (!string.IsNullOrEmpty(vmAttr))
                return $"<c r=\"{Str(@ref)}\"{Str(sAttr)} t=\"e\"{Str(vmAttr)}><v>#VALUE!</v></c>";
            return styleIdx != 0 ? $"<c r=\"{Str(@ref)}\"{Str(sAttr)}/>" : "";
        }

        if (v is CellValue.Error(var error))
        {
            return $"<c r=\"{Str(@ref)}\" t=\"e\"{Str(sAttr)}{Str(vmAttr)}><v>{Helpers.EscapeXml(error.Error)}</v></c>";
        }

        if (v is CellValue.Boolean(var flag))
        {
            return $"<c r=\"{Str(@ref)}\" t=\"b\"{Str(sAttr)}{Str(vmAttr)}><v>{Str(flag ? 1 : 0)}</v></c>";
        }

        if (v is CellValue.Date(var date))
        {
            var serial = Helpers.DateToSerial(date);
            return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}><v>{Str(serial)}</v></c>";
        }

        if (v is CellValue.Number)
        {
            return $"<c r=\"{Str(@ref)}\"{Str(sAttr)}{Str(vmAttr)}><v>{Str(v)}</v></c>";
        }

        var si = shared.Intern(Str(v));
        return $"<c r=\"{Str(@ref)}\" t=\"s\"{Str(sAttr)}{Str(vmAttr)}><v>{Str(si)}</v></c>";
    }

    private string MergesXml()
    {
        if (Merges.Count == 0)
            return "";
        var items = Merges.Select((m) =>
        {
            var start = $"{Helpers.ColIndexToLetter(m.StartCol)}{Str(m.StartRow)}";
            var end = $"{Helpers.ColIndexToLetter(m.EndCol)}{Str(m.EndRow)}";
            return $"<mergeCell ref=\"{Str(start)}:{Str(end)}\"/>";
        }).ToList();
        return $"<mergeCells count=\"{Str(Merges.Count)}\">{items.JoinText("")}</mergeCells>";
    }

    private string ConditionalFormatXml(StyleRegistry styles)
    {
        return ConditionalFormats.Select((cf) =>
        {
            int? dxfId = cf.Style != null ? styles.RegisterDxf(cf.Style) : null;
            var inner = "";
            if (cf.ColorScale?.Type == "colorScale")
            {
                var cs = cf.ColorScale;
                var cfvos = cs.Cfvo.Select((v) => $"<cfvo type=\"{Str(v.Type)}\"{Str(!string.IsNullOrEmpty(v.Val) ? $" val=\"{Str(v.Val)}\"" : "")}/>").JoinText("");
                var colors = cs.Color.Select((c) => ColorEl(c)).JoinText("");
                inner = $"<colorScale>{Str(cfvos)}{Str(colors)}</colorScale>";
            }
            else if (cf.DataBar?.Type == "dataBar")
            {
                var db = cf.DataBar;
                // OOXML requires cfvo min and max, then color element(s)
                var minCfvo = $"<cfvo type=\"{Str(db.MinType ?? "min")}\"{Str(db.MinVal != null ? $" val=\"{Str(db.MinVal)}\"" : "")}/>";
                var maxCfvo = $"<cfvo type=\"{Str(db.MaxType ?? "max")}\"{Str(db.MaxVal != null ? $" val=\"{Str(db.MaxVal)}\"" : "")}/>";
                var color = (db.Color ?? db.MinColor) ?? "FF638EC6";
                inner = $"<dataBar{Str(db.ShowValue == false ? " showValue=\"0\"" : "")}>{Str(minCfvo)}{Str(maxCfvo)}{ColorEl(color)}</dataBar>";
            }
            else if (cf.IconSet?.Type == "iconSet")
            {
                var @is = cf.IconSet;
                var cfvos = @is.Cfvo.Select((v) => $"<cfvo type=\"{Str(v.Type)}\"{Str(!string.IsNullOrEmpty(v.Val) ? $" val=\"{Str(v.Val)}\"" : "")}/>").JoinText("");
                // Custom icon overrides go into extLst, standard iconSet stays in base CF
                inner = $"<iconSet iconSet=\"{Str(@is.IconSet)}\"{Str(@is.ShowValue == false ? " showValue=\"0\"" : "")}{Str(@is.Reverse == true ? " reverse=\"1\"" : "")}>{Str(cfvos)}</iconSet>";
            }

            var ruleAttrs = new List<string>
            {
                $"type=\"{Str(cf.Type)}\"",
                !string.IsNullOrEmpty(cf.Operator) ? $"operator=\"{Str(cf.Operator)}\"" : "",
                dxfId != null ? $"dxfId=\"{Str(dxfId)}\"" : "",
                $"priority=\"{Str(cf.Priority ?? 1)}\"",
                cf.AboveAverage == false ? "aboveAverage=\"0\"" : "",
                cf.Percent == true ? "percent=\"1\"" : "",
                (cf.Rank ?? 0) != 0 ? $"rank=\"{Str(cf.Rank)}\"" : "",
                !string.IsNullOrEmpty(cf.TimePeriod) ? $"timePeriod=\"{Str(cf.TimePeriod)}\"" : "",
                !string.IsNullOrEmpty(cf.Text) ? $"text=\"{Helpers.EscapeXml(cf.Text)}\"" : ""
            }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
            string fml1 = !string.IsNullOrEmpty(cf.Formula) ? $"<formula>{Helpers.EscapeXml(cf.Formula)}</formula>" : "";
            string fml2 = !string.IsNullOrEmpty(cf.Formula2) ? $"<formula>{Helpers.EscapeXml(cf.Formula2)}</formula>" : "";
            return $"<conditionalFormatting sqref=\"{Str(cf.Sqref)}\"><cfRule {Str(ruleAttrs)}>{Str(fml1)}{Str(fml2)}{Str(inner)}</cfRule></conditionalFormatting>";
        }).JoinText("");
    }

    private string DataValidationsXml()
    {
        if (DataValidations.Count == 0)
            return "";
        var items = DataValidations.Select((item29) =>
        {
            var (sqref, dv) = item29;
            {
                string formula1 = dv.Type == "list" && dv.List != null ? $"<formula1>\"{dv.List.JoinText(",")}\"</formula1>" : (!string.IsNullOrEmpty(dv.Formula1) ? $"<formula1>{Helpers.EscapeXml(dv.Formula1)}</formula1>" : "");
                string formula2 = !string.IsNullOrEmpty(dv.Formula2) ? $"<formula2>{Helpers.EscapeXml(dv.Formula2)}</formula2>" : "";
                var attrs = new List<string>
                {
                    $"type=\"{Str(dv.Type)}\"",
                    !string.IsNullOrEmpty(dv.Operator) ? $"operator=\"{Str(dv.Operator)}\"" : "",
                    $"sqref=\"{Str(sqref)}\"",
                    dv.ShowDropDown != false && dv.Type == "list" ? "" : "showDropDown=\"1\"",
                    dv.AllowBlank != false ? "allowBlank=\"1\"" : "",
                    dv.ShowErrorAlert == true ? "showErrorMessage=\"1\"" : "",
                    !string.IsNullOrEmpty(dv.ErrorTitle) ? $"errorTitle=\"{Helpers.EscapeXml(dv.ErrorTitle)}\"" : "",
                    !string.IsNullOrEmpty(dv.Error) ? $"error=\"{Helpers.EscapeXml(dv.Error)}\"" : "",
                    dv.ShowInputMessage == true ? "showInputMessage=\"1\"" : "",
                    !string.IsNullOrEmpty(dv.PromptTitle) ? $"promptTitle=\"{Helpers.EscapeXml(dv.PromptTitle)}\"" : "",
                    !string.IsNullOrEmpty(dv.Prompt) ? $"prompt=\"{Helpers.EscapeXml(dv.Prompt)}\"" : ""
                }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
                return $"<dataValidation {Str(attrs)}>{Str(formula1)}{Str(formula2)}</dataValidation>";
            }
        }).ToList();
        return $"<dataValidations count=\"{Str(DataValidations.Count)}\">{items.JoinText("")}</dataValidations>";
    }

    private string ProtectionXml()
    {
        var p = Protection;
        if (p == null)
            return "";
        var attrs = new List<string>
        {
            p.Sheet == true ? "sheet=\"1\"" : "",
            !string.IsNullOrEmpty(p.Password) ? $"password=\"{HashPassword(p.Password)}\"" : "",
            p.SelectLockedCells == false ? "selectLockedCells=\"0\"" : "",
            p.SelectUnlockedCells == false ? "selectUnlockedCells=\"0\"" : "",
            p.FormatCells == true ? "formatCells=\"0\"" : "",
            p.FormatColumns == true ? "formatColumns=\"0\"" : "",
            p.FormatRows == true ? "formatRows=\"0\"" : "",
            p.InsertColumns == true ? "insertColumns=\"0\"" : "",
            p.InsertRows == true ? "insertRows=\"0\"" : "",
            p.InsertHyperlinks == true ? "insertHyperlinks=\"0\"" : "",
            p.DeleteColumns == true ? "deleteColumns=\"0\"" : "",
            p.DeleteRows == true ? "deleteRows=\"0\"" : "",
            p.Sort == true ? "sort=\"0\"" : "",
            p.AutoFilter == true ? "autoFilter=\"0\"" : "",
            p.PivotTables == true ? "pivotTables=\"0\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return $"<sheetProtection {Str(attrs)}/>";
    }

    private string PageSetupXml()
    {
        var p = PageSetup;
        if (p == null)
            return "";
        var attrs = new List<string>
        {
            (p.PaperSize ?? 0) != 0 ? $"paperSize=\"{Str(p.PaperSize)}\"" : "",
            !string.IsNullOrEmpty(p.Orientation) ? $"orientation=\"{Str(p.Orientation)}\"" : "",
            p.FitToWidth != null ? $"fitToWidth=\"{Str(p.FitToWidth)}\"" : "",
            p.FitToHeight != null ? $"fitToHeight=\"{Str(p.FitToHeight)}\"" : "",
            IsNonzero(p.Scale) ? $"scale=\"{Str(p.Scale)}\"" : "",
            IsNonzero(p.HorizontalDpi) ? $"horizontalDpi=\"{Str(p.HorizontalDpi)}\"" : "",
            IsNonzero(p.VerticalDpi) ? $"verticalDpi=\"{Str(p.VerticalDpi)}\"" : "",
            (p.FirstPageNumber ?? 0) != 0 ? $"firstPageNumber=\"{Str(p.FirstPageNumber)}\" useFirstPageNumber=\"1\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return $"<pageSetup {Str(attrs)}/>";
    }

    private string PageMarginsXml()
    {
        var m = PageMargins;
        var defaults = new MarginDefaults
        {
            Left = 0.7,
            Right = 0.7,
            Top = 0.75,
            Bottom = 0.75,
            Header = 0.3,
            Footer = 0.3
        };
        var d = defaults with
        {
            Top = m?.Top ?? defaults.Top,
            Left = m?.Left ?? defaults.Left,
            Right = m?.Right ?? defaults.Right,
            Bottom = m?.Bottom ?? defaults.Bottom,
            Header = m?.Header ?? defaults.Header,
            Footer = m?.Footer ?? defaults.Footer
        };
        return $"<pageMargins left=\"{Str(d.Left)}\" right=\"{Str(d.Right)}\" top=\"{Str(d.Top)}\" bottom=\"{Str(d.Bottom)}\" header=\"{Str(d.Header)}\" footer=\"{Str(d.Footer)}\"/>";
    }

    private string HeaderFooterXml()
    {
        var hf = HeaderFooter;
        if (hf == null)
            return "";
        var attrs = new List<string>
        {
            hf.DifferentOddEven == true ? "differentOddEven=\"1\"" : "",
            hf.DifferentFirst == true ? "differentFirst=\"1\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        string oh = !string.IsNullOrEmpty(hf.OddHeader) ? $"<oddHeader>{Helpers.EscapeXml(hf.OddHeader)}</oddHeader>" : "";
        string of_ = !string.IsNullOrEmpty(hf.OddFooter) ? $"<oddFooter>{Helpers.EscapeXml(hf.OddFooter)}</oddFooter>" : "";
        string eh = !string.IsNullOrEmpty(hf.EvenHeader) ? $"<evenHeader>{Helpers.EscapeXml(hf.EvenHeader)}</evenHeader>" : "";
        string ef = !string.IsNullOrEmpty(hf.EvenFooter) ? $"<evenFooter>{Helpers.EscapeXml(hf.EvenFooter)}</evenFooter>" : "";
        string fh = !string.IsNullOrEmpty(hf.FirstHeader) ? $"<firstHeader>{Helpers.EscapeXml(hf.FirstHeader)}</firstHeader>" : "";
        string ff = !string.IsNullOrEmpty(hf.FirstFooter) ? $"<firstFooter>{Helpers.EscapeXml(hf.FirstFooter)}</firstFooter>" : "";
        return $"<headerFooter{Str(!string.IsNullOrEmpty(attrs) ? " " + attrs : "")}>{Str(oh)}{Str(of_)}{Str(eh)}{Str(ef)}{Str(fh)}{Str(ff)}</headerFooter>";
    }

    private string PrintOptionsXml()
    {
        var p = PrintOptions;
        if (p == null)
            return "";
        var attrs = new List<string>
        {
            p.GridLines == true ? "gridLines=\"1\"" : "",
            p.GridLinesSet == true ? "gridLinesSet=\"1\"" : "",
            p.Headings == true ? "headings=\"1\"" : "",
            p.CenterHorizontal == true ? "horizontalCentered=\"1\"" : "",
            p.CenterVertical == true ? "verticalCentered=\"1\"" : ""
        }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
        return !string.IsNullOrEmpty(attrs) ? $"<printOptions {Str(attrs)}/>" : "";
    }

    private string PageBreaksXml(string tag, List<PageBreak> breaks, double maxVal)
    {
        if (breaks.Count == 0)
            return "";
        var manualCount = breaks.Where((b) => b.Manual != false).ToList().Count;
        var brks = breaks.Select((b) => $"<brk id=\"{Str(b.Id)}\" max=\"{Str(maxVal)}\"{Str(b.Manual != false ? " man=\"1\"" : "")}/>").JoinText("");
        return $"<{Str(tag)} count=\"{Str(breaks.Count)}\" manualBreakCount=\"{Str(manualCount)}\">{Str(brks)}</{Str(tag)}>";
    }

    private string FormControlsXml()
    {
        if (FormControls.Count == 0 || CtrlPropRIds.Count == 0)
            return "";
        var baseShapeId = 1025 + SheetIndex * 1000;
        // Count comments to offset shape IDs
        var commentCount = 0;
        foreach (var rowMap in Cells.Values.ToList())
        {
            foreach (var c in rowMap.Values.ToList())
            {
                if (c.Comment != null)
                    commentCount++;
            }
        }

        var controls = FormControls.Select((ctrl, i) =>
        {
            var shapeId = ctrl.ShapeId ?? baseShapeId + commentCount + i;
            var ctrlPropRId = CtrlPropRIds.At(i);
            if (string.IsNullOrEmpty(ctrlPropRId))
                return "";
            var name = ctrl.Text ?? $"{Str(ctrl.Type)} {Str(i + 1)}";
            return $"<mc:AlternateContent><mc:Choice Requires=\"x14\"><control shapeId=\"{Str(shapeId)}\" r:id=\"{Str(ctrlPropRId)}\" name=\"{Helpers.EscapeXml(name)}\"><controlPr defaultSize=\"0\" print=\"0\" autoFill=\"0\" autoPict=\"0\"{Str(!string.IsNullOrEmpty(ctrl.Macro) ? $" macro=\"{Helpers.EscapeXml(ctrl.Macro)}\"" : "")}><anchor moveWithCells=\"1\"><from><xdr:col>{Str(ctrl.From.Col)}</xdr:col><xdr:colOff>{Str(ctrl.From.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(ctrl.From.Row)}</xdr:row><xdr:rowOff>{Str(ctrl.From.RowOff ?? 0)}</xdr:rowOff></from><to><xdr:col>{Str(ctrl.To.Col)}</xdr:col><xdr:colOff>{Str(ctrl.To.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(ctrl.To.Row)}</xdr:row><xdr:rowOff>{Str(ctrl.To.RowOff ?? 0)}</xdr:rowOff></to></anchor></controlPr></control></mc:Choice></mc:AlternateContent>";
        }).JoinText("");
        return $"<mc:AlternateContent><mc:Choice Requires=\"x14\"><controls>{Str(controls)}</controls></mc:Choice></mc:AlternateContent>";
    }

    /* Generate OLE objects XML for the sheet */
    private string OleObjectsXml()
    {
        if (OleObjects.Count == 0 || OleRIds.Count == 0)
            return "";
        var baseShapeId = 2025 + SheetIndex * 1000;
        var items = OleObjects.Select((ole, i) =>
        {
            var shapeId = baseShapeId + i;
            var rId = OleRIds.At(i);
            var progId = ole.ProgId ?? "Package";
            string link = ole.LinkToFile == true && (!string.IsNullOrEmpty(ole.LinkPath)) ? $" link=\"{Helpers.EscapeXml(ole.LinkPath)}\"" : "";
            return $"<oleObject progId=\"{Helpers.EscapeXml(progId)}\" shapeId=\"{Str(shapeId)}\" r:id=\"{Str(rId)}\"{Str(link)}/>";
        }).JoinText("");
        return $"<oleObjects>{Str(items)}</oleObjects>";
    }

    private string SparklineXml()
    {
        if (Sparklines.Count == 0)
            return "";
        string colorEl(string name, string c = null)
        {
            if (string.IsNullOrEmpty(c))
                return "";
            if (c.StartsWith("theme:"))
            {
                var parts31 = c.SliceRange(6).SplitParts(":tint:");
                var theme = parts31.At(0);
                var tint = parts31.At(1);
                return $"<x14:{Str(name)} theme=\"{Str(theme)}\"{Str(!string.IsNullOrEmpty(tint) ? $" tint=\"{Str(tint)}\"" : "")}/>";
            }

            // Normalize to 8-digit AARRGGBB; strip leading '#' if present
            string rgb = c.StartsWith("#") ? "FF" + c.SliceRange(1) : c;
            return $"<x14:{Str(name)} rgb=\"{Str(rgb)}\"/>";
        }

        var groups = Sparklines.Select((s) =>
        {
            string sparkType = s.Type == "bar" ? "column" : s.Type;
            var attrs = new List<string>
            {
                $"type=\"{Str(sparkType)}\"",
                s.LineWidth != null ? $"lineWeight=\"{Str(s.LineWidth)}\"" : "",
                s.ShowMarkers == true ? "markers=\"1\"" : "",
                s.ShowFirst == true ? "first=\"1\"" : "",
                s.ShowLast == true ? "last=\"1\"" : "",
                s.ShowHigh == true ? "high=\"1\"" : "",
                s.ShowLow == true ? "low=\"1\"" : "",
                s.ShowNegative == true ? "negative=\"1\"" : "",
                !string.IsNullOrEmpty(s.MinAxisType) ? $"minAxisType=\"{Str(s.MinAxisType)}\"" : "",
                !string.IsNullOrEmpty(s.MaxAxisType) ? $"maxAxisType=\"{Str(s.MaxAxisType)}\"" : ""
            }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
            var colors = new List<string>
            {
                colorEl("colorSeries", s.Color),
                colorEl("colorNegative", s.NegativeColor),
                colorEl("colorMarkers", s.MarkersColor),
                colorEl("colorFirst", s.FirstColor),
                colorEl("colorLast", s.LastColor),
                colorEl("colorHigh", s.HighColor),
                colorEl("colorLow", s.LowColor)
            }.JoinText("");
            // xm:f requires a fully-qualified sheet reference
            string dataRef = s.DataRange.Contains("!") ? s.DataRange : $"{Str(Name)}!{Str(s.DataRange)}";
            var sparkline = $"<x14:sparklines><x14:sparkline><xm:f>{Helpers.EscapeXml(dataRef)}</xm:f><xm:sqref>{Str(s.Location)}</xm:sqref></x14:sparkline></x14:sparklines>";
            return $"<x14:sparklineGroup {Str(attrs)}>{Str(colors)}{Str(sparkline)}</x14:sparklineGroup>";
        }).ToList();
        var inner = $"<x14:sparklineGroups xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">{groups.JoinText("")}</x14:sparklineGroups>";
        return $"<ext uri=\"{{05C60535-1F16-4fd2-B633-F4F36F0B64E0}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">{Str(inner)}</ext>";
    }

    private string CustomIconExtXml()
    {
        // Custom icon set CF rules need to be wrapped in x14:conditionalFormattings extension
        var customCFs = ConditionalFormats.Where(cf => cf.IconSet?.Type == "iconSet" && cf.IconSet.Custom?.Count > 0).ToList();
        if (customCFs.Count == 0)
            return "";
        var rules = customCFs.Select((cf, i) =>
        {
            var @is = cf.IconSet;
            var cfvos = @is.Cfvo.Select((v) => $"<x14:cfvo type=\"{Str(v.Type)}\"{Str(!string.IsNullOrEmpty(v.Val) ? $" val=\"{Str(v.Val)}\"" : "")}/>").JoinText("");
            var icons = @is.Custom.Select((ci) => $"<x14:cfIcon iconSet=\"{Str(ci.IconSet)}\" iconId=\"{Str(ci.IconId)}\"/>").JoinText("");
            return $"<x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:cfRule type=\"iconSet\" id=\"{{{Uuid(i)}}}\"><x14:iconSet iconSet=\"{Str(@is.IconSet)}\" custom=\"1\"{Str(@is.ShowValue == false ? " showValue=\"0\"" : "")}{Str(@is.Reverse == true ? " reverse=\"1\"" : "")}>{Str(cfvos)}{Str(icons)}</x14:iconSet></x14:cfRule><xm:sqref>{Str(cf.Sqref)}</xm:sqref></x14:conditionalFormatting>";
        }).JoinText("");
        return $"<ext uri=\"{{78C0D931-6437-407d-A8EE-F0AAD7539E65}}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\">{Str(rules)}</ext>";
    }

    // Stable, workbook-local rule IDs, unique by sheet and rule position.
    private string Uuid(int index)
    {
        var sheet = Radix(SheetIndex, 16).ToUpperInvariant().PadLeft(8, "0"[0]);
        var rule = Radix(index + 1, 16).ToUpperInvariant().PadLeft(12, "0"[0]);
        return $"{Str(sheet)}-0000-4000-8000-{Str(rule)}";
    }

    private string AutoFilterXml()
    {
        if (AutoFilter == null)
            return "";
        var cols = FilterColumns;
        if (cols == null || cols.Count == 0)
            return $"<autoFilter ref=\"{Str(AutoFilter.Ref)}\"/>";
        var colXml = cols.Select((fc) =>
        {
            var colId = fc.Col - 1;
            var inner = "";
            if (fc.Type == "custom")
            {
                var op = fc.Operator ?? "greaterThan";
                inner = $"<customFilters><customFilter operator=\"{Str(op)}\" val=\"{Str(fc.Val ?? "")}\"/></customFilters>";
            }
            else if (fc.Type == "top10")
            {
                var attrs = new List<string>
                {
                    fc.Top == false ? "top=\"0\"" : "",
                    fc.Percent == true ? "percent=\"1\"" : "",
                    $"val=\"{Str(fc.Val ?? 10)}\""}.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
                inner = $"<top10 {Str(attrs)}/>";
            }
            else if (fc.Type == "value" && fc.Items != null)
            {
                inner = $"<filters>{fc.Items.Select((v) => $"<filter val=\"{Helpers.EscapeXml(Str(v))}\"/>").JoinText("")}</filters>";
            }
            else if (fc.Type == "dynamic")
            {
                inner = $"<dynamicFilter type=\"{Str(fc.DynamicType ?? "aboveAverage")}\"/>";
            }

            return $"<filterColumn colId=\"{Str(colId)}\">{Str(inner)}</filterColumn>";
        }).JoinText("");
        return $"<autoFilter ref=\"{Str(AutoFilter.Ref)}\">{Str(colXml)}</autoFilter>";
    }

    private string IgnoredErrorsXml()
    {
        if (IgnoreErrors.Count == 0)
            return "";
        var items = IgnoreErrors.Select((ie) =>
        {
            List<string> attrs = new List<string>
            {
                $"sqref=\"{Str(ie.Sqref)}\""};
            if (ie.NumberStoredAsText == true)
                attrs.Add("numberStoredAsText=\"1\"");
            if (ie.Formula == true)
                attrs.Add("formula=\"1\"");
            if (ie.FormulaRange == true)
                attrs.Add("formulaRange=\"1\"");
            if (ie.UnlockedFormula == true)
                attrs.Add("unlockedFormula=\"1\"");
            if (ie.EvalError == true)
                attrs.Add("evalError=\"1\"");
            if (ie.TwoDigitTextYear == true)
                attrs.Add("twoDigitTextYear=\"1\"");
            if (ie.EmptyRef == true)
                attrs.Add("emptyRef=\"1\"");
            if (ie.ListDataValidation == true)
                attrs.Add("listDataValidation=\"1\"");
            if (ie.CalculatedColumn == true)
                attrs.Add("calculatedColumn=\"1\"");
            return $"<ignoredError {attrs.JoinText(" ")}/>";
        }).ToList();
        return $"<ignoredErrors>{items.JoinText("")}</ignoredErrors>";
    }

    /* OLE object rIds — set by Workbook during build */
    public List<string> OleRIds { get; set; } = new List<string>();
    /* OLE icon image rIds — set by Workbook during build */
    public List<string> OleIconRIds { get; set; } = new List<string>();

    /* Drawing XML (images + charts) — returned separately for the drawing part */
    public string ToDrawingXml(List<string> imageRIds, List<string> chartRIds)
    {
        List<string> parts = [];
        var EMU = Helpers.PxToEmu;
        Images.ForEach((img, i) =>
        {
            var rId = imageRIds.At(i);
            var w = EMU(img.Width ?? 100);
            var h = EMU(img.Height ?? 100);
            string anchor = default;
            string closeTag = default;
            if (img.Position != null)
            {
                // Absolute positioning — no cell reference
                anchor = $"<xdr:absoluteAnchor><xdr:pos x=\"{Str(EMU(img.Position.X))}\" y=\"{Str(EMU(img.Position.Y))}\"/><xdr:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/>";
                closeTag = "</xdr:absoluteAnchor>";
            }
            else
            {
                var from = img.From;
                var to = img.To;
                var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
                if (to != null)
                {
                    var toXml = $"<xdr:to><xdr:col>{Str(to.Col)}</xdr:col><xdr:colOff>{Str(to.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(to.Row)}</xdr:row><xdr:rowOff>{Str(to.RowOff ?? 0)}</xdr:rowOff></xdr:to>";
                    anchor = $"<xdr:twoCellAnchor editAs=\"oneCell\">{Str(fromXml)}{Str(toXml)}";
                    closeTag = "</xdr:twoCellAnchor>";
                }
                else
                {
                    anchor = $"<xdr:oneCellAnchor>{Str(fromXml)}<xdr:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/>";
                    closeTag = "</xdr:oneCellAnchor>";
                }
            }

            var picXml = $"<xdr:pic>\n  <xdr:nvPicPr>\n    <xdr:cNvPr id=\"{Str(i + 2)}\" name=\"Image {Str(i + 1)}\"{Str(!string.IsNullOrEmpty(img.AltText) ? $" descr=\"{Helpers.EscapeXml(img.AltText)}\"" : "")}/>\n    <xdr:cNvPicPr><a:picLocks xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" noChangeAspect=\"1\"/></xdr:cNvPicPr>\n  </xdr:nvPicPr>\n  <xdr:blipFill>\n    <a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" r:embed=\"{Str(rId)}\"/>\n    <a:stretch xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:fillRect/></a:stretch>\n  </xdr:blipFill>\n  <xdr:spPr>\n    <a:xfrm xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">\n      <a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/>\n    </a:xfrm>\n    <a:prstGeom xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" prst=\"rect\"><a:avLst/></a:prstGeom>\n  </xdr:spPr>\n</xdr:pic>";
            parts.Add($"{Str(anchor)}{Str(picXml)}<xdr:clientData/>{Str(closeTag)}");
        });
        Charts.ForEach((chart, i) =>
        {
            var rId = chartRIds.At(i);
            var from = chart.From;
            var to = chart.To;
            var graphicXml = $"<a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">\n  <a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">\n    <c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" r:id=\"{Str(rId)}\"/>\n  </a:graphicData>\n</a:graphic>";
            if (IsChartSheet)
            {
                // Chart sheets use absoluteAnchor filling the entire sheet
                parts.Add($"<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"9294091\" cy=\"6003636\"/><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{Str(Images.Count + i + 2)}\" name=\"Chart {Str(i + 1)}\"/><xdr:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" noGrp=\"1\"/></xdr:cNvGraphicFramePr></xdr:nvGraphicFramePr><xdr:xfrm><a:off xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" x=\"0\" y=\"0\"/><a:ext xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" cx=\"0\" cy=\"0\"/></xdr:xfrm>{Str(graphicXml)}</xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor>");
            }
            else
            {
                var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
                var toXml = $"<xdr:to><xdr:col>{Str(to.Col)}</xdr:col><xdr:colOff>{Str(to.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(to.Row)}</xdr:row><xdr:rowOff>{Str(to.RowOff ?? 0)}</xdr:rowOff></xdr:to>";
                parts.Add($"<xdr:twoCellAnchor editAs=\"oneCell\">{Str(fromXml)}{Str(toXml)}<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{Str(Images.Count + i + 2)}\" name=\"Chart {Str(i + 1)}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" x=\"0\" y=\"0\"/><a:ext xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" cx=\"0\" cy=\"0\"/></xdr:xfrm>{Str(graphicXml)}</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>");
            }
        });
        // ── Shapes ──────────────────────────────────────────────────────────────
        var shapeCounter = Images.Count + Charts.Count + 2;
        // Helper to normalize color to 6-char hex
        string toHex6(string c)
        {
            var h = c.ReplaceMatch(Rx("^#", ""), "");
            if (h.Length == 8)
                h = h.SubstringRange(2);
            return h;
        }

        Shapes.ForEach((shape) =>
        {
            var id = shapeCounter++;
            var from = shape.From;
            var to = shape.To;
            var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
            var toXml = $"<xdr:to><xdr:col>{Str(to.Col)}</xdr:col><xdr:colOff>{Str(to.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(to.Row)}</xdr:row><xdr:rowOff>{Str(to.RowOff ?? 0)}</xdr:rowOff></xdr:to>";
            string fillXml = !string.IsNullOrEmpty(shape.FillColor) ? $"<a:solidFill><a:srgbClr val=\"{toHex6(shape.FillColor)}\"/></a:solidFill>" : "<a:noFill/>";
            string lineXml = !string.IsNullOrEmpty(shape.LineColor) ? $"<a:ln{Str(IsNonzero(shape.LineWidth) ? $" w=\"{Str(shape.LineWidth * 12700)}\"" : "")}><a:solidFill><a:srgbClr val=\"{toHex6(shape.LineColor)}\"/></a:solidFill></a:ln>" : "";
            string rotAttr = IsNonzero(shape.Rotation) ? $" rot=\"{Str(shape.Rotation * 60000)}\"" : "";
            string textXml = !string.IsNullOrEmpty(shape.Text) ? $"<xdr:txBody><a:bodyPr vertOverflow=\"clip\" wrap=\"square\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/><a:r><a:rPr lang=\"en-US\"{Str(shape.Font?.Bold == true ? " b=\"1\"" : "")}{Str(IsNonzero(shape.Font?.Size) ? $" sz=\"{Str(shape.Font.Size * 100)}\"" : "")}/><a:t>{Helpers.EscapeXml(shape.Text)}</a:t></a:r></a:p></xdr:txBody>" : "";
            parts.Add($"<xdr:twoCellAnchor editAs=\"oneCell\">{Str(fromXml)}{Str(toXml)}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"{Str(id)}\" name=\"Shape {Str(id)}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm{Str(rotAttr)}><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"{Str(shape.Type)}\"><a:avLst/></a:prstGeom>{Str(fillXml)}{Str(lineXml)}</xdr:spPr>{Str(textXml)}</xdr:sp><xdr:clientData/></xdr:twoCellAnchor>");
        });
        // ── WordArt ─────────────────────────────────────────────────────────────
        WordArt.ForEach((wa) =>
        {
            var id = shapeCounter++;
            var from = wa.From;
            var to = wa.To;
            var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
            var toXml = $"<xdr:to><xdr:col>{Str(to.Col)}</xdr:col><xdr:colOff>{Str(to.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(to.Row)}</xdr:row><xdr:rowOff>{Str(to.RowOff ?? 0)}</xdr:rowOff></xdr:to>";
            var preset = wa.Preset ?? "textPlain";
            double fontSize = IsNonzero(wa.Font?.Size) ? wa.Font.Size.Value * 100 : 3600;
            string fillHex = !string.IsNullOrEmpty(wa.FillColor) ? toHex6(wa.FillColor) : "";
            string outlineHex = !string.IsNullOrEmpty(wa.OutlineColor) ? toHex6(wa.OutlineColor) : "";
            // Text fill: solidFill or schemeClr default
            string textFillXml = !string.IsNullOrEmpty(fillHex) ? $"<a:solidFill><a:srgbClr val=\"{Str(fillHex)}\"/></a:solidFill>" : "<a:solidFill><a:schemeClr val=\"tx1\"/></a:solidFill>";
            // Outline on run properties (matches Excel's WordArt)
            string textOutlineXml = !string.IsNullOrEmpty(outlineHex) ? $"<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"{Str(outlineHex)}\"/></a:solidFill><a:prstDash val=\"solid\"/></a:ln>" : "";
            // Shadow effect
            var effectXml = "<a:effectLst><a:outerShdw dist=\"38100\" dir=\"2700000\" algn=\"bl\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"40000\"/></a:srgbClr></a:outerShdw></a:effectLst>";
            var fontAttrs = new List<string>
            {
                "lang=\"en-US\"",
                $"sz=\"{Str(fontSize)}\"",
                wa.Font?.Bold == true ? "b=\"1\"" : "b=\"1\"",
                wa.Font?.Italic == true ? "i=\"1\"" : "",
                "cap=\"none\" spc=\"0\""
            }.Where(part => !string.IsNullOrEmpty(part)).JoinText(" ");
            var fontFace = wa.Font?.Name ?? "Calibri";
            string prstWarpXml = preset != "textPlain" ? $"<a:prstTxWarp prst=\"{Str(preset)}\"><a:avLst/></a:prstTxWarp>" : "";
            parts.Add($"<xdr:twoCellAnchor editAs=\"oneCell\">{Str(fromXml)}{Str(toXml)}<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{Str(id)}\" name=\"WordArt {Str(id)}\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr wrap=\"square\" lIns=\"91440\" tIns=\"45720\" rIns=\"91440\" bIns=\"45720\">{Str(prstWarpXml)}<a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:pPr algn=\"ctr\"/><a:r><a:rPr {Str(fontAttrs)}>{Str(textOutlineXml)}{Str(textFillXml)}{Str(effectXml)}<a:latin typeface=\"{Helpers.EscapeXml(fontFace)}\"/></a:rPr><a:t>{Helpers.EscapeXml(wa.Text)}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>");
        });
        // ── Math Equations (OMML) ───────────────────────────────────────────────
        MathEquations.ForEach((eq) =>
        {
            var id = shapeCounter++;
            var from = eq.From;
            var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
            var w = eq.Width ?? 1800000;
            var h = eq.Height ?? 500000;
            var extXml = $"<xdr:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/>";
            double fontSize = IsNonzero(eq.FontSize) ? eq.FontSize.Value * 100 : 1100;
            var fontName = eq.FontName ?? "Cambria Math";
            var rPr = $"<a:rPr lang=\"en-US\" sz=\"{Str(fontSize)}\" i=\"1\"><a:latin typeface=\"{Helpers.EscapeXml(fontName)}\" panose=\"02040503050406030204\" pitchFamily=\"18\" charset=\"0\"/></a:rPr>";
            var ctrlPr = $"<m:ctrlPr>{Str(rPr)}</m:ctrlPr>";
            string buildOmml(MathElement el)
            {
                switch (el.Type)
                {
                    case "text":
                        {
                            return $"<m:r>{Str(rPr)}<m:t>{Helpers.EscapeXml(el.Text ?? "")}</m:t></m:r>";
                        }

                    case "frac":
                        {
                            return $"<m:f><m:fPr>{Str(el.HideDegree == true ? "<m:type m:val=\"noBar\"/>" : "")}{Str(ctrlPr)}</m:fPr><m:num>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:num><m:den>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:den></m:f>";
                        }

                    case "sup":
                        {
                            return $"<m:sSup><m:sSupPr>{Str(ctrlPr)}</m:sSupPr><m:e>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:e><m:sup>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:sup></m:sSup>";
                        }

                    case "sub":
                        {
                            return $"<m:sSub><m:sSubPr>{Str(ctrlPr)}</m:sSubPr><m:e>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:e><m:sub>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:sub></m:sSub>";
                        }

                    case "subSup":
                        {
                            return $"<m:sSubSup><m:sSubSupPr>{Str(ctrlPr)}</m:sSubSupPr><m:e>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:e><m:sub>{(el.Subscript ?? []).Select(buildOmml).JoinText("")}</m:sub><m:sup>{(el.Superscript ?? []).Select(buildOmml).JoinText("")}</m:sup></m:sSubSup>";
                        }

                    case "nary":
                        {
                            var chr = el.Operator ?? "∑";
                            return $"<m:nary><m:naryPr><m:chr m:val=\"{Helpers.EscapeXml(chr)}\"/>{Str(ctrlPr)}</m:naryPr><m:sub>{(el.Lower ?? []).Select(buildOmml).JoinText("")}</m:sub><m:sup>{(el.Upper ?? []).Select(buildOmml).JoinText("")}</m:sup><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:nary>";
                        }

                    case "rad":
                        {
                            return $"<m:rad><m:radPr>{Str(el.HideDegree == true ? "<m:degHide m:val=\"1\"/>" : "")}{Str(ctrlPr)}</m:radPr><m:deg>{(el.Degree ?? []).Select(buildOmml).JoinText("")}</m:deg><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:rad>";
                        }

                    case "delim":
                        {
                            var open = el.Open ?? "(";
                            var close = el.Close ?? ")";
                            return $"<m:d><m:dPr>{Str(open != "(" ? $"<m:begChr m:val=\"{Helpers.EscapeXml(open)}\"/>" : "")}{Str(close != ")" ? $"<m:endChr m:val=\"{Helpers.EscapeXml(close)}\"/>" : "")}{Str(ctrlPr)}</m:dPr><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:d>";
                        }

                    case "func":
                        {
                            return $"<m:func><m:funcPr>{Str(ctrlPr)}</m:funcPr><m:fName>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:fName><m:e>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:e></m:func>";
                        }

                    case "accent":
                        {
                            return $"<m:acc><m:accPr>{Str(!string.IsNullOrEmpty(el.Operator) ? $"<m:chr m:val=\"{Helpers.EscapeXml(el.Operator)}\"/>" : "")}{Str(ctrlPr)}</m:accPr><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:acc>";
                        }

                    case "bar":
                        {
                            return $"<m:bar><m:barPr>{Str(ctrlPr)}</m:barPr><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:bar>";
                        }

                    case "matrix":
                        {
                            return $"<m:m><m:mPr>{Str(ctrlPr)}</m:mPr>{(el.Rows ?? []).Select((row) => $"<m:mr>{row.Select((c) => $"<m:e>{buildOmml(c)}</m:e>").JoinText("")}</m:mr>").JoinText("")}</m:m>";
                        }

                    case "eqArr":
                        {
                            return $"<m:eqArr><m:eqArrPr>{Str(ctrlPr)}</m:eqArrPr>{(el.Rows ?? []).Select((row) => $"<m:e>{row.Select(buildOmml).JoinText("")}</m:e>").JoinText("")}</m:eqArr>";
                        }

                    case "limLow":
                        {
                            return $"<m:limLow><m:limLowPr>{Str(ctrlPr)}</m:limLowPr><m:e>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:e><m:lim>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:lim></m:limLow>";
                        }

                    case "limUpp":
                        {
                            return $"<m:limUpp><m:limUppPr>{Str(ctrlPr)}</m:limUppPr><m:e>{(el.Base ?? []).Select(buildOmml).JoinText("")}</m:e><m:lim>{(el.Argument ?? []).Select(buildOmml).JoinText("")}</m:lim></m:limUpp>";
                        }

                    case "groupChar":
                        {
                            return $"<m:groupChr><m:groupChrPr>{Str(!string.IsNullOrEmpty(el.Operator) ? $"<m:chr m:val=\"{Helpers.EscapeXml(el.Operator)}\"/>" : "")}{Str(ctrlPr)}</m:groupChrPr><m:e>{(el.Body ?? []).Select(buildOmml).JoinText("")}</m:e></m:groupChr>";
                        }

                    default:
                        {
                            return $"<m:r>{Str(rPr)}<m:t>{Helpers.EscapeXml(el.Text ?? "")}</m:t></m:r>";
                        }
                }
            }

            var ommlBody = eq.Elements.Select(buildOmml).JoinText("");
            var ommlXml = $"<m:oMathPara xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:oMathParaPr><m:jc m:val=\"centerGroup\"/></m:oMathParaPr><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\">{Str(ommlBody)}</m:oMath></m:oMathPara>";
            // Fallback text: flatten equation elements to plain text
            string flattenText(MathElement el)
            {
                if (!string.IsNullOrEmpty(el.Text))
                    return el.Text;
                var parts3 = new List<List<MathElement>>
                {
                    el.Base,
                    el.Argument,
                    el.Body,
                    el.Lower,
                    el.Upper,
                    el.Superscript,
                    el.Subscript,
                    el.Degree
                }.Where(items => items != null).Select((arr) => arr.Select(flattenText).JoinText("")).JoinText("");
                if (el.Type == "frac")
                    return $"({(el.Base ?? []).Select(flattenText).JoinText("")})/({(el.Argument ?? []).Select(flattenText).JoinText("")})";
                if (el.Type == "sup")
                    return $"{(el.Base ?? []).Select(flattenText).JoinText("")}^{(el.Argument ?? []).Select(flattenText).JoinText("")}";
                if (el.Type == "nary")
                    return $"{Str(el.Operator ?? "∑")}({(el.Body ?? []).Select(flattenText).JoinText("")})";
                if (el.Type == "delim")
                    return $"{Str(el.Open ?? "(")}{(el.Body ?? []).Select(flattenText).JoinText("")}{Str(el.Close ?? ")")}";
                if (el.Type == "rad")
                    return $"√({(el.Body ?? []).Select(flattenText).JoinText("")})";
                return parts3;
            }

            var fallbackText = eq.Elements.Select(flattenText).JoinText("");
            parts.Add($"<xdr:oneCellAnchor>{Str(fromXml)}{Str(extXml)}<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:a14=\"http://schemas.microsoft.com/office/drawing/2010/main\" Requires=\"a14\"><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{Str(id)}\" name=\"MathEq {Str(id)}\"/><xdr:cNvSpPr txBox=\"1\"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" rtlCol=\"0\" anchor=\"t\"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a14:m>{Str(ommlXml)}</a14:m><a:endParaRPr lang=\"en-US\" sz=\"{Str(fontSize)}\"/></a:p></xdr:txBody></xdr:sp></mc:Choice><mc:Fallback><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{Str(id)}\" name=\"MathEq {Str(id)}\"/><xdr:cNvSpPr txBox=\"1\"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Str(w)}\" cy=\"{Str(h)}\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" wrap=\"none\" lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\" rtlCol=\"0\" anchor=\"t\"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"{Str(fontSize)}\" i=\"0\"><a:latin typeface=\"{Helpers.EscapeXml(fontName)}\" panose=\"02040503050406030204\" pitchFamily=\"18\" charset=\"0\"/></a:rPr><a:t>{Helpers.EscapeXml(fallbackText)}</a:t></a:r><a:endParaRPr lang=\"en-US\" sz=\"{Str(fontSize)}\"/></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/></xdr:oneCellAnchor>");
        });
        // ── OLE Objects ──────────────────────────────────────────────────────────
        OleObjects.ForEach((ole, i) =>
        {
            var id = shapeCounter++;
            var from = ole.From;
            var to = ole.To;
            var fromXml = $"<xdr:from><xdr:col>{Str(from.Col)}</xdr:col><xdr:colOff>{Str(from.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(from.Row)}</xdr:row><xdr:rowOff>{Str(from.RowOff ?? 0)}</xdr:rowOff></xdr:from>";
            var toXml = $"<xdr:to><xdr:col>{Str(to.Col)}</xdr:col><xdr:colOff>{Str(to.ColOff ?? 0)}</xdr:colOff><xdr:row>{Str(to.Row)}</xdr:row><xdr:rowOff>{Str(to.RowOff ?? 0)}</xdr:rowOff></xdr:to>";
            var oleRId = OleRIds.At(i) ?? "";
            var iconRId = OleIconRIds.At(i) ?? "";
            var progId = ole.ProgId ?? "Package";
            string displayAsIcon = ole.DisplayAsIcon == true ? " showAsIcon=\"1\"" : "";
            string linkAttr = ole.LinkToFile == true && (!string.IsNullOrEmpty(ole.LinkPath)) ? $" link=\"{Helpers.EscapeXml(ole.LinkPath)}\"" : "";
            // Icon image reference for the shape preview
            string blipRef = !string.IsNullOrEmpty(iconRId) ? $"<a:blip r:embed=\"{Str(iconRId)}\"/><a:stretch><a:fillRect/></a:stretch>" : "<a:blip/><a:stretch><a:fillRect/></a:stretch>";
            parts.Add($"<xdr:twoCellAnchor editAs=\"oneCell\">{Str(fromXml)}{Str(toXml)}<xdr:sp macro=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"{Str(id)}\" name=\"{Helpers.EscapeXml(ole.Name)}\" hidden=\"1\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>");
        });
        // ── Slicers ─────────────────────────────────────────────────────────────
        foreach (var slicerInfo in SlicerDrawingInfo)
        {
            var id = shapeCounter++;
            var parts32 = !string.IsNullOrEmpty(slicerInfo.Cell) ? Helpers.CellRefToIndices(slicerInfo.Cell) : new CellPosition
            {
                Row = 1,
                Col = 6
            };
            var sRow = parts32.Row;
            var sCol = parts32.Col;
            var fromCol = sCol - 1;
            var fromRow = sRow - 1;
            var toCol = fromCol + 2;
            var toRow = fromRow + 12;
            parts.Add($"<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>{Str(fromCol)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{Str(fromRow)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{Str(toCol)}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{Str(toRow)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\"><xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"{Str(id)}\" name=\"{Helpers.EscapeXml(slicerInfo.Name)}\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/drawing/2010/slicer\"><sle:slicer xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\" name=\"{Helpers.EscapeXml(slicerInfo.Name)}\"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback/></mc:AlternateContent><xdr:clientData/></xdr:twoCellAnchor>");
        }

        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"\n  xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n{parts.JoinText("\n")}\n</xdr:wsDr>";
    }
}

public static partial class WorksheetFunctions
{
    /* Simple Excel password hash (XOR method) */
    internal static string HashPassword(string pwd)
    {
        var hash = 0;
        for (int i = pwd.Length - 1; i >= 0; i--)
        {
            hash = hash >> 14 & 1 | hash << 1 & 32767;
            hash ^= (int)pwd[i];
        }

        hash = hash >> 14 & 1 | hash << 1 & 32767;
        hash ^= pwd.Length;
        hash ^= 52811;
        return Radix(hash, 16).ToUpperInvariant().PadLeft(4, "0"[0]);
    }
}

public record CellEntry
{
    public int Row { get; set; }
    public int Col { get; set; }
    public Cell Cell { get; set; }
}

public record CellRange
{
    public int StartRow { get; set; }
    public int StartCol { get; set; }
    public int EndRow { get; set; }
    public int EndCol { get; set; }
}

public record RowInfo
{
    public int RowIdx { get; set; }
    public Dictionary<int, Cell> Cells { get; set; }
}

public record AutoFilterOptions
{
    public List<FilterColumn> Columns { get; set; }
}

public record FilterColumn
{
    public int Col { get; set; }
    public string Type { get; set; }
    public string Operator { get; set; }
    public FilterValue Val { get; set; }
    public bool? Top { get; set; }
    public bool? Percent { get; set; }
    public List<string> Items { get; set; }
    public string DynamicType { get; set; }
}

public record IgnoreErrorInfo
{
    public string Sqref { get; set; }
    public bool? NumberStoredAsText { get; set; }
    public bool? Formula { get; set; }
    public bool? FormulaRange { get; set; }
    public bool? UnlockedFormula { get; set; }
    public bool? EvalError { get; set; }
    public bool? TwoDigitTextYear { get; set; }
    public bool? EmptyRef { get; set; }
    public bool? ListDataValidation { get; set; }
    public bool? CalculatedColumn { get; set; }
}

public record MarginDefaults
{
    public double Left { get; set; }
    public double Right { get; set; }
    public double Top { get; set; }
    public double Bottom { get; set; }
    public double Header { get; set; }
    public double Footer { get; set; }
}

public record CellPosition
{
    public int Row { get; set; }
    public int Col { get; set; }
}
