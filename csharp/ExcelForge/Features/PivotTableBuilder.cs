// Corresponds to src/features/PivotTableBuilder.ts
using static ExcelForge.Conversions;
using static ExcelForge.PivotTableBuilder;

namespace ExcelForge;

public static partial class PivotTableBuilder
{
    internal static Dictionary<string, string> FUNC_MAP = new Dictionary<string, string>
    {
        ["sum"] = "sum",
        ["count"] = "count",
        ["average"] = "average",
        ["max"] = "max",
        ["min"] = "min",
        ["product"] = "product",
        ["countNums"] = "countNums",
        ["stdDev"] = "stdDev",
        ["stdDevp"] = "stdDevp",
        ["var"] = "var",
        ["varp"] = "varp"
    };
}

public record PivotBuildResult
{
    public string PivotTableXml { get; set; }
    public string CacheDefXml { get; set; }
    public string CacheRecordsXml { get; set; }
}

public static partial class PivotTableBuilder
{
    /*
     * Build all three XML documents for a single pivot table.
     *
     * @param pt          - Pivot table configuration
     * @param sourceData  - 2-D array; row 0 = headers, rows 1+ = data records
     * @param pivotId     - 1-based file index  (pivotTable1.xml, pivotCacheDefinition1.xml, …)
     * @param cacheId     - workbook-scoped numeric cache ID for workbook.xml <pivotCache cacheId="…">
     */
    public static PivotBuildResult BuildPivotTableFiles(PivotTable pt, List<List<CellValue>> sourceData, int pivotId, int cacheId)
    {
        var headers = (sourceData.At(0) ?? []).Select((v) => Str(v ?? "")).ToList();
        var dataRows = sourceData.SliceRange(1);
        var numFields = headers.Count;
        var rowGT = pt.RowGrandTotals != false;
        var colGT = pt.ColGrandTotals != false;
        // Map header names → 0-based field indices
        var fieldIdx = headers.Select((h, i) => (h, i)).ToDictionary(x => x.h, x => x.i);
        var rowFldIdxs = pt.RowFields.Select((f) => fieldIdx.GetOptional(f) ?? 0).ToList();
        var colFldIdxs = pt.ColFields.Select((f) => fieldIdx.GetOptional(f) ?? 0).ToList();
        var dataFldIdxs = pt.DataFields.Select((df) => fieldIdx.GetOptional(df.Field) ?? 0).ToList();
        // ── Collect unique values per field (in order of first appearance) ────────
        List<List<string>> uniqueVals = Enumerable.Range(0, numFields).Select(_ => new List<string> { }).ToList();
        List<Dictionary<string, int>> uniqueMap = Enumerable.Range(0, numFields).Select(_ => new Dictionary<string, int>()).ToList();
        List<bool> isNumeric = Enumerable.Repeat(true, numFields).ToList();
        foreach (var row in dataRows)
        {
            for (int fi = 0; fi < numFields; fi++)
            {
                var v = row.At(fi);
                string vs = v == null ? "" : Str(v);
                if (v is not CellValue.Number)
                    isNumeric[fi] = false;
                if (!uniqueMap.At(fi).ContainsKey(vs))
                {
                    uniqueMap.At(fi)[vs] = uniqueVals.At(fi).Count;
                    uniqueVals.At(fi).Add(vs);
                }
            }
        }

        // ── Compute pivot table bounding box ──────────────────────────────────────
        var parts1 = Helpers.CellRefToIndices(pt.TargetCell);
        var tRow = parts1.Row;
        var tCol = parts1.Col;
        var hasColFields = colFldIdxs.Count > 0;
        int numColCombos = hasColFields ? colFldIdxs.Aggregate(1, (n, fi) => n * Math.Max(uniqueVals.At(fi).Count, 1)) : 1;
        int numDataRowsPT = rowFldIdxs.Count != 0 ? rowFldIdxs.Aggregate(1, (n, fi) => n * Math.Max(uniqueVals.At(fi).Count, 1)) : 1;
        var totalRows = 1 + numDataRowsPT + (rowGT ? 1 : 0);
        var numDataFields = pt.DataFields.Count + (pt.CalculatedFields ?? []).Count;
        var totalCols = rowFldIdxs.Count + numColCombos * numDataFields + (colGT ? numDataFields : 0);
        var locationRef = $"{Helpers.IndicesToCellRef(tRow, tCol)}:{Helpers.IndicesToCellRef(tRow + totalRows - 1, tCol + totalCols - 1)}";
        var firstDataCol = rowFldIdxs.Count + 1;
        // ── Axis field set ────────────────────────────────────────────────────────
        var isAxisField = new HashSet<int>((List<int>)[.. rowFldIdxs, .. colFldIdxs]);
        // ── Calculated fields ──────────────────────────────────────────────────────
        var calcFields = pt.CalculatedFields ?? [];
        var calcFieldsXml = calcFields.Select((cf) =>
        {
            return $"<cacheField name=\"{Helpers.EscapeXml(cf.Name)}\" numFmtId=\"0\" formula=\"{Helpers.EscapeXml(cf.Formula)}\" databaseField=\"0\"><sharedItems/></cacheField>";
        }).JoinText("");
        var totalFields = numFields + calcFields.Count;
        // ── Field grouping ────────────────────────────────────────────────────────
        var groupingMap = new Dictionary<int, PivotFieldGrouping>();
        foreach (var grp in pt.FieldGrouping ?? [])
        {
            var fi = fieldIdx.GetOptional(grp.Field);
            if (fi != null)
                groupingMap[fi.Value] = grp;
        }

        // ── <cacheFields> ────────────────────────────────────────────────────────
        var cacheFieldsXml = headers.Select((name, fi) =>
        {
            var grp = groupingMap.GetValueOrDefault(fi);
            if (isAxisField.Contains(fi))
            {
                var items = uniqueVals.At(fi).Select((v) => $"<s v=\"{Helpers.EscapeXml(v)}\"/>").JoinText("");
                var groupXml = "";
                if (grp != null)
                {
                    if (grp.GroupBy == "numeric")
                    {
                        groupXml = $"<fieldGroup base=\"{Str(fi)}\"><rangePr startNum=\"{Str(grp.Start ?? 0)}\" endNum=\"{Str(grp.End ?? 100)}\" groupInterval=\"{Str(grp.Interval ?? 10)}\"/></fieldGroup>";
                    }
                    else
                    {
                        Dictionary<string, string> BY_MAP = new Dictionary<string, string>
                        {
                            ["days"] = "days",
                            ["months"] = "months",
                            ["quarters"] = "quarters",
                            ["years"] = "years"
                        };
                        groupXml = $"<fieldGroup base=\"{Str(fi)}\"><rangePr groupBy=\"{Str(BY_MAP.GetValueOrDefault(grp.GroupBy) ?? "months")}\"/></fieldGroup>";
                    }
                }

                return $"<cacheField name=\"{Helpers.EscapeXml(name)}\" numFmtId=\"0\"><sharedItems count=\"{Str(uniqueVals.At(fi).Count)}\">{Str(items)}</sharedItems>{Str(groupXml)}</cacheField>";
            }

            if (isNumeric.At(fi))
            {
                var nums = dataRows.Select(r => ((CellValue.Number)r[fi]).Value).Where((n) => !double.IsNaN(n)).ToList();
                double min = nums.Count != 0 ? nums.Min() : 0;
                double max = nums.Count != 0 ? nums.Max() : 0;
                return $"<cacheField name=\"{Helpers.EscapeXml(name)}\" numFmtId=\"0\"><sharedItems containsSemiMixedTypes=\"0\" containsString=\"0\" containsNumber=\"1\" minValue=\"{Str(min)}\" maxValue=\"{Str(max)}\"/></cacheField>";
            }

            return $"<cacheField name=\"{Helpers.EscapeXml(name)}\" numFmtId=\"0\"><sharedItems/></cacheField>";
        }).JoinText("") + calcFieldsXml;
        // ── <pivotCacheRecords> ───────────────────────────────────────────────────
        var recordsXml = dataRows.Select((row) =>
        {
            var cells = headers.Select((_, fi) =>
            {
                var v = row.At(fi);
                if (isAxisField.Contains(fi))
                {
                    string vs = v == null ? "" : Str(v);
                    return $"<x v=\"{Str(uniqueMap.At(fi).GetOptional(vs) ?? 0)}\"/>";
                }

                if (v is CellValue.Number)
                    return $"<n v=\"{Str(v)}\"/>";
                if (v is CellValue.Boolean(var flag))
                    return $"<b v=\"{Str(flag ? 1 : 0)}\"/>";
                return $"<s v=\"{Helpers.EscapeXml(Str(v ?? ""))}\"/>";
            }).ToList();
            return $"<r>{cells.JoinText("")}</r>";
        }).JoinText("");
        // ── <pivotFields> ────────────────────────────────────────────────────────
        var pivotFieldsXml = headers.Select((_, fi) =>
        {
            var isRow = rowFldIdxs.Contains(fi);
            var isCol = colFldIdxs.Contains(fi);
            var isData = dataFldIdxs.Contains(fi);
            if (isRow)
            {
                var items = uniqueVals.At(fi).Select((_, vi) => $"<item x=\"{Str(vi)}\"/>").JoinText("") + "<item t=\"default\"/>";
                return $"<pivotField axis=\"axisRow\" showAll=\"0\"><items count=\"{Str(uniqueVals.At(fi).Count + 1)}\">{Str(items)}</items></pivotField>";
            }

            if (isCol)
            {
                var items = uniqueVals.At(fi).Select((_, vi) => $"<item x=\"{Str(vi)}\"/>").JoinText("") + "<item t=\"default\"/>";
                return $"<pivotField axis=\"axisCol\" showAll=\"0\"><items count=\"{Str(uniqueVals.At(fi).Count + 1)}\">{Str(items)}</items></pivotField>";
            }

            if (isData)
                return "<pivotField dataField=\"1\" showAll=\"0\"/>";
            return "<pivotField showAll=\"0\"/>";
        }).JoinText("") + calcFields.Select(_ => "<pivotField dataField=\"1\" showAll=\"0\"/>").JoinText("");
        // ── <rowFields> / <rowItems> ─────────────────────────────────────────────
        var rowFieldsXml = "";
        var rowItemsXml = "";
        if (rowFldIdxs.Count != 0)
        {
            rowFieldsXml = $"<rowFields count=\"{Str(rowFldIdxs.Count)}\">{rowFldIdxs.Select((fi) => $"<field x=\"{Str(fi)}\"/>").JoinText("")}</rowFields>";
            var fi = rowFldIdxs.At(0);
            var items = uniqueVals.At(fi).Select((_, vi) => $"<i><x v=\"{Str(vi)}\"/></i>").JoinText("");
            string grand = rowGT ? "<i t=\"grand\"><x/></i>" : "";
            rowItemsXml = $"<rowItems count=\"{Str(uniqueVals.At(fi).Count + (rowGT ? 1 : 0))}\">{Str(items)}{Str(grand)}</rowItems>";
        }

        // ── <colFields> / <colItems> ─────────────────────────────────────────────
        var colFieldsXml = "";
        var colItemsXml = "";
        if (hasColFields)
        {
            colFieldsXml = $"<colFields count=\"{Str(colFldIdxs.Count)}\">{colFldIdxs.Select((fi) => $"<field x=\"{Str(fi)}\"/>").JoinText("")}</colFields>";
            var fi = colFldIdxs.At(0);
            var items = uniqueVals.At(fi).Select((_, vi) => $"<i><x v=\"{Str(vi)}\"/></i>").JoinText("");
            string grand = colGT ? "<i t=\"grand\"><x/></i>" : "";
            colItemsXml = $"<colItems count=\"{Str(uniqueVals.At(fi).Count + (colGT ? 1 : 0))}\">{Str(items)}{Str(grand)}</colItems>";
        }
        else if (numDataFields > 1)
        {
            // Multiple data fields with no explicit col fields — add "Values" pseudo-column
            colFieldsXml = "<colFields count=\"1\"><field x=\"-2\"/></colFields>";
            var valItems = Enumerable.Range(0, numDataFields).Select((_, di) => $"<i><x v=\"{Str(di)}\"/></i>").JoinText("");
            colItemsXml = $"<colItems count=\"{Str(numDataFields)}\">{Str(valItems)}</colItems>";
        }

        // ── <dataFields> ─────────────────────────────────────────────────────────
        List<string> allDataFieldEntries = [];
        // User-defined data fields
        for (int i = 0; i < pt.DataFields.Count; i++)
        {
            var df = pt.DataFields.At(i);
            var fi = dataFldIdxs.At(i);
            var func = FUNC_MAP.GetValueOrDefault(df.Func ?? "sum") ?? "sum";
            var name = df.Name ?? $"Sum of {Str(df.Field)}";
            allDataFieldEntries.Add($"<dataField name=\"{Helpers.EscapeXml(name)}\" fld=\"{Str(fi)}\" subtotal=\"{Str(func)}\" showDataAs=\"normal\" baseField=\"0\" baseItem=\"0\"/>");
        }

        // Calculated fields are automatically added as data fields
        for (int ci = 0; ci < calcFields.Count; ci++)
        {
            var cf = calcFields.At(ci);
            var fi = numFields + ci;
            allDataFieldEntries.Add($"<dataField name=\"{Helpers.EscapeXml(cf.Name)}\" fld=\"{Str(fi)}\" subtotal=\"sum\" showDataAs=\"normal\" baseField=\"0\" baseItem=\"0\"/>");
        }

        var dataFieldsXml = $"<dataFields count=\"{Str(allDataFieldEntries.Count)}\">{allDataFieldEntries.JoinText("")}</dataFields>";
        // ── Grand-total attrs ────────────────────────────────────────────────────
        var gtParts = new List<string>
        {
            rowGT ? "" : "rowGrandTotals=\"0\"",
            colGT ? "" : "colGrandTotals=\"0\""
        }.Where(part => !string.IsNullOrEmpty(part)).ToList();
        string gtAttrStr = gtParts.Count != 0 ? " " + gtParts.JoinText(" ") : "";
        var style = Helpers.EscapeXml(pt.Style ?? "PivotStyleMedium9");
        // ── Assemble XMLs ─────────────────────────────────────────────────────────
        var pivotTableXml = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<pivotTableDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" name=\"{Helpers.EscapeXml(pt.Name)}\" cacheId=\"{Str(cacheId)}\" applyNumberFormats=\"0\" applyBorderFormats=\"0\" applyFontFormats=\"0\" applyPatternFormats=\"0\" applyAlignmentFormats=\"0\" applyWidthHeightFormats=\"1\" dataCaption=\"Values\" updatedVersion=\"6\" minRefreshableVersion=\"3\" useAutoFormatting=\"1\" itemPrintTitles=\"1\" createdVersion=\"6\" indent=\"0\" outline=\"1\" outlineData=\"1\" multipleFieldFilters=\"0\"{Str(gtAttrStr)}>\n<location ref=\"{Str(locationRef)}\" firstHeaderRow=\"1\" firstDataRow=\"2\" firstDataCol=\"{Str(firstDataCol)}\"/>\n<pivotFields count=\"{Str(totalFields)}\">{Str(pivotFieldsXml)}</pivotFields>\n{Str(rowFieldsXml)}{Str(rowItemsXml)}{Str(colFieldsXml)}{Str(colItemsXml)}{Str(dataFieldsXml)}\n<pivotTableStyleInfo name=\"{Str(style)}\" showRowHeaders=\"1\" showColHeaders=\"1\" showRowStripes=\"0\" showColStripes=\"0\" showLastColumn=\"1\"/>\n</pivotTableDefinition>";
        var cacheDefXml = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\" refreshedBy=\"ExcelForge\" refreshedDate=\"45000\" createdVersion=\"6\" refreshedVersion=\"6\" minRefreshableVersion=\"3\" recordCount=\"{Str(dataRows.Count)}\" saveData=\"1\">\n<cacheSource type=\"worksheet\"><worksheetSource ref=\"{Str(pt.SourceRef)}\" sheet=\"{Helpers.EscapeXml(pt.SourceSheet)}\"/></cacheSource>\n<cacheFields count=\"{Str(totalFields)}\">{Str(cacheFieldsXml)}</cacheFields>\n</pivotCacheDefinition>";
        var cacheRecordsXml = $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<pivotCacheRecords xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" count=\"{Str(dataRows.Count)}\">{Str(recordsXml)}</pivotCacheRecords>";
        return new PivotBuildResult
        {
            PivotTableXml = pivotTableXml,
            CacheDefXml = cacheDefXml,
            CacheRecordsXml = cacheRecordsXml
        };
    }
}
