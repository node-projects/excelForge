// Corresponds to src/features/ChartBuilder.ts
using static ExcelForge.Conversions;
using static ExcelForge.ChartBuilder;

namespace ExcelForge;

public static partial class ChartBuilder
{
    internal static List<string> COLORS = new List<string>
    {
        "FF4472C4",
        "FFED7D31",
        "FFA5A5A5",
        "FFFFC000",
        "FF5B9BD5",
        "FF70AD47",
        "FF264478",
        "FF9E480E",
        "FF636363",
        "FF997300"
    };
    // ── Color palettes ───────────────────────────────────────────────────────────
    internal static Dictionary<string, List<string>> PALETTES = new Dictionary<string, List<string>>
    {
        ["office"] = new List<string>
        {
            "4472C4",
            "ED7D31",
            "A5A5A5",
            "FFC000",
            "5B9BD5",
            "70AD47",
            "264478",
            "9E480E",
            "636363",
            "997300"
        },
        ["blue"] = new List<string>
        {
            "5B9BD5",
            "8FAADC",
            "B4C7E7",
            "D6DCE4",
            "4472C4",
            "2F5597",
            "1F4E79",
            "002060",
            "00B0F0",
            "0070C0"
        },
        ["orange"] = new List<string>
        {
            "ED7D31",
            "F4B183",
            "F8CBAD",
            "FCE4D6",
            "C55A11",
            "843C0C",
            "BF8F00",
            "806000",
            "FFD966",
            "FFC000"
        },
        ["green"] = new List<string>
        {
            "70AD47",
            "A9D18E",
            "C5E0B4",
            "E2F0D9",
            "548235",
            "375623",
            "92D050",
            "00B050",
            "00B0F0",
            "00FF00"
        },
        ["red"] = new List<string>
        {
            "FF0000",
            "FF6161",
            "FF9F9F",
            "FFD2D2",
            "C00000",
            "8B0000",
            "FFC000",
            "FF6600",
            "FF3300",
            "CC0000"
        },
        ["purple"] = new List<string>
        {
            "7030A0",
            "9B59B6",
            "BB8FCE",
            "D7BDE2",
            "5B2C6F",
            "4A235A",
            "8E44AD",
            "6C3483",
            "A569BD",
            "D2B4DE"
        },
        ["teal"] = new List<string>
        {
            "00B0F0",
            "00BCD4",
            "26C6DA",
            "80DEEA",
            "0097A7",
            "006064",
            "009688",
            "00796B",
            "4DB6AC",
            "80CBC4"
        },
        ["gray"] = new List<string>
        {
            "595959",
            "808080",
            "A6A6A6",
            "D9D9D9",
            "404040",
            "262626",
            "BFBFBF",
            "F2F2F2",
            "7F7F7F",
            "C0C0C0"
        },
        ["gold"] = new List<string>
        {
            "FFC000",
            "FFD966",
            "FFE699",
            "FFF2CC",
            "BF8F00",
            "806000",
            "ED7D31",
            "F4B183",
            "DBA13A",
            "C09100"
        },
        ["blueWarm"] = new List<string>
        {
            "4472C4",
            "5B9BD5",
            "9DC3E6",
            "BDD7EE",
            "DEEBF7",
            "2E75B6",
            "1F4E79",
            "2F5597",
            "8FAADC",
            "D6DCE4"
        },
        ["blueGreen"] = new List<string>
        {
            "00B0F0",
            "00B050",
            "70AD47",
            "5B9BD5",
            "4472C4",
            "2E75B6",
            "548235",
            "00B0F0",
            "009688",
            "00796B"
        },
        ["greenYellow"] = new List<string>
        {
            "70AD47",
            "92D050",
            "C9E265",
            "FFD966",
            "FFC000",
            "548235",
            "BF8F00",
            "A9D18E",
            "E2F0D9",
            "C5E0B4"
        },
        ["redOrange"] = new List<string>
        {
            "FF0000",
            "ED7D31",
            "FFC000",
            "FF6600",
            "C00000",
            "843C0C",
            "BF8F00",
            "FF3300",
            "F4B183",
            "FFD966"
        },
        ["redViolet"] = new List<string>
        {
            "FF0000",
            "7030A0",
            "ED7D31",
            "C00000",
            "5B2C6F",
            "843C0C",
            "FF6161",
            "9B59B6",
            "F4B183",
            "BB8FCE"
        },
        ["yellowOrange"] = new List<string>
        {
            "FFC000",
            "ED7D31",
            "FFD966",
            "F4B183",
            "BF8F00",
            "C55A11",
            "FFE699",
            "F8CBAD",
            "806000",
            "843C0C"
        },
        ["slipstream"] = new List<string>
        {
            "4472C4",
            "ED7D31",
            "A5A5A5",
            "FFC000",
            "5B9BD5",
            "70AD47",
            "255E91",
            "9E480E",
            "636363",
            "997300"
        },
        ["marquee"] = new List<string>
        {
            "ED7D31",
            "4472C4",
            "70AD47",
            "FFC000",
            "5B9BD5",
            "A5A5A5",
            "264478",
            "9E480E",
            "636363",
            "997300"
        },
        ["aspect"] = new List<string>
        {
            "5B9BD5",
            "4472C4",
            "ED7D31",
            "FFC000",
            "70AD47",
            "A5A5A5",
            "9E480E",
            "264478",
            "636363",
            "997300"
        }
    };
    // ── Modern style → <c:style val="N"/> mapping ────────────────────────────────
    internal static Dictionary<string, int> MODERN_STYLE_MAP = new Dictionary<string, int>
    {
        ["colorful1"] = 102,
        ["colorful2"] = 103,
        ["colorful3"] = 104,
        ["colorful4"] = 105,
        ["monochromatic1"] = 201,
        ["monochromatic2"] = 202,
        ["monochromatic3"] = 203,
        ["monochromatic4"] = 204,
        ["monochromatic5"] = 205,
        ["monochromatic6"] = 206,
        ["monochromatic7"] = 207,
        ["monochromatic8"] = 208,
        ["monochromatic9"] = 209,
        ["monochromatic10"] = 210,
        ["monochromatic11"] = 211,
        ["monochromatic12"] = 212
    };
    internal static string SpPr(string color, ChartSeries series = null)
    {
        var aNs = " xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
        var hex = color.ReplaceMatch(Rx("^FF", ""), "");
        string fill = default;
        if (series?.FillType == "gradient" && (series.GradientStops?.Count ?? 0) != 0)
        {
            var stops = series.GradientStops.Select((s) => $"<a:gs pos=\"{Str(s.Pos * 1000)}\"><a:srgbClr val=\"{s.Color.ReplaceMatch(Rx("^FF", ""), "").ReplaceMatch(Rx("^#", ""), "")}\"/></a:gs>").JoinText("");
            fill = $"<a:gradFill><a:gsLst>{Str(stops)}</a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>";
        }
        else
        {
            fill = $"<a:solidFill><a:srgbClr val=\"{Str(hex)}\"/></a:solidFill>";
        }

        string lnWidth = IsNonzero(series?.LineWidth) ? $" w=\"{Str(Round(series.LineWidth.Value * 12700))}\"" : "";
        string ln = !string.IsNullOrEmpty(lnWidth) ? $"<a:ln{Str(lnWidth)}><a:solidFill><a:srgbClr val=\"{Str(hex)}\"/></a:solidFill></a:ln>" : "";
        return $"<c:spPr{Str(aNs)}>{Str(fill)}{Str(ln)}</c:spPr>";
    }

    internal static string SpPrSimple(string color)
    {
        return $"<c:spPr><a:solidFill xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:srgbClr val=\"{color.ReplaceMatch(Rx("^FF", ""), "")}\"/></a:solidFill></c:spPr>";
    }

    internal static string DataLabelsXml(ChartDataLabels dl)
    {
        if (dl == null)
            return "";
        // Schema order: numFmt, spPr, txPr, dLblPos, showLegendKey, showVal, showCatName, showSerName, showPercent, showBubbleSize
        var parts = new List<string>
        {
            !string.IsNullOrEmpty(dl.NumFmt) ? $"<c:numFmt formatCode=\"{Helpers.EscapeXml(dl.NumFmt)}\" sourceLinked=\"0\"/>" : "",
            !string.IsNullOrEmpty(dl.Position) ? $"<c:dLblPos val=\"{Str(dl.Position)}\"/>" : "",
            "<c:showLegendKey val=\"0\"/>",
            $"<c:showVal val=\"{Str(dl.ShowValue == true ? "1" : "0")}\"/>",
            $"<c:showCatName val=\"{Str(dl.ShowCategory == true ? "1" : "0")}\"/>",
            $"<c:showSerName val=\"{Str(dl.ShowSeriesName == true ? "1" : "0")}\"/>",
            $"<c:showPercent val=\"{Str(dl.ShowPercent == true ? "1" : "0")}\"/>"};
        return $"<c:dLbls>{parts.JoinText("")}</c:dLbls>";
    }

    internal static string SeriesXml(string type, List<ChartSeries> series, int idx, List<string> palette = null)
    {
        return series.Select((s, i) =>
        {
            string color = !string.IsNullOrEmpty(s.Color) ? (s.Color.StartsWith("#") ? "FF" + s.Color.SliceRange(1) : s.Color) : (palette != null ? "FF" + palette.At(i % palette.Count) : COLORS.At(i % COLORS.Count));
            string catXml = !string.IsNullOrEmpty(s.Categories) ? $"<c:cat><c:strRef><c:f>{Helpers.EscapeXml(s.Categories)}</c:f></c:strRef></c:cat>" : "";
            var valXml = $"<c:val><c:numRef><c:f>{Helpers.EscapeXml(s.Values)}</c:f></c:numRef></c:val>";
            string nameXml = !string.IsNullOrEmpty(s.Name) ? $"<c:tx><c:strRef><c:f>\"{Helpers.EscapeXml(s.Name)}\"</c:f></c:strRef></c:tx>" : "";
            string marker = type.StartsWith("line") || type == "scatter" ? "<c:marker><c:symbol val=\"none\"/></c:marker>" : "";
            var dlXml = DataLabelsXml(s.DataLabels);
            return $"<c:ser><c:idx val=\"{Str(i)}\"/><c:order val=\"{Str(i)}\"/>{Str(nameXml)}{SpPr(color, s)}{Str(marker)}{Str(dlXml)}{Str(catXml)}{Str(valXml)}</c:ser>";
        }).JoinText("");
    }

    internal static string AxisXml(int id, int crossId, ChartAxis axis = null, bool delete_ = false)
    {
        if (delete_)
            return $"<c:valAx><c:axId val=\"{Str(id)}\"/><c:scaling><c:orientation val=\"minMax\"/></c:scaling><c:delete val=\"1\"/><c:axPos val=\"b\"/><c:crossAx val=\"{Str(crossId)}\"/></c:valAx>";
        string title = !string.IsNullOrEmpty(axis?.Title) ? $"<c:title><c:tx><c:rich><a:bodyPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/><a:p xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:r><a:t>{Helpers.EscapeXml(axis.Title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>" : "";
        var minMax = new List<string>
        {
            axis?.Min != null ? $"<c:min val=\"{Str(axis.Min)}\"/>" : "",
            axis?.Max != null ? $"<c:max val=\"{Str(axis.Max)}\"/>" : ""
        }.JoinText("");
        string numFmt = !string.IsNullOrEmpty(axis?.NumFmt) ? $"<c:numFmt formatCode=\"{Helpers.EscapeXml(axis.NumFmt)}\" sourceLinked=\"0\"/>" : "";
        string gridLines = axis?.GridLines != false ? "<c:majorGridlines/>" : "";
        return $"<c:valAx>\n  <c:axId val=\"{Str(id)}\"/>\n  <c:scaling><c:orientation val=\"minMax\"/>{Str(minMax)}</c:scaling>\n  <c:delete val=\"0\"/>\n  <c:axPos val=\"l\"/>\n  {Str(gridLines)}{Str(title)}{Str(numFmt)}\n  <c:crossAx val=\"{Str(crossId)}\"/>\n</c:valAx>";
    }

    internal static string CatAxisXml(int id, int crossId, ChartAxis axis = null)
    {
        string title = !string.IsNullOrEmpty(axis?.Title) ? $"<c:title><c:tx><c:rich><a:bodyPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/><a:p xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:r><a:t>{Helpers.EscapeXml(axis.Title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>" : "";
        string gridLines = axis?.GridLines == true ? "<c:majorGridlines/>" : "";
        return $"<c:catAx>\n  <c:axId val=\"{Str(id)}\"/>\n  <c:scaling><c:orientation val=\"minMax\"/></c:scaling>\n  <c:delete val=\"0\"/>\n  <c:axPos val=\"b\"/>\n  {Str(gridLines)}{Str(title)}\n  <c:crossAx val=\"{Str(crossId)}\"/>\n</c:catAx>";
    }

    internal static string LegendXml(ChartLegend legend)
    {
        if (legend?.Visible == false)
            return "";
        string raw = legend?.Position ?? "b";
        // Normalize long form to short form for OOXML compliance
        Dictionary<string, string> posMap = new Dictionary<string, string>
        {
            ["bottom"] = "b",
            ["top"] = "t",
            ["left"] = "l",
            ["right"] = "r",
            ["corner"] = "tr"
        };
        var pos = posMap.GetValueOrDefault(raw) ?? raw;
        return $"<c:legend><c:legendPos val=\"{Str(pos)}\"/></c:legend>";
    }

    public static string BuildChartXml(Chart chart)
    {
        var type = chart.Type;
        var series = chart.Series;
        List<string> palette = !string.IsNullOrEmpty(chart.ColorPalette) ? PALETTES.GetValueOrDefault(chart.ColorPalette) : null;
        string title = !string.IsNullOrEmpty(chart.Title) ? $"<c:title><c:tx><c:rich>\n    <a:bodyPr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>\n    <a:p xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">\n      <a:r><a:t>{Helpers.EscapeXml(chart.Title)}</a:t></a:r>\n    </a:p>\n  </c:rich></c:tx><c:overlay val=\"0\"/></c:title>" : "";
        string varyColors = chart.VaryColors == true ? "<c:varyColors val=\"1\"/>" : "";
        var globalDL = DataLabelsXml(chart.DataLabels);
        var plotXml = "";
        var isPie = type == "pie" || type == "doughnut";
        var isBar = type.StartsWith("bar") || type.StartsWith("column");
        var isLine = type.StartsWith("line");
        var isScatter = type.StartsWith("scatter") || type == "bubble";
        var isArea = type.StartsWith("area");
        var isRadar = type.StartsWith("radar");
        var isStock = type == "stock";
        var grouping = chart.Grouping ?? (type.EndsWith("Stacked100") ? "percentStacked" : (type.EndsWith("Stacked") ? "stacked" : (isBar ? "clustered" : (isLine || isArea ? "standard" : null))));
        if (isPie)
        {
            string tag = type == "doughnut" ? "doughnutChart" : "pieChart";
            string hole = type == "doughnut" ? "<c:holeSize val=\"50\"/>" : "";
            plotXml = $"<c:{Str(tag)}>{Str(varyColors)}{SeriesXml(type, series, 0, palette)}{Str(globalDL)}{Str(hole)}</c:{Str(tag)}>";
        }
        else if (isBar)
        {
            string barDir = type.StartsWith("bar") ? "bar" : "col";
            plotXml = $"<c:barChart>\n  <c:barDir val=\"{Str(barDir)}\"/>\n  {Str(!string.IsNullOrEmpty(grouping) ? $"<c:grouping val=\"{Str(grouping)}\"/>" : "")}\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:barChart>";
        }
        else if (isLine)
        {
            plotXml = $"<c:lineChart>\n  {Str(!string.IsNullOrEmpty(grouping) ? $"<c:grouping val=\"{Str(grouping)}\"/>" : "")}\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:lineChart>";
        }
        else if (isScatter)
        {
            plotXml = $"<c:scatterChart>\n  <c:scatterStyle val=\"{Str(type == "scatterSmooth" ? "smoothMarker" : "marker")}\"/>\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:scatterChart>";
        }
        else if (isArea)
        {
            plotXml = $"<c:areaChart>\n  {Str(!string.IsNullOrEmpty(grouping) ? $"<c:grouping val=\"{Str(grouping)}\"/>" : "")}\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:areaChart>";
        }
        else if (isRadar)
        {
            plotXml = $"<c:radarChart>\n  <c:radarStyle val=\"{Str(type == "radarFilled" ? "filled" : "marker")}\"/>\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:radarChart>";
        }
        else
        {
            // fallback bar
            plotXml = $"<c:barChart>\n  <c:barDir val=\"col\"/>\n  <c:grouping val=\"clustered\"/>\n  {Str(varyColors)}\n  {SeriesXml(type, series, 0, palette)}\n  {Str(globalDL)}\n  <c:axId val=\"1\"/><c:axId val=\"2\"/>\n</c:barChart>";
        }

        var needsAxes = !isPie;
        string axesXml = needsAxes ? CatAxisXml(1, 2, chart.XAxis) + AxisXml(2, 1, chart.YAxis) : "";
        var legXml = LegendXml(chart.Legend ?? "b");
        // Determine style: modern styles > 48 are not valid in c:style, cap at 48
        int? styleVal = !string.IsNullOrEmpty(chart.ModernStyle) ? Math.Min(MODERN_STYLE_MAP.GetValueOrDefault(chart.ModernStyle), 48) : chart.Style;
        string styleXml = (styleVal ?? 0) != 0 ? $"<c:style val=\"{Str(styleVal)}\"/>" : "";
        // Chart-area shape properties (fill, shadow, rounded corners)
        var chartAreaSpPr = "";
        if ((!string.IsNullOrEmpty(chart.ChartFill)) || chart.Shadow == true)
        {
            string fillXml = chart.ChartFill == "gradient" ? "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:schemeClr val=\"lt1\"/></a:gs><a:gs pos=\"100000\"><a:schemeClr val=\"bg1\"><a:lumMod val=\"85000\"/></a:schemeClr></a:gs></a:gsLst><a:lin ang=\"5400000\" scaled=\"0\"/></a:gradFill>" : (chart.ChartFill == "white" ? "<a:solidFill><a:srgbClr val=\"FFFFFF\"/></a:solidFill>" : (chart.ChartFill == "none" ? "<a:noFill/>" : ""));
            string shadowXml = chart.Shadow == true ? "<a:effectLst><a:outerShdw blurRad=\"50800\" dist=\"38100\" dir=\"5400000\" algn=\"t\" rotWithShape=\"0\"><a:srgbClr val=\"000000\"><a:alpha val=\"40000\"/></a:srgbClr></a:outerShdw></a:effectLst>" : "";
            chartAreaSpPr = $"<c:spPr>{Str(fillXml)}{Str(shadowXml)}</c:spPr>";
        }

        string roundedXml = chart.RoundedCorners == true ? "<c:roundedCorners val=\"1\"/>" : "";
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"\n  xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"\n  xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">\n{Str(roundedXml)}\n{Str(styleXml)}\n<c:chart>\n  {Str(title)}\n  <c:autoTitleDeleted val=\"{Str(!string.IsNullOrEmpty(chart.Title) ? "0" : "1")}\"/>\n  <c:plotArea>\n    {Str(plotXml)}\n    {Str(axesXml)}\n  </c:plotArea>\n  {Str(legXml)}\n  <c:plotVisOnly val=\"1\"/>\n</c:chart>\n{Str(chartAreaSpPr)}\n</c:chartSpace>";
    }

    // ── Chart Template Support (.crtx) ──────────────────────────────────────────
    /*
     * Create a chart template (.crtx) binary from a Chart config.
     * A .crtx file is an OPC (ZIP) package containing a chart definition.
     */
    public static ChartTemplate SaveChartTemplate(Chart chart)
    {
        return new ChartTemplate
        {
            Type = chart.Type,
            Style = chart.Style,
            ModernStyle = chart.ModernStyle,
            ColorPalette = chart.ColorPalette,
            Legend = chart.Legend,
            XAxis = chart.XAxis,
            YAxis = chart.YAxis,
            DataLabels = chart.DataLabels,
            ChartFill = chart.ChartFill,
            RoundedCorners = chart.RoundedCorners,
            Shadow = chart.Shadow,
            VaryColors = chart.VaryColors,
            Grouping = chart.Grouping
        };
    }

    /*
     * Apply a chart template to a partial chart definition.
     * The template provides defaults that the chart can override.
     */
    public static Chart ApplyChartTemplate(ChartTemplate template, Chart chart)
    {
        return new Chart
        {
            Type = chart.Type ?? template.Type,
            Title = chart.Title,
            Series = chart.Series,
            From = chart.From,
            To = chart.To,
            XAxis = chart.XAxis ?? template.XAxis,
            YAxis = chart.YAxis ?? template.YAxis,
            Legend = chart.Legend ?? template.Legend,
            Style = chart.Style ?? template.Style,
            ModernStyle = chart.ModernStyle ?? template.ModernStyle,
            ColorPalette = chart.ColorPalette ?? template.ColorPalette,
            DataLabels = chart.DataLabels ?? template.DataLabels,
            ChartFill = chart.ChartFill ?? template.ChartFill,
            RoundedCorners = chart.RoundedCorners ?? template.RoundedCorners,
            Shadow = chart.Shadow ?? template.Shadow,
            VaryColors = chart.VaryColors ?? template.VaryColors,
            Grouping = chart.Grouping ?? template.Grouping
        };
    }

    /* Serialize a chart template to JSON for saving/loading */
    public static string SerializeChartTemplate(ChartTemplate template)
    {
        return Json(template);
    }

    /* Deserialize a chart template from JSON */
    public static ChartTemplate DeserializeChartTemplate(string json)
    {
        return ParseJson<ChartTemplate>(json);
    }
}
