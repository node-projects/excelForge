// Corresponds to src/core/types.ts
using static ExcelForge.Conversions;

namespace ExcelForge;

public static class BorderStyle
{
    public const string Thin = "thin";
    public const string Medium = "medium";
    public const string Thick = "thick";
    public const string Dashed = "dashed";
    public const string Dotted = "dotted";
    public const string Double = "double";
    public const string Hair = "hair";
    public const string MediumDashed = "mediumDashed";
    public const string DashDot = "dashDot";
    public const string MediumDashDot = "mediumDashDot";
    public const string DashDotDot = "dashDotDot";
    public const string MediumDashDotDot = "mediumDashDotDot";
    public const string SlantDashDot = "slantDashDot";
}

public record BorderSide
{
    public string Style { get; set; }
    public string Color { get; set; }
}

public record Border
{
    public BorderSide Left { get; set; }
    public BorderSide Right { get; set; }
    public BorderSide Top { get; set; }
    public BorderSide Bottom { get; set; }
    public BorderSide Diagonal { get; set; }
    public bool? DiagonalUp { get; set; }
    public bool? DiagonalDown { get; set; }
}

// ─── Font ─────────────────────────────────────────────────────────────────────
public record Font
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

public static class FillPattern
{
    public const string Solid = "solid";
    public const string None = "none";
    public const string Gray125 = "gray125";
    public const string Gray0625 = "gray0625";
    public const string DarkGray = "darkGray";
    public const string MediumGray = "mediumGray";
    public const string LightGray = "lightGray";
    public const string DarkHorizontal = "darkHorizontal";
    public const string DarkVertical = "darkVertical";
    public const string DarkDown = "darkDown";
    public const string DarkUp = "darkUp";
    public const string DarkGrid = "darkGrid";
    public const string DarkTrellis = "darkTrellis";
    public const string LightHorizontal = "lightHorizontal";
    public const string LightVertical = "lightVertical";
    public const string LightDown = "lightDown";
    public const string LightUp = "lightUp";
    public const string LightGrid = "lightGrid";
    public const string LightTrellis = "lightTrellis";
}

public record PatternFill : Fill
{
    public string Pattern { get; set; }
    public string FgColor { get; set; }
    public string BgColor { get; set; }
}

public static class GradientType
{
    public const string Linear = "linear";
    public const string Path = "path";
}

public record GradientStop
{
    public double Position { get; set; }
    public string Color { get; set; }
}

public record GradientFill : Fill
{
    public string GradientType { get; set; }
    public double? Degree { get; set; }
    public double? Left { get; set; }
    public double? Right { get; set; }
    public double? Top { get; set; }
    public double? Bottom { get; set; }
    public List<GradientStop> Stops { get; set; }
}

public static class HorizontalAlign
{
    public const string General = "general";
    public const string Left = "left";
    public const string Center = "center";
    public const string Right = "right";
    public const string Fill = "fill";
    public const string Justify = "justify";
    public const string CenterContinuous = "centerContinuous";
    public const string Distributed = "distributed";
}

public static class VerticalAlign
{
    public const string Top = "top";
    public const string Center = "center";
    public const string Bottom = "bottom";
    public const string Justify = "justify";
    public const string Distributed = "distributed";
}

public record Alignment
{
    public string Horizontal { get; set; }
    public string Vertical { get; set; }
    public bool? WrapText { get; set; }
    public bool? ShrinkToFit { get; set; }
    public double? TextRotation { get; set; }
    public int? Indent { get; set; }
    public int? ReadingOrder { get; set; }
}

// ─── Number Format ────────────────────────────────────────────────────────────
public record NumberFormat
{
    /* Custom format string, e.g. '#,##0.00' */
    public string FormatCode { get; set; }
}

// ─── Cell Style ───────────────────────────────────────────────────────────────
public record CellStyle
{
    public Font Font { get; set; }
    public Fill Fill { get; set; }
    public Border Border { get; set; }
    public Alignment Alignment { get; set; }
    public NumberFormat NumberFormat { get; set; }
    /* Built-in number format ID (0-49 range) */
    public int? NumFmtId { get; set; }
    public bool? Locked { get; set; }
    public bool? Hidden { get; set; }
    /* Reference to a named style xfId (from StyleRegistry.registerNamedStyle) */
    public int? NamedStyleId { get; set; }
}

/* Sentinel object that represents an Excel error value in a cell */
public static class ErrorValue
{
    public const string Null = "#NULL!";
    public const string Div0 = "#DIV/0!";
    public const string Value = "#VALUE!";
    public const string Ref = "#REF!";
    public const string Name = "#NAME?";
    public const string Num = "#NUM!";
    public const string NA = "#N/A";
    public const string GettingData = "#GETTING_DATA";
}

public class CellError
{
    public string Error { get; set; }

    public CellError(string error)
    {
        Error = error;
    }

    public override string ToString()
    {
        return Error;
    }

    public static readonly CellError NULL = new CellError("#NULL!");
    public static readonly CellError DIV0 = new CellError("#DIV/0!");
    public static readonly CellError VALUE = new CellError("#VALUE!");
    public static readonly CellError REF = new CellError("#REF!");
    public static readonly CellError NAME = new CellError("#NAME?");
    public static readonly CellError NUM = new CellError("#NUM!");
    public static readonly CellError NA = new CellError("#N/A");
    public static readonly CellError GETTING = new CellError("#GETTING_DATA");
}

// ─── Rich Text ────────────────────────────────────────────────────────────────
public record RichTextRun
{
    public string Text { get; set; }
    public Font Font { get; set; }
}

// ─── Cell ─────────────────────────────────────────────────────────────────────
public abstract record CellValue
{
    private CellValue()
    {
    }

    public sealed record Text(string Value) : CellValue;
    public sealed record Number(double Value) : CellValue;
    public sealed record Boolean(bool Value) : CellValue;
    public sealed record Date(DateTime Value) : CellValue;
    public sealed record Error(CellError Value) : CellValue;
    public static implicit operator CellValue(string value) => value is null ? null : new Text(value);
    public static implicit operator CellValue(double value) => new Number(value);
    public static implicit operator CellValue(bool value) => new Boolean(value);
    public static implicit operator CellValue(DateTime value) => new Date(value);
    public static implicit operator CellValue(CellError value) => value is null ? null : new Error(value);
    internal static bool IsTrue(CellValue value) => value switch
    {
        null => false,
        Text t => !string.IsNullOrEmpty(t.Value),
        Number n => Conversions.IsNonzero(n.Value),
        Boolean b => b.Value,
        _ => true
    };

    public sealed override string ToString() => this switch
    {
        Text t => t.Value,
        Number n => Conversions.Str(n.Value),
        Boolean b => b.Value ? "true" : "false",
        Date d => Conversions.Str(d.Value),
        Error e => e.Value.Error,
        _ => throw new InvalidOperationException()
    };
}

public record Cell
{
    public CellValue Value { get; set; }
    public string Formula { get; set; }
    public string ArrayFormula { get; set; }
    public string ArrayFormulaRef { get; set; }
    public bool CalculateCell { get; set; }
    public bool AlwaysCalculateArray { get; set; }
    public List<RichTextRun> RichText { get; set; }
    public CellStyle Style { get; set; }
    public Comment Comment { get; set; }
    public Hyperlink Hyperlink { get; set; }
    /* Data validation rule on this cell */
    public DataValidation Validation { get; set; }

    internal long? _sharedIdx;
    internal string _sharedRef;
    internal bool _dynamic;
}

// ─── Comment ──────────────────────────────────────────────────────────────────
public record Comment
{
    public string Text { get; set; }
    public string Author { get; set; }
    /* Rich-text runs for formatted comments (overrides plain text) */
    public List<RichTextRun> RichText { get; set; }
}

// ─── Hyperlink ────────────────────────────────────────────────────────────────
public record Hyperlink
{
    public string Href { get; set; }
    public string Tooltip { get; set; }
}

public static class ValidationOperator
{
    public const string Between = "between";
    public const string NotBetween = "notBetween";
    public const string Equal = "equal";
    public const string NotEqual = "notEqual";
    public const string LessThan = "lessThan";
    public const string LessThanOrEqual = "lessThanOrEqual";
    public const string GreaterThan = "greaterThan";
    public const string GreaterThanOrEqual = "greaterThanOrEqual";
}

public static class ValidationType
{
    public const string Whole = "whole";
    public const string Decimal = "decimal";
    public const string List = "list";
    public const string Date = "date";
    public const string Time = "time";
    public const string TextLength = "textLength";
    public const string Custom = "custom";
}

public record DataValidation
{
    public string Type { get; set; }
    public string Operator { get; set; }
    public string Formula1 { get; set; }
    public string Formula2 { get; set; }
    /* Comma-separated list of values for 'list' type */
    public List<string> List { get; set; }
    public bool? ShowDropDown { get; set; }
    public bool? ShowErrorAlert { get; set; }
    public string ErrorTitle { get; set; }
    public string Error { get; set; }
    public bool? ShowInputMessage { get; set; }
    public string PromptTitle { get; set; }
    public string Prompt { get; set; }
    public bool? AllowBlank { get; set; }
}

// ─── Merge ────────────────────────────────────────────────────────────────────
public record MergeRange
{
    public int StartRow { get; set; }
    public int StartCol { get; set; }
    public int EndRow { get; set; }
    public int EndCol { get; set; }
}

public static class ImageFormat
{
    public const string Png = "png";
    public const string Jpeg = "jpeg";
    public const string Gif = "gif";
    public const string Emf = "emf";
    public const string Wmf = "wmf";
    public const string Tiff = "tiff";
    public const string Svg = "svg";
    public const string Ico = "ico";
    public const string Webp = "webp";
    public const string Bmp = "bmp";
}

public record ImagePosition
{
    public int Col { get; set; }
    public int Row { get; set; }
    public int? ColOff { get; set; }
    public int? RowOff { get; set; }
}

public record Image
{
    public byte[] Data { get; set; }
    public string Format { get; set; }
    /* Cell-anchored position (required unless position is given) */
    public ImagePosition From { get; set; }
    public ImagePosition To { get; set; }
    /* Absolute position in pixels — produces xdr:absoluteAnchor (no cell reference) */
    public Point Position { get; set; }
    /* Size in pixels (used with oneCellAnchor or absoluteAnchor) */
    public double? Width { get; set; }
    public double? Height { get; set; }
    public string AltText { get; set; }
}

// ─── Cell Image (In-Cell Picture) ─────────────────────────────────────────────
public record CellImage
{
    /* Raw image bytes or base64 string */
    public byte[] Data { get; set; }
    /* Image format */
    public string Format { get; set; }
    /* Cell reference, e.g. "B2" */
    public string Cell { get; set; }
    /* Alt text for accessibility */
    public string AltText { get; set; }
}

public static class ChartType
{
    public const string Bar = "bar";
    public const string BarStacked = "barStacked";
    public const string BarStacked100 = "barStacked100";
    public const string Column = "column";
    public const string ColumnStacked = "columnStacked";
    public const string ColumnStacked100 = "columnStacked100";
    public const string Line = "line";
    public const string LineStacked = "lineStacked";
    public const string LineMarker = "lineMarker";
    public const string Area = "area";
    public const string AreaStacked = "areaStacked";
    public const string Pie = "pie";
    public const string Doughnut = "doughnut";
    public const string Scatter = "scatter";
    public const string ScatterSmooth = "scatterSmooth";
    public const string Bubble = "bubble";
    public const string Radar = "radar";
    public const string RadarFilled = "radarFilled";
    public const string Stock = "stock";
}

public record ChartSeries
{
    public string Name { get; set; }
    /* Sheet ref like "Sheet1!$A$2:$A$10" */
    public string Values { get; set; }
    /* Category ref */
    public string Categories { get; set; }
    public string Color { get; set; }
    /* Data labels for this series */
    public ChartDataLabels DataLabels { get; set; }
    /* Line/border width in pt */
    public double? LineWidth { get; set; }
    /* Fill: 'gradient' for gradient fill */
    public string FillType { get; set; }
    /* Gradient stops [{pos:0,color:'FF4472C4'},{pos:100,color:'FFB4C7E7'}] */
    public List<GradientStopInfo> GradientStops { get; set; }
}

public record ChartDataLabels
{
    public bool? ShowValue { get; set; }
    public bool? ShowCategory { get; set; }
    public bool? ShowPercent { get; set; }
    public bool? ShowSeriesName { get; set; }
    public string Position { get; set; }
    public string NumFmt { get; set; }
}

public record ChartAxis
{
    public string Title { get; set; }
    public int? Min { get; set; }
    public int? Max { get; set; }
    public bool? GridLines { get; set; }
    public string NumFmt { get; set; }
}

public record ChartPosition
{
    public int Col { get; set; }
    public int Row { get; set; }
    public int? ColOff { get; set; }
    public int? RowOff { get; set; }
}

public record Chart
{
    public string Type { get; set; }
    public string Title { get; set; }
    public List<ChartSeries> Series { get; set; }
    public ChartPosition From { get; set; }
    public ChartPosition To { get; set; }
    public ChartAxis XAxis { get; set; }
    public ChartAxis YAxis { get; set; }
    public ChartLegend Legend { get; set; }
    public int? Style { get; set; }
    public bool? VaryColors { get; set; }
    public string Grouping { get; set; }
    /* Modern chart style name (Excel 2019+) */
    public string ModernStyle { get; set; }
    /* Theme color palette */
    public string ColorPalette { get; set; }
    /* Global data labels (applies to all series without their own) */
    public ChartDataLabels DataLabels { get; set; }
    /* Chart-level fill */
    public string ChartFill { get; set; }
    /* Rounded corners */
    public bool? RoundedCorners { get; set; }
    /* Drop shadow on chart area */
    public bool? Shadow { get; set; }
}

/* Chart template that can be saved/loaded as .crtx */
public static class ChartModernStyle
{
    public const string Colorful1 = "colorful1";
    public const string Colorful2 = "colorful2";
    public const string Colorful3 = "colorful3";
    public const string Colorful4 = "colorful4";
    public const string Monochromatic1 = "monochromatic1";
    public const string Monochromatic2 = "monochromatic2";
    public const string Monochromatic3 = "monochromatic3";
    public const string Monochromatic4 = "monochromatic4";
    public const string Monochromatic5 = "monochromatic5";
    public const string Monochromatic6 = "monochromatic6";
    public const string Monochromatic7 = "monochromatic7";
    public const string Monochromatic8 = "monochromatic8";
    public const string Monochromatic9 = "monochromatic9";
    public const string Monochromatic10 = "monochromatic10";
    public const string Monochromatic11 = "monochromatic11";
    public const string Monochromatic12 = "monochromatic12";
}

public static class ChartColorPalette
{
    public const string Office = "office";
    public const string Blue = "blue";
    public const string Orange = "orange";
    public const string Green = "green";
    public const string Red = "red";
    public const string Purple = "purple";
    public const string Teal = "teal";
    public const string Gray = "gray";
    public const string Gold = "gold";
    public const string BlueWarm = "blueWarm";
    public const string BlueGreen = "blueGreen";
    public const string GreenYellow = "greenYellow";
    public const string RedOrange = "redOrange";
    public const string RedViolet = "redViolet";
    public const string YellowOrange = "yellowOrange";
    public const string Slipstream = "slipstream";
    public const string Marquee = "marquee";
    public const string Aspect = "aspect";
}

public record ChartTemplate
{
    public string Type { get; set; }
    public int? Style { get; set; }
    public string ModernStyle { get; set; }
    public string ColorPalette { get; set; }
    public ChartLegend Legend { get; set; }
    public ChartAxis XAxis { get; set; }
    public ChartAxis YAxis { get; set; }
    public ChartDataLabels DataLabels { get; set; }
    public string ChartFill { get; set; }
    public bool? RoundedCorners { get; set; }
    public bool? Shadow { get; set; }
    public bool? VaryColors { get; set; }
    public string Grouping { get; set; }
}

public static class CFType
{
    public const string CellIs = "cellIs";
    public const string ContainsText = "containsText";
    public const string NotContainsText = "notContainsText";
    public const string BeginsWith = "beginsWith";
    public const string EndsWith = "endsWith";
    public const string Expression = "expression";
    public const string ColorScale = "colorScale";
    public const string DataBar = "dataBar";
    public const string IconSet = "iconSet";
    public const string Top10 = "top10";
    public const string AboveAverage = "aboveAverage";
    public const string DuplicateValues = "duplicateValues";
    public const string UniqueValues = "uniqueValues";
    public const string ContainsBlanks = "containsBlanks";
    public const string NotContainsBlanks = "notContainsBlanks";
    public const string ContainsErrors = "containsErrors";
    public const string NotContainsErrors = "notContainsErrors";
    public const string TimePeriod = "timePeriod";
}

public record CFColorScale
{
    public string Type { get; set; }
    public List<CFValue> Cfvo { get; set; }
    public List<string> Color { get; set; }
}

public record CFDataBar
{
    public string Type { get; set; }
    /* Bar fill color (preferred) */
    public string Color { get; set; }
    /* @deprecated use color */
    public string MinColor { get; set; }
    /* @deprecated use color */
    public string MaxColor { get; set; }
    /* cfvo type for min bound (default: 'min') */
    public string MinType { get; set; }
    /* cfvo value for min bound */
    public FilterValue MinVal { get; set; }
    /* cfvo type for max bound (default: 'max') */
    public string MaxType { get; set; }
    /* cfvo value for max bound */
    public FilterValue MaxVal { get; set; }
    public bool? ShowValue { get; set; }
}

public static class IconSet
{
    public const string Set3Arrows = "3Arrows";
    public const string Set3ArrowsGray = "3ArrowsGray";
    public const string Set3Flags = "3Flags";
    public const string Set3TrafficLights1 = "3TrafficLights1";
    public const string Set3TrafficLights2 = "3TrafficLights2";
    public const string Set3Signs = "3Signs";
    public const string Set3Symbols = "3Symbols";
    public const string Set3Symbols2 = "3Symbols2";
    public const string Set4Arrows = "4Arrows";
    public const string Set4ArrowsGray = "4ArrowsGray";
    public const string Set4RedToBlack = "4RedToBlack";
    public const string Set4Rating = "4Rating";
    public const string Set4TrafficLights = "4TrafficLights";
    public const string Set5Arrows = "5Arrows";
    public const string Set5ArrowsGray = "5ArrowsGray";
    public const string Set5Rating = "5Rating";
    public const string Set5Quarters = "5Quarters";
}

public record CFIconSet
{
    public List<CustomIcon> Custom { get; set; }
    public string Type { get; set; }
    public string IconSet { get; set; }
    public List<CFValue> Cfvo { get; set; }
    public bool? ShowValue { get; set; }
    public bool? Reverse { get; set; }
}

public record ConditionalFormat
{
    public string Sqref { get; set; }
    public string Type { get; set; }
    public string Operator { get; set; }
    public string Formula { get; set; }
    public string Formula2 { get; set; }
    public string Text { get; set; }
    public int? Priority { get; set; }
    public CellStyle Style { get; set; }
    public CFColorScale ColorScale { get; set; }
    public CFDataBar DataBar { get; set; }
    public CFIconSet IconSet { get; set; }
    public bool? AboveAverage { get; set; }
    public bool? Percent { get; set; }
    public int? Rank { get; set; }
    public string TimePeriod { get; set; }
}

public static class TableStyle
{
    public const string TableStyleLight1 = "TableStyleLight1";
    public const string TableStyleLight2 = "TableStyleLight2";
    public const string TableStyleLight3 = "TableStyleLight3";
    public const string TableStyleLight4 = "TableStyleLight4";
    public const string TableStyleLight5 = "TableStyleLight5";
    public const string TableStyleLight6 = "TableStyleLight6";
    public const string TableStyleMedium1 = "TableStyleMedium1";
    public const string TableStyleMedium2 = "TableStyleMedium2";
    public const string TableStyleMedium3 = "TableStyleMedium3";
    public const string TableStyleMedium4 = "TableStyleMedium4";
    public const string TableStyleMedium5 = "TableStyleMedium5";
    public const string TableStyleMedium6 = "TableStyleMedium6";
    public const string TableStyleMedium7 = "TableStyleMedium7";
    public const string TableStyleMedium8 = "TableStyleMedium8";
    public const string TableStyleMedium9 = "TableStyleMedium9";
    public const string TableStyleDark1 = "TableStyleDark1";
    public const string TableStyleDark2 = "TableStyleDark2";
    public const string TableStyleDark3 = "TableStyleDark3";
    public const string TableStyleDark4 = "TableStyleDark4";
    public const string TableStyleDark5 = "TableStyleDark5";
    public const string TableStyleDark6 = "TableStyleDark6";
    public const string TableStyleDark7 = "TableStyleDark7";
    public const string TableStyleDark8 = "TableStyleDark8";
    public const string TableStyleDark9 = "TableStyleDark9";
}

public record TableColumn
{
    public string Name { get; set; }
    public string TotalsRowFunction { get; set; }
    public string TotalsRowFormula { get; set; }
    public string TotalsRowLabel { get; set; }
    public bool? FilterButton { get; set; }
    public CellStyle Style { get; set; }
    public string NumFmt { get; set; }
}

public record Table
{
    public string Name { get; set; }
    public string DisplayName { get; set; }
    public string Ref { get; set; }
    public string Style { get; set; }
    public bool? ShowFirstColumn { get; set; }
    public bool? ShowLastColumn { get; set; }
    public bool? ShowRowStripes { get; set; }
    public bool? ShowColumnStripes { get; set; }
    public bool? TotalsRow { get; set; }
    public List<TableColumn> Columns { get; set; }
}

// ─── Named Range ──────────────────────────────────────────────────────────────
public record NamedRange
{
    public string Name { get; set; }
    /* e.g. "Sheet1!$A$1:$D$10" */
    public string Ref { get; set; }
    public string Scope { get; set; }
    public string Comment { get; set; }
}

public static class Orientation
{
    public const string Portrait = "portrait";
    public const string Landscape = "landscape";
}

public record PageSetup
{
    public int? PaperSize { get; set; }
    public string Orientation { get; set; }
    public bool? FitToPage { get; set; }
    public double? FitToWidth { get; set; }
    public double? FitToHeight { get; set; }
    public double? Scale { get; set; }
    public double? HorizontalDpi { get; set; }
    public double? VerticalDpi { get; set; }
    public int? FirstPageNumber { get; set; }
}

public record PageMargins
{
    public double? Left { get; set; }
    public double? Right { get; set; }
    public double? Top { get; set; }
    public double? Bottom { get; set; }
    public double? Header { get; set; }
    public double? Footer { get; set; }
}

// ─── Page Breaks ─────────────────────────────────────────────────────────────
public record PageBreak
{
    /* Row (for rowBreaks) or column (for colBreaks) index, 1-based */
    public int Id { get; set; }
    /* Whether this is a manual break (default true) */
    public bool? Manual { get; set; }
}

// ─── Header/Footer ────────────────────────────────────────────────────────────
public record HeaderFooter
{
    public string OddHeader { get; set; }
    public string OddFooter { get; set; }
    public string EvenHeader { get; set; }
    public string EvenFooter { get; set; }
    public string FirstHeader { get; set; }
    public string FirstFooter { get; set; }
    public bool? DifferentOddEven { get; set; }
    public bool? DifferentFirst { get; set; }
}

// ─── Print Options ────────────────────────────────────────────────────────────
public record PrintOptions
{
    public bool? GridLines { get; set; }
    public bool? GridLinesSet { get; set; }
    public bool? Headings { get; set; }
    public bool? CenterHorizontal { get; set; }
    public bool? CenterVertical { get; set; }
}

// ─── Column / Row ─────────────────────────────────────────────────────────────
public record ColumnDef
{
    public double? Width { get; set; }
    public bool? Hidden { get; set; }
    public int? OutlineLevel { get; set; }
    public bool? Collapsed { get; set; }
    public CellStyle Style { get; set; }
    public bool? BestFit { get; set; }
    public bool? CustomWidth { get; set; }
}

public record RowDef
{
    public double? Height { get; set; }
    public bool? Hidden { get; set; }
    public int? OutlineLevel { get; set; }
    public bool? Collapsed { get; set; }
    public CellStyle Style { get; set; }
    public bool? ThickTop { get; set; }
    public bool? ThickBot { get; set; }
}

// ─── Freeze / Split Pane ──────────────────────────────────────────────────────
public record FreezePane
{
    public int? Col { get; set; }
    public int? Row { get; set; }
}

public record SplitPane
{
    public int? XSplit { get; set; }
    public int? YSplit { get; set; }
    public string TopLeftCell { get; set; }
    public string ActivePane { get; set; }
    public string State { get; set; }
}

// ─── Sheet Protection ─────────────────────────────────────────────────────────
public record SheetProtection
{
    public string Password { get; set; }
    public bool? Sheet { get; set; }
    public bool? SelectLockedCells { get; set; }
    public bool? SelectUnlockedCells { get; set; }
    public bool? FormatCells { get; set; }
    public bool? FormatColumns { get; set; }
    public bool? FormatRows { get; set; }
    public bool? InsertColumns { get; set; }
    public bool? InsertRows { get; set; }
    public bool? InsertHyperlinks { get; set; }
    public bool? DeleteColumns { get; set; }
    public bool? DeleteRows { get; set; }
    public bool? Sort { get; set; }
    public bool? AutoFilter { get; set; }
    public bool? PivotTables { get; set; }
}

// ─── Auto Filter ──────────────────────────────────────────────────────────────
public record AutoFilter
{
    public string Ref { get; set; }
}

// ─── Sheet View ───────────────────────────────────────────────────────────────
public record SheetView
{
    public bool? ShowGridLines { get; set; }
    public bool? ShowRowColHeaders { get; set; }
    public double? ZoomScale { get; set; }
    public bool? RightToLeft { get; set; }
    public bool? TabSelected { get; set; }
    public bool? ShowRuler { get; set; }
    public string View { get; set; }
}

public static class SparklineType
{
    public const string Line = "line";
    public const string Bar = "bar";
    public const string Stacked = "stacked";
}

public record Sparkline
{
    public string Type { get; set; }
    public string DataRange { get; set; }
    public string Location { get; set; }
    public string Color { get; set; }
    public string HighColor { get; set; }
    public string LowColor { get; set; }
    public string FirstColor { get; set; }
    public string LastColor { get; set; }
    public string NegativeColor { get; set; }
    public string MarkersColor { get; set; }
    public bool? ShowMarkers { get; set; }
    public bool? ShowFirst { get; set; }
    public bool? ShowLast { get; set; }
    public bool? ShowHigh { get; set; }
    public bool? ShowLow { get; set; }
    public bool? ShowNegative { get; set; }
    public string MinAxisType { get; set; }
    public string MaxAxisType { get; set; }
    public double? LineWidth { get; set; }
}

public static class PivotFunction
{
    public const string Sum = "sum";
    public const string Count = "count";
    public const string Average = "average";
    public const string Max = "max";
    public const string Min = "min";
    public const string Product = "product";
    public const string CountNums = "countNums";
    public const string StdDev = "stdDev";
    public const string StdDevp = "stdDevp";
    public const string Var = "var";
    public const string Varp = "varp";
}

public record PivotDataField
{
    /* Source field name (must match a column header in the source range) */
    public string Field { get; set; }
    /* Display name shown in the pivot table (defaults to "Sum of <field>") */
    public string Name { get; set; }
    /* Aggregation function (default: 'sum') */
    public string Func { get; set; }
}

public record PivotTable
{
    /* Unique name for the pivot table, e.g. "PivotTable1" */
    public string Name { get; set; }
    /* Name of the sheet containing the source data */
    public string SourceSheet { get; set; }
    /* Source data range including header row, e.g. "A1:D10" */
    public string SourceRef { get; set; }
    /* Cell address of the pivot table's top-left corner, e.g. "F1" */
    public string TargetCell { get; set; }
    /* Field names to display as row labels (in order) */
    public List<string> RowFields { get; set; }
    /* Field names to display as column labels (in order) */
    public List<string> ColFields { get; set; }
    /* Fields to aggregate in the values area */
    public List<PivotDataField> DataFields { get; set; }
    /* Pivot table style name (default: "PivotStyleMedium9") */
    public string Style { get; set; }
    /* Show grand totals for rows (default: true) */
    public bool? RowGrandTotals { get; set; }
    /* Show grand totals for columns (default: true) */
    public bool? ColGrandTotals { get; set; }
    /* Calculated fields with formulas */
    public List<PivotCalculatedField> CalculatedFields { get; set; }
    /* Field grouping (date or numeric) */
    public List<PivotFieldGrouping> FieldGrouping { get; set; }
}

public record PivotCalculatedField
{
    /* Display name */
    public string Name { get; set; }
    /* Formula using field names, e.g. "'Revenue' / 'Units'" */
    public string Formula { get; set; }
}

public record PivotFieldGrouping
{
    /* Source field name to group */
    public string Field { get; set; }
    /* Grouping type */
    public string GroupBy { get; set; }
    /* Start of numeric range */
    public int? Start { get; set; }
    /* End of numeric range */
    public int? End { get; set; }
    /* Interval for numeric grouping */
    public int? Interval { get; set; }
}

public static class FormControlType
{
    public const string Button = "button";
    public const string CheckBox = "checkBox";
    public const string ComboBox = "comboBox";
    public const string ListBox = "listBox";
    public const string OptionButton = "optionButton";
    public const string GroupBox = "groupBox";
    public const string Label = "label";
    public const string ScrollBar = "scrollBar";
    public const string Spinner = "spinner";
    public const string Dialog = "dialog";
}

public record FormControlAnchor
{
    /* 0-based column index */
    public int Col { get; set; }
    /* 0-based row index */
    public int Row { get; set; }
    /* Offset within cell in EMU (default 0) */
    public int? ColOff { get; set; }
    /* Offset within cell in EMU (default 0) */
    public int? RowOff { get; set; }
}

public record FormControl
{
    /* Control type */
    public string Type { get; set; }
    /* Top-left anchor */
    public FormControlAnchor From { get; set; }
    /* Bottom-right anchor (computed from width/height if omitted) */
    public FormControlAnchor To { get; set; }
    /* Width in pixels (used when 'to' is omitted) */
    public double? Width { get; set; }
    /* Height in pixels (used when 'to' is omitted) */
    public double? Height { get; set; }
    /* Display text (button, checkBox, optionButton, groupBox, label) */
    public string Text { get; set; }
    /* Macro name to assign, e.g. "Sheet1.MyMacro" */
    public string Macro { get; set; }
    /* Linked cell reference for value binding, e.g. "$A$1" */
    public string LinkedCell { get; set; }
    /* Input range for list-based controls, e.g. "$B$1:$B$10" */
    public string InputRange { get; set; }
    /* Checked state (checkBox, optionButton) */
    public string Checked { get; set; }
    /* Number of visible dropdown lines (comboBox, default 8) */
    public int? DropLines { get; set; }
    /* Minimum value (scrollBar, spinner) */
    public int? Min { get; set; }
    /* Maximum value (scrollBar, spinner) */
    public int? Max { get; set; }
    /* Small increment / step (scrollBar, spinner) */
    public int? Inc { get; set; }
    /* Large increment / page step (scrollBar only) */
    public int? Page { get; set; }
    /* Current value (scrollBar, spinner) */
    public double? Val { get; set; }
    /* Selection type (listBox) */
    public string SelType { get; set; }
    /* Disable 3D shading effect */
    public bool? NoThreeD { get; set; }
    /* Mark button as the default (Enter) button for dialog sheets */
    public bool? IsDefault { get; set; }
    /* Mark button as dismissing the dialog on click */
    public bool? IsDismiss { get; set; }
    /* Mark button as the Cancel button for dialog sheets */
    public bool? IsCancel { get; set; }
    /* Drop style for combo boxes (e.g. 'Combo') */
    public string DropStyle { get; set; }
    /* Internal: preserved raw VML shape XML for lossless round-trip */
    internal string VmlShapeXml { get; set; }
    /* Internal: preserved raw ctrlProp XML for lossless round-trip */
    internal string CtrlPropXml { get; set; }
    /* Internal: shape ID from VML (used for round-trip) */
    internal int? ShapeId { get; set; }
}

public static class ConnectionType
{
    public const string Odbc = "odbc";
    public const string Dao = "dao";
    public const string File = "file";
    public const string Web = "web";
    public const string Oledb = "oledb";
    public const string Text = "text";
    public const string Dsp = "dsp";
}

public static class CommandType
{
    public const string Sql = "sql";
    public const string Table = "table";
    public const string Default = "default";
    public const string Web = "web";
    public const string Oledb = "oledb";
}

public record Connection
{
    /* Unique connection ID */
    public int Id { get; set; }
    /* Display name */
    public string Name { get; set; }
    /* Connection type */
    public string Type { get; set; }
    /* Connection string (for OLEDB/ODBC) */
    public string ConnectionString { get; set; }
    /* SQL command text */
    public string Command { get; set; }
    /* Command type (default 'table') */
    public string CommandType { get; set; }
    /* Description */
    public string Description { get; set; }
    /* Refresh on open? */
    public bool? RefreshOnLoad { get; set; }
    /* Background refresh? */
    public bool? Background { get; set; }
    /* Save cached data with the workbook? */
    public bool? SaveData { get; set; }
    /* Keep connection alive between refreshes? */
    public bool? KeepAlive { get; set; }
    /* Interval between auto-refreshes in minutes (0 = no auto-refresh) */
    public int? Interval { get; set; }
    /* Raw XML string for preserving unrecognized attributes during round-trip */
    internal string RawXml { get; set; }
}

public record PowerQuery
{
    /* Query name (appears in Excel's Queries pane) */
    public string Name { get; set; }
    /* Power Query M formula code */
    public string Formula { get; set; }
}

/* Workbook calculation settings — maps to `<calcPr>` in workbook.xml */
public static class CalcMode
{
    public const string Auto = "auto";
    public const string Manual = "manual";
    public const string AutoNoTable = "autoNoTable";
}

public record CalcSettings
{
    /* Calculation mode: 'auto' (default), 'manual', or 'autoNoTable' */
    public string CalcMode { get; set; }
    /* Force full calculation on load? */
    public bool? FullCalcOnLoad { get; set; }
    /* Enable iterative calculation? */
    public bool? Iterate { get; set; }
    /* Maximum number of iterations (default 100) */
    public int? IterateCount { get; set; }
    /* Maximum change between iterations (default 0.001) */
    public double? IterateDelta { get; set; }
    /* Full precision for calculated results? */
    public bool? FullPrecision { get; set; }
    /* Calculate before saving? (only when calcMode is 'manual') */
    public bool? CalcOnSave { get; set; }
    /* Concurrent calculation? */
    public bool? ConcurrentCalc { get; set; }
}

// ─── OLE Objects ──────────────────────────────────────────────────────────────
/* OLE Object — embedded or linked external file within a worksheet */
public record OleObject
{
    /* Display name of the OLE object */
    public string Name { get; set; }
    /* The file data (Uint8Array or base64 string) for embedded objects */
    public byte[] Data { get; set; }
    /* File name of the embedded object (e.g. 'document.pdf') */
    public string FileName { get; set; }
    /* ProgId for the OLE Object (e.g. 'Package', 'AcroExch.Document', 'Word.Document.12') */
    public string ProgId { get; set; }
    /* If true, link to an external file instead of embedding */
    public bool? LinkToFile { get; set; }
    /* External file path when linkToFile is true */
    public string LinkPath { get; set; }
    /* Display as icon? */
    public bool? DisplayAsIcon { get; set; }
    /* Position anchor: from cell */
    public ChartPosition From { get; set; }
    /* Position anchor: to cell */
    public ChartPosition To { get; set; }
    /* Icon image data (Uint8Array or base64, BMP/EMF format) */
    public byte[] IconData { get; set; }
    /* Icon image format */
    public string IconFormat { get; set; }
}

// ─── Workbook Options ─────────────────────────────────────────────────────────
public record WorkbookProperties
{
    public string Title { get; set; }
    public string Author { get; set; }
    public string Company { get; set; }
    public string Subject { get; set; }
    public string Description { get; set; }
    public string Keywords { get; set; }
    public DateTime? Created { get; set; }
    public DateTime? Modified { get; set; }
    public string LastModifiedBy { get; set; }
    public string Category { get; set; }
    public string Status { get; set; }
    /* 1904 date system */
    public bool? Date1904 { get; set; }
}

// ─── Worksheet Options ────────────────────────────────────────────────────────
public record WorksheetOptions
{
    public string Name { get; set; }
    public string TabColor { get; set; }
    public string State { get; set; }
    public string CodeName { get; set; }
    public double? DefaultRowHeight { get; set; }
    public double? DefaultColWidth { get; set; }
    public bool? OutlineSummaryBelow { get; set; }
    public bool? OutlineSummaryRight { get; set; }
}

// ─── Custom Icon Sets ─────────────────────────────────────────────────────────
/* Custom icon specification for custom icon sets */
public record CustomIcon
{
    /* Built-in icon set to source from (e.g. '3TrafficLights1') */
    public string IconSet { get; set; }
    /* 0-based index within the icon set */
    public int IconId { get; set; }
}

/* Extended icon set that supports custom icon mapping */
public record CFCustomIconSet : CFIconSet;
// ─── Table Slicers ────────────────────────────────────────────────────────────
public record TableSlicer
{
    /* Slicer name */
    public string Name { get; set; }
    /* Table name this slicer is connected to */
    public string TableName { get; set; }
    /* Column name to filter on */
    public string ColumnName { get; set; }
    /* Display caption */
    public string Caption { get; set; }
    /* Top-left cell for slicer placement */
    public string Cell { get; set; }
    /* Slicer style */
    public string Style { get; set; }
    /* Number of columns in slicer */
    public int? ColumnCount { get; set; }
    /* Sort order */
    public string SortOrder { get; set; }
}

// ─── Pivot Table Slicers ──────────────────────────────────────────────────────
public record PivotSlicer
{
    /* Slicer name */
    public string Name { get; set; }
    /* Pivot table name this slicer is connected to */
    public string PivotTableName { get; set; }
    /* Field name to filter on */
    public string FieldName { get; set; }
    /* Display caption */
    public string Caption { get; set; }
    /* Top-left cell for slicer placement */
    public string Cell { get; set; }
    /* Slicer style */
    public string Style { get; set; }
    /* Number of columns in slicer */
    public int? ColumnCount { get; set; }
}

// ─── Custom Pivot Table Styles ────────────────────────────────────────────────
public record PivotStyleElement
{
    public string Type { get; set; }
    public CellStyle Style { get; set; }
}

public record CustomPivotStyle
{
    public string Name { get; set; }
    public List<PivotStyleElement> Elements { get; set; }
}

// ─── Query Tables ─────────────────────────────────────────────────────────────
public record QueryTable
{
    /* Query table name */
    public string Name { get; set; }
    /* Connection ID (references a Connection) */
    public int ConnectionId { get; set; }
    /* Target cell range in the worksheet */
    public string Ref { get; set; }
    /* Column names from the query result */
    public List<string> Columns { get; set; }
    /* Auto-fill columns? */
    public bool? FillFormulas { get; set; }
    /* Grow on insert? */
    public bool? GrowShrink { get; set; }
    /* Remove data on delete? */
    public bool? RemoveDataOnSave { get; set; }
    /* Adjust column widths? */
    public bool? AdjustColumnWidth { get; set; }
}

// ─── External Links ───────────────────────────────────────────────────────────
public record ExternalLink
{
    /* File path or URL to the external workbook */
    public string Target { get; set; }
    /* Sheet name mappings: external sheet name → data */
    public List<SheetInfo> Sheets { get; set; }
}

// ─── Themes ───────────────────────────────────────────────────────────────────
public record ThemeColor
{
    public string Name { get; set; }
    public string Color { get; set; }
}

public record Theme
{
    public string Name { get; set; }
    /* Major font (headings) */
    public string MajorFont { get; set; }
    /* Minor font (body) */
    public string MinorFont { get; set; }
    /* 12 standard theme colors: dk1, lt1, dk2, lt2, accent1-6, hlink, folHlink */
    public List<ThemeColor> Colors { get; set; }
}

public static class WordArtPreset
{
    public const string TextPlain = "textPlain";
    public const string TextArchUp = "textArchUp";
    public const string TextArchDown = "textArchDown";
    public const string TextCircle = "textCircle";
    public const string TextWave1 = "textWave1";
    public const string TextWave2 = "textWave2";
    public const string TextInflate = "textInflate";
    public const string TextDeflate = "textDeflate";
    public const string TextFadeUp = "textFadeUp";
    public const string TextFadeDown = "textFadeDown";
    public const string TextFadeLeft = "textFadeLeft";
    public const string TextFadeRight = "textFadeRight";
    public const string TextSlantUp = "textSlantUp";
    public const string TextSlantDown = "textSlantDown";
    public const string TextCascadeUp = "textCascadeUp";
    public const string TextCascadeDown = "textCascadeDown";
    public const string TextChevron = "textChevron";
    public const string TextRingInside = "textRingInside";
    public const string TextRingOutside = "textRingOutside";
    public const string TextStop = "textStop";
}

public record WordArt
{
    public string Text { get; set; }
    public string Preset { get; set; }
    public Font Font { get; set; }
    public string FillColor { get; set; }
    public string OutlineColor { get; set; }
    public ChartPosition From { get; set; }
    public ChartPosition To { get; set; }
}

public static class ShapeType
{
    public const string Rect = "rect";
    public const string RoundRect = "roundRect";
    public const string Ellipse = "ellipse";
    public const string Triangle = "triangle";
    public const string Diamond = "diamond";
    public const string Pentagon = "pentagon";
    public const string Hexagon = "hexagon";
    public const string Octagon = "octagon";
    public const string Star5 = "star5";
    public const string Star6 = "star6";
    public const string RightArrow = "rightArrow";
    public const string LeftArrow = "leftArrow";
    public const string UpArrow = "upArrow";
    public const string DownArrow = "downArrow";
    public const string Line = "line";
    public const string CurvedConnector3 = "curvedConnector3";
    public const string Callout1 = "callout1";
    public const string Callout2 = "callout2";
    public const string Cloud = "cloud";
    public const string Heart = "heart";
    public const string LightningBolt = "lightningBolt";
    public const string Sun = "sun";
    public const string Moon = "moon";
    public const string SmileyFace = "smileyFace";
    public const string FlowChartProcess = "flowChartProcess";
    public const string FlowChartDecision = "flowChartDecision";
    public const string FlowChartTerminator = "flowChartTerminator";
    public const string FlowChartDocument = "flowChartDocument";
}

public record Shape
{
    public string Type { get; set; }
    public ChartPosition From { get; set; }
    public ChartPosition To { get; set; }
    public string Text { get; set; }
    public string FillColor { get; set; }
    public string LineColor { get; set; }
    public double? LineWidth { get; set; }
    public Font Font { get; set; }
    public double? Rotation { get; set; }
}

// ─── Locale ───────────────────────────────────────────────────────────────────
public record LocaleSettings
{
    /* Decimal separator character (default '.') */
    public string DecimalSeparator { get; set; }
    /* Thousands separator character (default ',') */
    public string ThousandsSeparator { get; set; }
    /* Date format pattern (default 'yyyy-mm-dd') */
    public string DateFormat { get; set; }
    /* Currency symbol (default '$') */
    public string CurrencySymbol { get; set; }
    /* Currency format pattern */
    public string CurrencyFormat { get; set; }
}

public static class MathElementType
{
    public const string Text = "text";
    public const string Frac = "frac";
    public const string Sup = "sup";
    public const string Sub = "sub";
    public const string SubSup = "subSup";
    public const string Nary = "nary";
    public const string Rad = "rad";
    public const string Delim = "delim";
    public const string Func = "func";
    public const string GroupChar = "groupChar";
    public const string Matrix = "matrix";
    public const string EqArr = "eqArr";
    public const string Accent = "accent";
    public const string Bar = "bar";
    public const string LimLow = "limLow";
    public const string LimUpp = "limUpp";
}

public record MathElement
{
    public string Type { get; set; }
    /* Text content for 'text' type */
    public string Text { get; set; }
    /* Numerator for 'frac', base for 'sup'/'sub', function name for 'func' */
    public List<MathElement> Base { get; set; }
    /* Denominator for 'frac', superscript for 'sup', subscript for 'sub' */
    public List<MathElement> Argument { get; set; }
    /* Superscript for 'subSup' */
    public List<MathElement> Superscript { get; set; }
    /* Subscript for 'subSup' */
    public List<MathElement> Subscript { get; set; }
    /* Lower limit for 'nary' */
    public List<MathElement> Lower { get; set; }
    /* Upper limit for 'nary' */
    public List<MathElement> Upper { get; set; }
    /* Body for 'nary', 'rad', 'delim' */
    public List<MathElement> Body { get; set; }
    /* Operator character for 'nary' (default '∑'), 'groupChar', 'accent' */
    public string Operator { get; set; }
    /* Rows for 'matrix', items for 'eqArr' */
    public List<List<MathElement>> Rows { get; set; }
    /* Opening delimiter for 'delim' (default '(') */
    public string Open { get; set; }
    /* Closing delimiter for 'delim' (default ')') */
    public string Close { get; set; }
    /* Whether to show the degree for 'rad' */
    public bool? HideDegree { get; set; }
    /* Degree for 'rad' */
    public List<MathElement> Degree { get; set; }
    /* Font name override */
    public string Font { get; set; }
}

public record MathEquation
{
    /* Top-level equation elements */
    public List<MathElement> Elements { get; set; }
    /* Position (from anchor) */
    public ChartPosition From { get; set; }
    /* Size in EMU (optional, auto-sized if omitted) */
    public double? Width { get; set; }
    public double? Height { get; set; }
    /* Font size in points (default 11) */
    public double? FontSize { get; set; }
    /* Font name (default 'Cambria Math') */
    public string FontName { get; set; }
}

public record Point
{
    public double X { get; set; }
    public double Y { get; set; }
}

public record GradientStopInfo
{
    public int Pos { get; set; }
    public string Color { get; set; }
}

public record CFValue
{
    public string Type { get; set; }
    public string Val { get; set; }
}

public record SheetInfo
{
    public string Name { get; set; }
    public List<RangeReference> DefinedNames { get; set; }
}

public record RangeReference
{
    public string Name { get; set; }
    public string Ref { get; set; }
}

[System.Text.Json.Serialization.JsonDerivedType(typeof(PatternFill))]
[System.Text.Json.Serialization.JsonDerivedType(typeof(GradientFill))]
public abstract record Fill
{
    public string Type { get; set; }
}

public sealed record FilterValue
{
    private readonly string text;
    private FilterValue(string text) => this.text = text;
    public static implicit operator FilterValue(string value) => value == null ? null : new(value);
    public static implicit operator FilterValue(double value) => new(Conversions.Str(value));
    public override string ToString() => text;
}

[System.Text.Json.Serialization.JsonConverter(typeof(ChartLegendConverter))]
public sealed record ChartLegend(bool Visible, string Position = null)
{
    public static implicit operator ChartLegend(string position) => position == null ? null : new(true, position);
    public static implicit operator ChartLegend(bool visible) => new(visible);
}

internal sealed class ChartLegendConverter : System.Text.Json.Serialization.JsonConverter<ChartLegend>
{
    public override ChartLegend Read(ref Utf8JsonReader reader, Type type, JsonSerializerOptions options) => reader.TokenType == JsonTokenType.String ? reader.GetString() : reader.GetBoolean();
    public override void Write(Utf8JsonWriter writer, ChartLegend legend, JsonSerializerOptions options)
    {
        if (legend.Position != null)
            writer.WriteStringValue(legend.Position);
        else
            writer.WriteBooleanValue(legend.Visible);
    }
}
