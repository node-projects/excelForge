// Corresponds to src/styles/builders.ts
using static ExcelForge.Conversions;
using static ExcelForge.Builders;

namespace ExcelForge;

// ─── Style Builder ─────────────────────────────────────────────────────────
public class StyleBuilder
{
    private CellStyle S = new CellStyle();
    public StyleBuilder Font(Font props)
    {
        S.Font = new Font
        {
            Name = props.Name ?? S.Font?.Name,
            Size = props.Size ?? S.Font?.Size,
            Bold = props.Bold ?? S.Font?.Bold,
            Italic = props.Italic ?? S.Font?.Italic,
            Underline = props.Underline ?? S.Font?.Underline,
            Strike = props.Strike ?? S.Font?.Strike,
            Color = props.Color ?? S.Font?.Color,
            Scheme = props.Scheme ?? S.Font?.Scheme,
            Charset = props.Charset ?? S.Font?.Charset,
            Family = props.Family ?? S.Font?.Family,
            VertAlign = props.VertAlign ?? S.Font?.VertAlign
        };
        return this;
    }

    public StyleBuilder FontSize(double size)
    {
        return Font(new Font { Size = size });
    }

    public StyleBuilder FontName(string name)
    {
        return Font(new Font { Name = name });
    }

    public StyleBuilder Bold(bool v = true)
    {
        return Font(new Font { Bold = v });
    }

    public StyleBuilder Italic(bool v = true)
    {
        return Font(new Font { Italic = v });
    }

    public StyleBuilder Strike(bool v = true)
    {
        return Font(new Font { Strike = v });
    }

    public StyleBuilder Underline(string style = "single")
    {
        return Font(new Font { Underline = style });
    }

    public StyleBuilder FontColor(string color)
    {
        return Font(new Font { Color = color });
    }

    public StyleBuilder Fill(string pattern, string fgColor, string bgColor = null)
    {
        S.Fill = new PatternFill
        {
            Type = "pattern",
            Pattern = pattern,
            FgColor = fgColor,
            BgColor = bgColor
        };
        return this;
    }

    public StyleBuilder Bg(string color)
    {
        return Fill("solid", color);
    }

    public StyleBuilder Border(string style, string color = null)
    {
        var side = new BorderSide
        {
            Style = style,
            Color = color
        };
        S.Border = new Border
        {
            Left = side,
            Right = side,
            Top = side,
            Bottom = side
        };
        return this;
    }

    public StyleBuilder BorderLeft(string style, string color = null)
    {
        S.Border = (S.Border ?? new Border()

        ) with
        {
            Left = new BorderSide
            {
                Style = style,
                Color = color
            }
        };
        return this;
    }

    public StyleBuilder BorderRight(string style, string color = null)
    {
        S.Border = (S.Border ?? new Border()

        ) with
        {
            Right = new BorderSide
            {
                Style = style,
                Color = color
            }
        };
        return this;
    }

    public StyleBuilder BorderTop(string style, string color = null)
    {
        S.Border = (S.Border ?? new Border()

        ) with
        {
            Top = new BorderSide
            {
                Style = style,
                Color = color
            }
        };
        return this;
    }

    public StyleBuilder BorderBottom(string style, string color = null)
    {
        S.Border = (S.Border ?? new Border()

        ) with
        {
            Bottom = new BorderSide
            {
                Style = style,
                Color = color
            }
        };
        return this;
    }

    public StyleBuilder Align(string horizontal, string vertical = null)
    {
        S.Alignment = (S.Alignment ?? new Alignment()

        ) with
        {
            Horizontal = horizontal,
            Vertical = vertical
        };
        return this;
    }

    public StyleBuilder Center()
    {
        return Align("center", "center");
    }

    public StyleBuilder Wrap(bool v = true)
    {
        S.Alignment = (S.Alignment ?? new Alignment()

        ) with
        {
            WrapText = v
        };
        return this;
    }

    public StyleBuilder Rotate(int degrees)
    {
        S.Alignment = (S.Alignment ?? new Alignment()

        ) with
        {
            TextRotation = degrees
        };
        return this;
    }

    public StyleBuilder Indent(int n)
    {
        S.Alignment = (S.Alignment ?? new Alignment()

        ) with
        {
            Indent = n
        };
        return this;
    }

    public StyleBuilder Shrink(bool v = true)
    {
        S.Alignment = (S.Alignment ?? new Alignment()

        ) with
        {
            ShrinkToFit = v
        };
        return this;
    }

    public StyleBuilder NumFmt(string formatCode)
    {
        S.NumberFormat = new NumberFormat
        {
            FormatCode = formatCode
        };
        return this;
    }

    public StyleBuilder NumFmtId(int id)
    {
        S.NumFmtId = id;
        return this;
    }

    public StyleBuilder Locked(bool v = true)
    {
        S.Locked = v;
        return this;
    }

    public StyleBuilder Hidden(bool v = true)
    {
        S.Hidden = v;
        return this;
    }

    public CellStyle Build()
    {
        return S with
        {
        };
    }
}

public static partial class Builders
{
    public static StyleBuilder Style()
    {
        return new StyleBuilder();
    }
}

// ─── Pre-built common styles ─────────────────────────────────────────────
public static class Styles
{
    public static readonly CellStyle HeaderBlue = Style().Bold().Bg("FF4472C4").FontColor("FFFFFFFF").Center().Build();
    public static readonly CellStyle HeaderGray = Style().Bold().Bg("FF595959").FontColor("FFFFFFFF").Center().Build();
    public static readonly CellStyle HeaderGreen = Style().Bold().Bg("FF70AD47").FontColor("FFFFFFFF").Center().Build();
    public static readonly CellStyle Currency = Style().NumFmt("\"$\"#,##0.00").Build();
    public static readonly CellStyle Percent = Style().NumFmt("0.00%").Build();
    public static readonly CellStyle Integer = Style().NumFmt("#,##0").Build();
    public static readonly CellStyle Date = Style().NumFmtId(14).Build();
    public static readonly CellStyle DateTime = Style().NumFmtId(22).Build();
    public static readonly CellStyle Bold = Style().Bold().Build();
    public static readonly CellStyle Centered = Style().Center().Build();
    public static readonly CellStyle Wrapped = Style().Wrap().Build();
    public static readonly CellStyle Bordered = Style().Border("thin").Build();
    public static readonly CellStyle BorderedBlack = Style().Border("thin", "FF000000").Build();
    public static readonly CellStyle Highlight = Style().Bg("FFFFFF00").Build();
    public static readonly CellStyle LightBlue = Style().Bg("FFDCE6F1").Build();
    public static readonly CellStyle RedText = Style().FontColor("FFFF0000").Build();
    public static readonly CellStyle BlueText = Style().FontColor("FF0000FF").Build();
    public static readonly CellStyle GreenText = Style().FontColor("FF00B050").Build();
    public static readonly CellStyle TableHeader = Style().Bold().Border("thin").Center().Bg("FFD9E1F2").Build();
    public static readonly CellStyle Deleted = Style().Strike().FontColor("FF808080").Build();
}

// ─── Number format strings ───────────────────────────────────────────────
public static class NumFmt
{
    public static readonly string General = "General";
    public static readonly string Integer = "#,##0";
    public static readonly string Decimal2 = "#,##0.00";
    public static readonly string Currency = "\"$\"#,##0.00";
    public static readonly string CurrencyNeg = "\"$\"#,##0.00;[Red](\"$\"#,##0.00)";
    public static readonly string Percent = "0%";
    public static readonly string Percent2 = "0.00%";
    public static readonly string Scientific = "0.00E+00";
    public static readonly string Fraction = "# ?/?";
    public static readonly string ShortDate = "mm/dd/yyyy";
    public static readonly string LongDate = "mmmm d, yyyy";
    public static readonly string Time = "h:mm AM/PM";
    public static readonly string DateTime = "mm/dd/yyyy h:mm";
    public static readonly string Text = "@";
    public static readonly string Accounting = "_(\"$\"* #,##0.00_);_(\"$\"* (#,##0.00);_(\"$\"* \"-\"??_);_(@_)";
    public static readonly string FinancialPos = "#,##0;(#,##0)";
    public static readonly string ZeroDash = "#,##0;(#,##0);\"-\"";
    public static readonly string Multiple = "0.0\"x\"";
}

// ─── Color palette ────────────────────────────────────────────────────────
public static class Colors
{
    public static readonly string White = "FFFFFFFF";
    public static readonly string Black = "FF000000";
    public static readonly string Red = "FFFF0000";
    public static readonly string Green = "FF00B050";
    public static readonly string Blue = "FF0070C0";
    public static readonly string Yellow = "FFFFFF00";
    public static readonly string Orange = "FFFFA500";
    public static readonly string Gray = "FF808080";
    public static readonly string LightGray = "FFD3D3D3";
    public static readonly string DarkBlue = "FF003366";
    public static readonly string ExcelBlue = "FF4472C4";
    public static readonly string ExcelOrange = "FFED7D31";
    public static readonly string ExcelGreen = "FF70AD47";
    public static readonly string ExcelRed = "FFFF0000";
    public static readonly string ExcelPurple = "FF7030A0";
    public static readonly string Transparent = "00FFFFFF";
}
