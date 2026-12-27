// Corresponds to src/features/FormControlBuilder.ts
using static ExcelForge.Conversions;
using static ExcelForge.FormControlBuilder;
using static ExcelForge.FormControlBuilderCommon;

namespace ExcelForge;

public static partial class FormControlBuilder
{
    // ── ctrlProp XML ─────────────────────────────────────────────────────────────
    public static string BuildCtrlPropXml(FormControl ctrl)
    {
        if (!string.IsNullOrEmpty(ctrl.CtrlPropXml))
            return ctrl.CtrlPropXml;
        var objType = CTRL_OBJ_TYPE.GetValueOrDefault(ctrl.Type) ?? "Button";
        List<string> attrs = new List<string>
        {
            $"objectType=\"{Str(objType)}\"",
            "lockText=\"1\""
        };
        if (!string.IsNullOrEmpty(ctrl.LinkedCell))
            attrs.Add($"fmlaLink=\"{Helpers.EscapeXml(ctrl.LinkedCell)}\"");
        if (!string.IsNullOrEmpty(ctrl.InputRange))
            attrs.Add($"fmlaRange=\"{Helpers.EscapeXml(ctrl.InputRange)}\"");
        // CheckBox / OptionButton
        if (ctrl.Checked != null)
        {
            attrs.Add($"checked=\"{Str(CHECKED_MAP.GetValueOrDefault(ctrl.Checked) ?? "0")}\"");
        }

        // ComboBox
        if (ctrl.DropLines != null)
            attrs.Add($"dropLines=\"{Str(ctrl.DropLines)}\"");
        // ScrollBar / Spinner
        if (ctrl.Min != null)
            attrs.Add($"min=\"{Str(ctrl.Min)}\"");
        if (ctrl.Max != null)
            attrs.Add($"max=\"{Str(ctrl.Max)}\"");
        if (ctrl.Inc != null)
            attrs.Add($"inc=\"{Str(ctrl.Inc)}\"");
        if (ctrl.Page != null)
            attrs.Add($"page=\"{Str(ctrl.Page)}\"");
        if (ctrl.Val != null)
            attrs.Add($"val=\"{Str(ctrl.Val)}\"");
        // ListBox
        if (!string.IsNullOrEmpty(ctrl.SelType))
        {
            Dictionary<string, string> selMap = new Dictionary<string, string>
            {
                ["single"] = "Single",
                ["multi"] = "Multi",
                ["extend"] = "Extend"
            };
            attrs.Add($"selType=\"{Str(selMap.GetValueOrDefault(ctrl.SelType) ?? "Single")}\"");
        }

        if (ctrl.NoThreeD == true)
            attrs.Add("noThreeD=\"1\"");
        return $"<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" {attrs.JoinText(" ")}/>";
    }

    // ── VML shape XML ────────────────────────────────────────────────────────────
    internal static string VmlAnchor(FormControlAnchor from, FormControlAnchor to)
    {
        // VML anchor: fromCol, fromColOff, fromRow, fromRowOff, toCol, toColOff, toRow, toRowOff
        // Offsets are in ~15ths of a pixel for VML; we use 0 by default
        return $"{Str(from.Col)}, {Str(from.ColOff ?? 0)}, {Str(from.Row)}, {Str(from.RowOff ?? 0)}, {Str(to.Col)}, {Str(to.ColOff ?? 0)}, {Str(to.Row)}, {Str(to.RowOff ?? 0)}";
    }

    public static string BuildFormControlVmlShape(FormControl ctrl, int shapeId)
    {
        if (!string.IsNullOrEmpty(ctrl.VmlShapeXml))
            return ctrl.VmlShapeXml;
        var objType = VML_OBJ_TYPE.GetValueOrDefault(ctrl.Type) ?? "Button";
        var anchor = VmlAnchor(ctrl.From, ctrl.To);
        // Build x:ClientData children
        List<string> cd = [];
        cd.Add($"<x:Anchor>{Str(anchor)}</x:Anchor>");
        cd.Add("<x:PrintObject>False</x:PrintObject>");
        cd.Add("<x:AutoFill>False</x:AutoFill>");
        if (!string.IsNullOrEmpty(ctrl.Macro))
            cd.Add($"<x:FmlaMacro>{Helpers.EscapeXml(ctrl.Macro)}</x:FmlaMacro>");
        if (!string.IsNullOrEmpty(ctrl.LinkedCell))
            cd.Add($"<x:FmlaLink>{Helpers.EscapeXml(ctrl.LinkedCell)}</x:FmlaLink>");
        if (!string.IsNullOrEmpty(ctrl.InputRange))
            cd.Add($"<x:FmlaRange>{Helpers.EscapeXml(ctrl.InputRange)}</x:FmlaRange>");
        if (ctrl.Checked != null)
            cd.Add($"<x:Checked>{Str(CHECKED_MAP.GetValueOrDefault(ctrl.Checked) ?? "0")}</x:Checked>");
        if (ctrl.DropLines != null)
            cd.Add($"<x:DropLines>{Str(ctrl.DropLines)}</x:DropLines>");
        if (!string.IsNullOrEmpty(ctrl.DropStyle))
            cd.Add($"<x:DropStyle>{Helpers.EscapeXml(ctrl.DropStyle)}</x:DropStyle>");
        if (ctrl.Min != null)
            cd.Add($"<x:Min>{Str(ctrl.Min)}</x:Min>");
        if (ctrl.Max != null)
            cd.Add($"<x:Max>{Str(ctrl.Max)}</x:Max>");
        if (ctrl.Inc != null)
            cd.Add($"<x:Inc>{Str(ctrl.Inc)}</x:Inc>");
        if (ctrl.Page != null)
            cd.Add($"<x:Page>{Str(ctrl.Page)}</x:Page>");
        if (ctrl.Val != null)
            cd.Add($"<x:Val>{Str(ctrl.Val)}</x:Val>");
        if (!string.IsNullOrEmpty(ctrl.SelType))
        {
            Dictionary<string, string> selMap = new Dictionary<string, string>
            {
                ["single"] = "Single",
                ["multi"] = "Multi",
                ["extend"] = "Extend"
            };
            cd.Add($"<x:Sel>{Str(selMap.GetValueOrDefault(ctrl.SelType) ?? "Single")}</x:Sel>");
        }

        if (ctrl.NoThreeD == true)
            cd.Add("<x:NoThreeD/>");
        // Dialog-specific button attributes
        if (ctrl.IsDefault == true)
            cd.Add("<x:Default/>");
        if (ctrl.IsDismiss == true)
            cd.Add("<x:Dismiss/>");
        if (ctrl.IsCancel == true)
            cd.Add("<x:Cancel/>");
        // Text content for controls that display text
        var textBox = "";
        if ((!string.IsNullOrEmpty(ctrl.Text)) && (ctrl.Type == "button" || ctrl.Type == "checkBox" || ctrl.Type == "optionButton" || ctrl.Type == "groupBox" || ctrl.Type == "label" || ctrl.Type == "dialog"))
        {
            string align = ctrl.Type == "button" ? "center" : "left";
            textBox = $"<v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:{Str(align)}\"><font face=\"Calibri\" size=\"220\" color=\"#000000\">{Helpers.EscapeXml(ctrl.Text)}</font></div></v:textbox>";
            cd.Add("<x:TextHAlign>Center</x:TextHAlign>");
            cd.Add("<x:TextVAlign>Center</x:TextVAlign>");
        }

        // Style — estimate pixel position from cell indices (approx 64px/col, 20px/row)
        var left = (ctrl.From.Col * 64 + (ctrl.From.ColOff ?? 0)) * 0.75;
        var top = (ctrl.From.Row * 20 + (ctrl.From.RowOff ?? 0)) * 0.75;
        var width = (ctrl.To.Col - ctrl.From.Col) * 64 * 0.75;
        var height = (ctrl.To.Row - ctrl.From.Row) * 20 * 0.75;
        var shapeName = ctrl.Text ?? $"{Str(ctrl.Type)}_{Str(shapeId)}";
        // Dialog frames use a visible filled shape; other controls are invisible
        string fillStroke = ctrl.Type == "dialog" ? "" : " filled=\"f\" stroked=\"f\"";
        return $"<v:shape o:spid=\"_x0000_s{Str(shapeId)}\" id=\"{Helpers.EscapeXml(shapeName)}\" type=\"#_x0000_t201\" style=\"position:absolute;margin-left:{ToFixed(left, 1)}pt;margin-top:{ToFixed(top, 1)}pt;width:{ToFixed(width, 1)}pt;height:{ToFixed(height, 1)}pt;z-index:{Str(shapeId)}\"{Str(fillStroke)} o:insetmode=\"auto\"><o:lock v:ext=\"edit\" rotation=\"t\"/>{Str(textBox)}<x:ClientData ObjectType=\"{Str(objType)}\">{cd.JoinText("")}</x:ClientData></v:shape>";
    }

    // ── Complete VML document ────────────────────────────────────────────────────
    public static string BuildVmlWithControls(List<string> commentShapes, List<string> controlShapes)
    {
        return $"<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">\n<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>\n<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>\n<v:shapetype id=\"_x0000_t201\" coordsize=\"21600,21600\" o:spt=\"201\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path shadowok=\"f\" o:extrusionok=\"f\" strokeok=\"f\" fillok=\"f\" o:connecttype=\"rect\"/><o:lock v:ext=\"edit\" shapetype=\"t\"/></v:shapetype>\n{commentShapes.JoinText("\n")}\n{controlShapes.JoinText("\n")}\n</xml>";
    }
}
