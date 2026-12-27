// Corresponds to src/features/FormControlBuilderCommon.ts
using static ExcelForge.Conversions;
using static ExcelForge.FormControlBuilderCommon;

namespace ExcelForge;

public static partial class FormControlBuilderCommon
{
    // ── ObjectType mappings ──────────────────────────────────────────────────────
    /* Map from our friendly type names to VML ObjectType values */
    internal static Dictionary<string, string> VML_OBJ_TYPE = new Dictionary<string, string>
    {
        ["button"] = "Button",
        ["checkBox"] = "Checkbox",
        ["comboBox"] = "Drop",
        ["listBox"] = "List",
        ["optionButton"] = "Radio",
        ["groupBox"] = "GBox",
        ["label"] = "Label",
        ["scrollBar"] = "Scroll",
        ["spinner"] = "Spin",
        ["dialog"] = "Dialog"
    };
}

public static partial class FormControlBuilderCommon
{
    /* Map from our friendly type names to ctrlProp objectType values (differs from VML for CheckBox) */
    internal static Dictionary<string, string> CTRL_OBJ_TYPE = new Dictionary<string, string>(VML_OBJ_TYPE)
    {
        ["checkBox"] = "CheckBox",
        ["dialog"] = "Dialog"
    };
}

public static partial class FormControlBuilderCommon
{
    /* Reverse map: OOXML objectType → our type name (handles both VML and ctrlProp casing) */
    internal static Dictionary<string, string> OBJ_TYPE_TO_CTRL = new Dictionary<string, string>(VML_OBJ_TYPE.ToDictionary(x => x.Value, x => x.Key))
    {
        ["CheckBox"] = "checkBox"
    };
}

public static partial class FormControlBuilderCommon
{
    /* Checked state to OOXML numeric */
    internal static Dictionary<string, string> CHECKED_MAP = new Dictionary<string, string>
    {
        ["unchecked"] = "0",
        ["checked"] = "1",
        ["mixed"] = "2"
    };
}

public static partial class FormControlBuilderCommon
{
    internal static Dictionary<string, string> CHECKED_REV = new Dictionary<string, string>
    {
        ["0"] = "unchecked",
        ["1"] = "checked",
        ["2"] = "mixed"
    };
}
