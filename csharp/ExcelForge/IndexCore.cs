// Corresponds to src/index-core.ts
namespace ExcelForge;

// Classes are available directly in the ExcelForge namespace.
public static class IndexCore
{
    public static StyleBuilder Style() => Builders.Style();
    public static string A1ToR1C1(string @ref, int baseRow, int baseCol) => Helpers.A1ToR1C1(@ref, baseRow, baseCol);
    public static string R1C1ToA1(string @ref, int baseRow, int baseCol) => Helpers.R1C1ToA1(@ref, baseRow, baseCol);
    public static string FormulaToR1C1(string formula, int baseRow, int baseCol) => Helpers.FormulaToR1C1(formula, baseRow, baseCol);
    public static string FormulaFromR1C1(string formula, int baseRow, int baseCol) => Helpers.FormulaFromR1C1(formula, baseRow, baseCol);
    public static string ColIndexToLetter(int n) => Helpers.ColIndexToLetter(n);
    public static int ColLetterToIndex(string col) => Helpers.ColLetterToIndex(col);
    public static CellPosition CellRefToIndices(string @ref) => Helpers.CellRefToIndices(@ref);
    public static string IndicesToCellRef(int row, int col, bool abs = false) => Helpers.IndicesToCellRef(row, col, abs);
    public static CellRange ParseRange(string range) => Helpers.ParseRange(range);
    public static double DateToSerial(DateTime d, bool date1904 = false) => Helpers.DateToSerial(d, date1904);
    public static double PxToEmu(double px) => Helpers.PxToEmu(px);
    public static byte[] Base64ToBytes(string b64) => Helpers.Base64ToBytes(b64);
    public static string BytesToBase64(byte[] data) => Helpers.BytesToBase64(data);
}
