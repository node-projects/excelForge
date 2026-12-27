// Corresponds to src/index.ts
using System.Text.Json.Nodes;
namespace ExcelForge;

// Classes are available directly in the ExcelForge namespace.
public static class Index
{
    public static StyleBuilder Style() => Builders.Style();
    public static string A1ToR1C1(string @ref, int baseRow, int baseCol) => Helpers.A1ToR1C1(@ref, baseRow, baseCol);
    public static string R1C1ToA1(string @ref, int baseRow, int baseCol) => Helpers.R1C1ToA1(@ref, baseRow, baseCol);
    public static string FormulaToR1C1(string formula, int baseRow, int baseCol) => Helpers.FormulaToR1C1(formula, baseRow, baseCol);
    public static string FormulaFromR1C1(string formula, int baseRow, int baseCol) => Helpers.FormulaFromR1C1(formula, baseRow, baseCol);
    public static string WorksheetToCsv(Worksheet ws, CsvOptions options = null) => CsvModule.WorksheetToCsv(ws, options);
    public static Workbook CsvToWorkbook(string csv, CsvOptions options = null) => CsvModule.CsvToWorkbook(csv, options);
    public static JsonArray WorksheetToJson(Worksheet ws, JsonExportOptions options = null) => JsonModule.WorksheetToJson(ws, options);
    public static Dictionary<string, JsonArray> WorkbookToJson(Workbook wb, JsonExportOptions options = null) => JsonModule.WorkbookToJson(wb, options);
    public static string WorksheetToHtml(Worksheet ws, HtmlExportOptions options = null) => HtmlModule.WorksheetToHtml(ws, options);
    public static string WorkbookToHtml(Workbook wb, WorkbookHtmlExportOptions options = null) => HtmlModule.WorkbookToHtml(wb, options);
    public static byte[] WorksheetToPdf(Worksheet ws, PdfExportOptions options = null) => PdfModule.WorksheetToPdf(ws, options);
    public static byte[] WorkbookToPdf(Workbook wb, PdfWorkbookOptions options = null) => PdfModule.WorkbookToPdf(wb, options);
    public static Task<byte[]> EncryptWorkbook(byte[] xlsxData, string password, EncryptionOptions options = null) => Encryption.EncryptWorkbook(xlsxData, password, options);
    public static Task<byte[]> DecryptWorkbook(byte[] encryptedData, string password) => Encryption.DecryptWorkbook(encryptedData, password);
    public static bool IsEncrypted(byte[] data) => Encryption.IsEncrypted(data);
    public static ChartTemplate SaveChartTemplate(Chart chart) => ChartBuilder.SaveChartTemplate(chart);
    public static Chart ApplyChartTemplate(ChartTemplate template, Chart chart) => ChartBuilder.ApplyChartTemplate(template, chart);
    public static string SerializeChartTemplate(ChartTemplate template) => ChartBuilder.SerializeChartTemplate(template);
    public static ChartTemplate DeserializeChartTemplate(string json) => ChartBuilder.DeserializeChartTemplate(json);
    public static Task<Dictionary<string, byte[]>> SignPackage(Dictionary<string, byte[]> partsToSign, SigningOptions options) => Signing.SignPackage(partsToSign, options);
    public static Task<byte[]> SignVbaProject(byte[] vbaProjectBin, SigningOptions options) => Signing.SignVbaProject(vbaProjectBin, options);
    public static Task<SignResult> SignWorkbook(Dictionary<string, byte[]> parts, SigningOptions options, byte[] vbaProjectBin = null) => Signing.SignWorkbook(parts, options, vbaProjectBin);
    public static Task<string> GenerateTestCertificate(string subject, string privateKeyPem, byte[] publicKeySpkiDer) => Signing.GenerateTestCertificate(subject, privateKeyPem, publicKeySpkiDer);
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
