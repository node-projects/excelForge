// Corresponds to src/features/FormulaEngine.ts
using static ExcelForge.Conversions;
using static ExcelForge.FormulaEngineFunctions;

namespace ExcelForge;

public static partial class FormulaEngineFunctions
{
    /* Extract numeric value from CellValue */
    internal static double ToNum(CellValue v)
    {
        if (v is CellValue.Number(var d))
            return d;
        if (v is CellValue.Boolean(var b))
            return b ? 1 : 0;
        if (v is CellValue.Text(var text))
        {
            var n = ToNumber(text);
            return double.IsNaN(n) ? 0 : n;
        }

        return 0;
    }

    internal static bool IsNum(CellValue v)
    {
        return v is CellValue.Number || v is CellValue.Text(var text) && text != "" && !double.IsNaN(ToNumber(text));
    }
}

/*
 * A simple formula engine that can evaluate a useful subset of Excel formulas.
 * Tree-shakeable: only imported when calculation is needed.
 */
public class FormulaEngine
{
    private Worksheet Ws;
    private Workbook Workbook;
    private HashSet<string> Calculating = [];
    /* Calculate all formulas in all sheets of a workbook */
    public void CalculateWorkbook(Workbook wb)
    {
        Workbook = wb;
        var sheets = wb.GetSheets();
        foreach (var ws in sheets)
        {
            CalculateSheetCells(ws);
        }
    }

    /* Calculate all formulas in a single worksheet */
    public void CalculateSheet(Worksheet ws)
    {
        Workbook = null;
        CalculateSheetCells(ws);
    }

    private void CalculateSheetCells(Worksheet ws)
    {
        Ws = ws;
        var cells = ws.ReadAllCells();
        foreach (var item1 in cells)
        {
            var row = item1.Row;
            var col = item1.Col;
            var cell = item1.Cell;
            if (!string.IsNullOrEmpty(cell.Formula))
            {
                Calculating.Clear();
                var result = Evaluate(cell.Formula, row, col);
                cell.Value = result;
            }
        }
    }

    /* Get a cell value, calculating its formula if needed */
    private CellValue GetCellValue(int row, int col)
    {
        return GetCellValueFromSheet(Ws, row, col);
    }

    private CellValue GetCellValueFromSheet(Worksheet ws, int row, int col)
    {
        var cell = ws.GetCell(row, col);
        if (!string.IsNullOrEmpty(cell.Formula))
        {
            var key = $"{Str(ws.Name)}!{Str(row)},{Str(col)}";
            if (Calculating.Contains(key))
                return 0;
            Calculating.Add(key);
            var previousWs = Ws;
            try
            {
                Ws = ws;
                var result = Evaluate(cell.Formula, row, col);
                cell.Value = result;
            }
            finally
            {
                Ws = previousWs;
                Calculating.Remove(key);
            }
        }

        return cell.Value ?? null;
    }

    /* Resolve a range reference to an array of values */
    private List<CellValue> ResolveRange(string @ref)
    {
        var targetWs = Ws;
        var rangePart = @ref;
        var bang = @ref.LastIndexOf("!");
        if (bang >= 0)
        {
            var sheetToken = @ref.SliceRange(0, bang);
            string sheetName = sheetToken.StartsWith("'") && sheetToken.EndsWith("'") ? sheetToken.SliceRange(1, -1).ReplaceMatch(Rx("''", "g"), "'") : sheetToken;
            Worksheet referencedSheet = sheetName == Ws.Name ? Ws : Workbook?.GetSheet(sheetName);
            if (referencedSheet == null)
                return new List<CellValue>
                {
                    "#REF!"
                };
            targetWs = referencedSheet;
            rangePart = @ref.SliceRange(bang + 1);
        }

        var clean = rangePart.ReplaceMatch(Rx("\\$", "g"), "");
        if (clean.Contains(":"))
        {
            var parts3 = Helpers.ParseRange(clean);
            var startRow = parts3.StartRow;
            var startCol = parts3.StartCol;
            var endRow = parts3.EndRow;
            var endCol = parts3.EndCol;
            List<CellValue> values = [];
            for (int r = startRow; r <= endRow; r++)
            {
                for (int c = startCol; c <= endCol; c++)
                {
                    values.Add(GetCellValueFromSheet(targetWs, r, c));
                }
            }

            return values;
        }

        // Single cell
        var parts4 = Helpers.CellRefToIndices(clean);
        var row = parts4.Row;
        var col = parts4.Col;
        return new List<CellValue>
        {
            GetCellValueFromSheet(targetWs, row, col)
        };
    }

    /* Evaluate a formula string and return the result */
    private CellValue Evaluate(string formula, int row, int col)
    {
        try
        {
            var expression = formula.Trim().ReplaceMatch(Rx("^=", ""), "");
            return ParseExpression(expression, 0, row, col).Value;
        }
        catch
        {
            return "#VALUE!";
        }
    }

    private FormulaResult ParseExpression(string expr, int pos, int row, int col)
    {
        return ParseComparison(expr, pos, row, col);
    }

    private FormulaResult ParseComparison(string expr, int pos, int row, int col)
    {
        var result = ParseAddSub(expr, pos, row, col);
        var parts5 = result;
        var value = parts5.Value;
        var p = parts5.Pos;
        p = SkipSpaces(expr, p);
        // Check for comparison operators
        var ops = new List<string>
        {
            ">=",
            "<=",
            "<>",
            ">",
            "<",
            "="
        };
        foreach (var op in ops)
        {
            if (expr.SliceRange(p, p + op.Length) == op)
            {
                var r = ParseAddSub(expr, p + op.Length, row, col);
                var lv = value;
                var rv = r.Value;
                switch (op)
                {
                    case ">=":
                        {
                            value = ToNum(lv) >= ToNum(rv);
                            break;
                        }

                    case "<=":
                        {
                            value = ToNum(lv) <= ToNum(rv);
                            break;
                        }

                    case "<>":
                        {
                            value = !Equals(lv, rv);
                            break;
                        }

                    case ">":
                        {
                            value = ToNum(lv) > ToNum(rv);
                            break;
                        }

                    case "<":
                        {
                            value = ToNum(lv) < ToNum(rv);
                            break;
                        }

                    case "=":
                        {
                            value = Equals(lv, rv) || ToNum(lv) == ToNum(rv);
                            break;
                        }
                }

                p = r.Pos;
                break;
            }
        }

        return new FormulaResult
        {
            Value = value,
            Pos = p
        };
    }

    private FormulaResult ParseAddSub(string expr, int pos, int row, int col)
    {
        var result = ParseMulDiv(expr, pos, row, col);
        var parts6 = result;
        var value = parts6.Value;
        var p = parts6.Pos;
        while (p < expr.Length)
        {
            p = SkipSpaces(expr, p);
            if (expr.CharAt(p) == "+")
            {
                var r = ParseMulDiv(expr, p + 1, row, col);
                value = ToNum(value) + ToNum(r.Value);
                p = r.Pos;
            }
            else if (expr.CharAt(p) == "-")
            {
                var r = ParseMulDiv(expr, p + 1, row, col);
                value = ToNum(value) - ToNum(r.Value);
                p = r.Pos;
            }
            else if (expr.CharAt(p) == "&")
            {
                // String concatenation
                var r = ParseMulDiv(expr, p + 1, row, col);
                value = Str(value ?? "") + Str(r.Value ?? "");
                p = r.Pos;
            }
            else
            {
                break;
            }
        }

        return new FormulaResult
        {
            Value = value,
            Pos = p
        };
    }

    private FormulaResult ParseMulDiv(string expr, int pos, int row, int col)
    {
        var result = ParsePower(expr, pos, row, col);
        var parts7 = result;
        var value = parts7.Value;
        var p = parts7.Pos;
        while (p < expr.Length)
        {
            p = SkipSpaces(expr, p);
            if (expr.CharAt(p) == "*")
            {
                var r = ParsePower(expr, p + 1, row, col);
                value = ToNum(value) * ToNum(r.Value);
                p = r.Pos;
            }
            else if (expr.CharAt(p) == "/")
            {
                var r = ParsePower(expr, p + 1, row, col);
                var d = ToNum(r.Value);
                value = d == 0 ? "#DIV/0!" : ToNum(value) / (double)d;
                p = r.Pos;
            }
            else
            {
                break;
            }
        }

        return new FormulaResult
        {
            Value = value,
            Pos = p
        };
    }

    private FormulaResult ParsePower(string expr, int pos, int row, int col)
    {
        var result = ParseUnary(expr, pos, row, col);
        var parts8 = result;
        var value = parts8.Value;
        var p = parts8.Pos;
        p = SkipSpaces(expr, p);
        if (p < expr.Length && expr.CharAt(p) == "^")
        {
            var r = ParseUnary(expr, p + 1, row, col);
            value = Math.Pow(ToNum(value), ToNum(r.Value));
            p = r.Pos;
        }

        return new FormulaResult
        {
            Value = value,
            Pos = p
        };
    }

    private FormulaResult ParseUnary(string expr, int pos, int row, int col)
    {
        pos = SkipSpaces(expr, pos);
        if (expr.CharAt(pos) == "-")
        {
            var r = ParseAtom(expr, pos + 1, row, col);
            return new FormulaResult
            {
                Value = -ToNum(r.Value),
                Pos = r.Pos
            };
        }

        if (expr.CharAt(pos) == "+")
        {
            return ParseAtom(expr, pos + 1, row, col);
        }

        return ParseAtom(expr, pos, row, col);
    }

    private FormulaResult ParseAtom(string expr, int pos, int row, int col)
    {
        pos = SkipSpaces(expr, pos);
        // Parenthesized expression
        if (expr.CharAt(pos) == "(")
        {
            var r = ParseExpression(expr, pos + 1, row, col);
            var p4 = SkipSpaces(expr, r.Pos);
            if (expr.CharAt(p4) == ")")
                p4++;
            return new FormulaResult
            {
                Value = r.Value,
                Pos = p4
            };
        }

        // String literal
        if (expr.CharAt(pos) == "\"")
        {
            var end5 = pos + 1;
            var s = "";
            while (end5 < expr.Length)
            {
                if (expr.CharAt(end5) == "\"")
                {
                    if (expr.CharAt(end5 + 1) == "\"")
                    {
                        s += "\"";
                        end5 += 2;
                        continue;
                    }

                    break;
                }

                s += expr.CharAt(end5++);
            }

            return new FormulaResult
            {
                Value = s,
                Pos = end5 + 1
            };
        }

        // Number
        if (Rx("[0-9.]", "").IsMatch(expr.CharAt(pos)))
        {
            var end6 = pos;
            while (end6 < expr.Length && Rx("[0-9.eE+-]", "").IsMatch(expr.CharAt(end6)) && !(end6 > pos && (expr.CharAt(end6) == "+" || expr.CharAt(end6) == "-") && !Rx("[eE]", "").IsMatch(expr.CharAt(end6 - 1))))
                end6++;
            return new FormulaResult
            {
                Value = ParseFloat(expr.SliceRange(pos, end6)),
                Pos = end6
            };
        }

        // TRUE/FALSE
        if (expr.SliceRange(pos, pos + 4).ToUpperInvariant() == "TRUE")
        {
            return new FormulaResult
            {
                Value = true,
                Pos = pos + 4
            };
        }

        if (expr.SliceRange(pos, pos + 5).ToUpperInvariant() == "FALSE")
        {
            return new FormulaResult
            {
                Value = false,
                Pos = pos + 5
            };
        }

        // Cell/range reference, optionally prefixed with a quoted sheet name.
        // Examples: A1, A1:B5, Sheet1!A1, 'Inputs - Outputs'!$A$1.
        var referenceMatch = expr.SliceRange(pos).MatchGroups(Rx("^(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?", "i"));
        if (referenceMatch != null)
        {
            var reference = referenceMatch.At(0);
            var values = ResolveRange(reference);
            return new FormulaResult
            {
                Value = values.At(0),
                Pos = pos + reference.Length
            };
        }

        // Function call or cell reference
        var end = pos;
        while (end < expr.Length && Rx("[A-Za-z0-9_$!:]", "").IsMatch(expr.CharAt(end)))
            end++;
        var token = expr.SliceRange(pos, end);
        var p = SkipSpaces(expr, end);
        // Function call
        if (expr.CharAt(p) == "(")
        {
            var funcName = token.ToUpperInvariant();
            var args = ParseArgList(expr, p, row, col);
            return new FormulaResult
            {
                Value = CallFunction(funcName, args.Args, row, col),
                Pos = args.Pos
            };
        }

        // Cell reference or range
        if (token.Contains(":") || Rx("^[A-Z]+[0-9]+$", "i").IsMatch(token.ReplaceMatch(Rx("\\$", "g"), "")) || token.Contains("!"))
        {
            var values = ResolveRange(token);
            return new FormulaResult
            {
                Value = values.Count == 1 ? values.At(0) : values.At(0),
                Pos = end
            };
        }

        return new FormulaResult
        {
            Value = token,
            Pos = end
        };
    }

    private FormulaArguments ParseArgList(string expr, int pos, int row, int col)
    {
        pos++;
        List<List<CellValue>> args = [];
        if (SkipSpaces(expr, pos) < expr.Length && expr.CharAt(SkipSpaces(expr, pos)) == ")")
        {
            return new FormulaArguments
            {
                Args = new List<List<CellValue>>(),
                Pos = SkipSpaces(expr, pos) + 1
            };
        }

        while (pos < expr.Length)
        {
            pos = SkipSpaces(expr, pos);
            // Check if this arg is a range reference
            var rangeMatch = expr.SliceRange(pos).MatchGroups(Rx("^(?:(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?\\$?[A-Z]{1,3}\\$?\\d+:\\$?[A-Z]{1,3}\\$?\\d+", "i"));
            if (rangeMatch != null)
            {
                var rangeRef = rangeMatch.At(0);
                args.Add(ResolveRange(rangeRef));
                pos += rangeRef.Length;
            }
            else
            {
                var r = ParseExpression(expr, pos, row, col);
                args.Add(new List<CellValue> { r.Value });
                pos = r.Pos;
            }

            pos = SkipSpaces(expr, pos);
            if (expr.CharAt(pos) == ",")
            {
                pos++;
                continue;
            }

            if (expr.CharAt(pos) == ")")
            {
                pos++;
                break;
            }

            break;
        }

        return new FormulaArguments
        {
            Args = args,
            Pos = pos
        };
    }

    private int SkipSpaces(string s, int pos)
    {
        while (pos < s.Length && s.CharAt(pos) == " ")
            pos++;
        return pos;
    }

    /* Execute a built-in function */
    private CellValue CallFunction(string name, List<List<CellValue>> args, int row, int col)
    {
        List<CellValue> flat(List<List<CellValue>> a)
        {
            return a.SelectMany(items => items).ToList();
        }

        List<double> nums(List<List<CellValue>> a)
        {
            return flat(a).Where(IsNum).Select(ToNum).ToList();
        }

        switch (name)
        {
            case "SUM":
                {
                    return nums(args).Aggregate(0d, (a, b) => a + b);
                }

            case "AVERAGE":
                {
                    var n = nums(args);
                    return n.Count != 0 ? n.Aggregate(0d, (a, b) => a + b) / (double)n.Count : 0;
                }

            case "COUNT":
                {
                    return nums(args).Count;
                }

            case "COUNTA":
                {
                    return flat(args).Where((v) => v != null && v is not CellValue.Text("")).ToList().Count;
                }

            case "COUNTBLANK":
                {
                    return flat(args).Where((v) => v == null || v is CellValue.Text("")).ToList().Count;
                }

            case "MAX":
                {
                    var n = nums(args);
                    return n.Count != 0 ? n.Max() : 0;
                }

            case "MIN":
                {
                    var n = nums(args);
                    return n.Count != 0 ? n.Min() : 0;
                }

            case "ABS":
                {
                    return Math.Abs(ToNum(flat(args).At(0)));
                }

            case "ROUND":
                {
                    var v = ToNum(flat(args).At(0));
                    var d = ToNum(flat(args).At(1) ?? 0);
                    var f = Math.Pow(10, d);
                    return Round(v * f) / (double)f;
                }

            case "ROUNDUP":
                {
                    var v = ToNum(flat(args).At(0));
                    var d = ToNum(flat(args).At(1) ?? 0);
                    var f = Math.Pow(10, d);
                    return (int)Math.Ceiling((double)(v * f)) / (double)f;
                }

            case "ROUNDDOWN":
                {
                    var v = ToNum(flat(args).At(0));
                    var d = ToNum(flat(args).At(1) ?? 0);
                    var f = Math.Pow(10, d);
                    return (int)Math.Floor((double)(v * f)) / (double)f;
                }

            case "INT":
                {
                    return (int)Math.Floor((double)ToNum(flat(args).At(0)));
                }

            case "MOD":
                {
                    return ToNum(flat(args).At(0)) % ToNum(flat(args).At(1));
                }

            case "POWER":
                {
                    return Math.Pow(ToNum(flat(args).At(0)), ToNum(flat(args).At(1)));
                }

            case "SQRT":
                {
                    return Math.Sqrt(ToNum(flat(args).At(0)));
                }

            case "PI":
                {
                    return Math.PI;
                }

            case "RAND":
                {
                    return Random.Shared.NextDouble();
                }

            case "RANDBETWEEN":
                {
                    var lo = ToNum(flat(args).At(0));
                    var hi = ToNum(flat(args).At(1));
                    return (int)Math.Floor((double)(Random.Shared.NextDouble() * (hi - lo + 1))) + lo;
                }

            case "SUMPRODUCT":
                {
                    if (args.Count < 2)
                        return 0;
                    var len = args.At(0).Count;
                    double sum = 0;
                    for (int i = 0; i < len; i++)
                    {
                        double prod = 1;
                        foreach (var a in args)
                        {
                            prod *= ToNum(a.At(i) ?? 0);
                        }

                        sum += prod;
                    }

                    return sum;
                }

            case "SUMIF":
                {
                    var range = args.At(0) ?? [];
                    var criteria = Str(flat(args.SliceRange(1, 2)).At(0) ?? "");
                    var sumRange = args.At(2) ?? range;
                    double sum = 0;
                    for (int i = 0; i < range.Count; i++)
                    {
                        if (MatchCriteria(range.At(i), criteria))
                            sum += ToNum(sumRange.At(i) ?? 0);
                    }

                    return sum;
                }

            case "COUNTIF":
                {
                    var range = args.At(0) ?? [];
                    var criteria = Str(flat(args.SliceRange(1, 2)).At(0) ?? "");
                    return range.Where((v) => MatchCriteria(v, criteria)).ToList().Count;
                }

            case "IF":
                {
                    var cond = flat(args.SliceRange(0, 1)).At(0);
                    var t = flat(args.SliceRange(1, 2)).At(0) ?? true;
                    CellValue f = args.Count > 2 ? flat(args.SliceRange(2, 3)).At(0) ?? false : false;
                    return CellValue.IsTrue(cond) ? t : f;
                }

            case "AND":
                {
                    return flat(args).All((v) => CellValue.IsTrue(v));
                }

            case "OR":
                {
                    return flat(args).Any((v) => CellValue.IsTrue(v));
                }

            case "NOT":
                {
                    return !CellValue.IsTrue(flat(args).At(0));
                }

            case "IFERROR":
                {
                    var v = flat(args.SliceRange(0, 1)).At(0);
                    return v is CellValue.Text && v.ToString().StartsWith("#") ? flat(args.SliceRange(1, 2)).At(0) ?? "" : v;
                }

            case "IFNA":
                {
                    var v = flat(args.SliceRange(0, 1)).At(0);
                    return v is CellValue.Text("#N/A") ? flat(args.SliceRange(1, 2)).At(0) ?? "" : v;
                }

            case "CONCATENATE":
            case "CONCAT":
                {
                    return flat(args).Select((v) => Str(v ?? "")).JoinText("");
                }

            case "TEXTJOIN":
                {
                    var delim = Str(flat(args.SliceRange(0, 1)).At(0) ?? "");
                    var ignoreEmpty = CellValue.IsTrue(flat(args.SliceRange(1, 2)).At(0));
                    var vals = flat(args.SliceRange(2));
                    List<CellValue> filtered = ignoreEmpty ? vals.Where((v) => v != null && v is not CellValue.Text("")).ToList() : vals;
                    return filtered.Select((v) => Str(v ?? "")).JoinText(delim);
                }

            case "LEN":
                {
                    return Str(flat(args).At(0) ?? "").Length;
                }

            case "LEFT":
                {
                    return Str(flat(args).At(0) ?? "").SliceRange(0, (int)(IsNonzero(ToNum(flat(args).At(1))) ? ToNum(flat(args).At(1)) : 1));
                }

            case "RIGHT":
                {
                    var s = Str(flat(args).At(0) ?? "");
                    var n = (int)(IsNonzero(ToNum(flat(args).At(1))) ? ToNum(flat(args).At(1)) : 1);
                    return s.SliceRange(-n);
                }

            case "MID":
                {
                    var s = Str(flat(args).At(0) ?? "");
                    var start = (int)(ToNum(flat(args).At(1)) - 1);
                    var len = (int)ToNum(flat(args).At(2));
                    return s.SliceRange(start, start + len);
                }

            case "UPPER":
                {
                    return Str(flat(args).At(0) ?? "").ToUpperInvariant();
                }

            case "LOWER":
                {
                    return Str(flat(args).At(0) ?? "").ToLowerInvariant();
                }

            case "TRIM":
                {
                    return Str(flat(args).At(0) ?? "").Trim().ReplaceMatch(Rx("\\s+", "g"), " ");
                }

            case "SUBSTITUTE":
                {
                    var s = Str(flat(args).At(0) ?? "");
                    var old = Str(flat(args).At(1) ?? "");
                    var rep = Str(flat(args).At(2) ?? "");
                    return s.SplitParts(old).JoinText(rep);
                }

            case "FIND":
            case "SEARCH":
                {
                    var findText = Str(flat(args).At(0) ?? "");
                    var within = Str(flat(args).At(1) ?? "");
                    var start = (int)(IsNonzero(ToNum(flat(args).At(2))) ? ToNum(flat(args).At(2)) : 1);
                    Func<string, string> fn = name == "SEARCH" ? (s) => s.ToLowerInvariant() : (s) => s;
                    var idx = fn(within).IndexOf(fn(findText), start - 1);
                    return idx >= 0 ? idx + 1 : "#VALUE!";
                }

            case "REPLACE":
                {
                    var s = Str(flat(args).At(0) ?? "");
                    var start = (int)(ToNum(flat(args).At(1)) - 1);
                    var numChars = (int)ToNum(flat(args).At(2));
                    var rep = Str(flat(args).At(3) ?? "");
                    return s.SliceRange(0, start) + rep + s.SliceRange(start + numChars);
                }

            case "REPT":
                {
                    return string.Concat(Enumerable.Repeat(Str(flat(args).At(0) ?? ""), (int)ToNum(flat(args).At(1))));
                }

            case "TEXT":
                {
                    return Str(flat(args).At(0) ?? "");
                }

            case "VALUE":
                {
                    return ToNum(flat(args).At(0));
                }

            case "EXACT":
                {
                    return Str(flat(args).At(0) ?? "") == Str(flat(args).At(1) ?? "");
                }

            case "VLOOKUP":
                {
                    var lookupVal = flat(args.SliceRange(0, 1)).At(0);
                    var table = args.At(1) ?? [];
                    var colIdx = ToNum(flat(args.SliceRange(2, 3)).At(0)) - 1;
                    // We'd need 2D range for this - simplified version
                    return "#N/A";
                }

            case "INDEX":
                {
                    var arr = args.At(0) ?? [];
                    var rowIdx = (int)(ToNum(flat(args.SliceRange(1, 2)).At(0)) - 1);
                    return arr.At(rowIdx) ?? "#REF!";
                }

            case "MATCH":
                {
                    var val = flat(args.SliceRange(0, 1)).At(0);
                    var arr = args.At(1) ?? [];
                    var idx = arr.FindIndex((v) => Equals(v, val) || Str(v) == Str(val));
                    return idx >= 0 ? idx + 1 : "#N/A";
                }

            case "ISBLANK":
                {
                    return flat(args).At(0) == null || flat(args).At(0) is CellValue.Text("");
                }

            case "ISNUMBER":
                {
                    return flat(args).At(0) is CellValue.Number;
                }

            case "ISTEXT":
                {
                    return flat(args).At(0) is CellValue.Text;
                }

            case "ISLOGICAL":
                {
                    return flat(args).At(0) is CellValue.Boolean;
                }

            case "ISERROR":
                {
                    var v = flat(args).At(0);
                    return v is CellValue.Text && v.ToString().StartsWith("#");
                }

            case "ISNA":
                {
                    return flat(args).At(0) is CellValue.Text("#N/A");
                }

            case "TYPE":
                {
                    var v = flat(args).At(0);
                    if (v is CellValue.Number)
                        return 1;
                    if (v is CellValue.Text)
                        return 2;
                    if (v is CellValue.Boolean)
                        return 4;
                    return 1;
                }

            case "ROW":
                {
                    return row;
                }

            case "COLUMN":
                {
                    return col;
                }

            case "NA":
                {
                    return "#N/A";
                }

            case "TODAY":
                {
                    return IsoDateString(DateTime.UtcNow).SliceRange(0, 10);
                }

            case "NOW":
                {
                    return IsoDateString(DateTime.UtcNow);
                }

            case "YEAR":
                {
                    return MakeDate(Str(flat(args).At(0))).ToLocalTime().Year;
                }

            case "MONTH":
                {
                    return MakeDate(Str(flat(args).At(0))).ToLocalTime().Month - 1 + 1;
                }

            case "DAY":
                {
                    return MakeDate(Str(flat(args).At(0))).ToLocalTime().Day;
                }

            case "GETPIVOTDATA":
                {
                    // GETPIVOTDATA(data_field, pivot_table, [field1, item1, ...])
                    // Simplified: returns the data field name as we don't have a live pivot cache
                    var dataField = Str(flat(args.SliceRange(0, 1)).At(0) ?? "");
                    return !string.IsNullOrEmpty(dataField) ? dataField : "#REF!";
                }

            default:
                {
                    return "#NAME?";
                }
        }
    }

    /* Simple criteria matching for SUMIF/COUNTIF (supports >, <, >=, <=, <>, =, plain value) */
    private bool MatchCriteria(CellValue value, string criteria)
    {
        var ops = new List<string>
        {
            ">=",
            "<=",
            "<>",
            ">",
            "<",
            "="
        };
        foreach (var op in ops)
        {
            if (criteria.StartsWith(op))
            {
                var cv = criteria.SliceRange(op.Length);
                var nv = ToNum(value);
                var nc = ToNumber(cv);
                if (!double.IsNaN(nc))
                {
                    switch (op)
                    {
                        case ">=":
                            {
                                return nv >= nc;
                            }

                        case "<=":
                            {
                                return nv <= nc;
                            }

                        case "<>":
                            {
                                return nv != nc;
                            }

                        case ">":
                            {
                                return nv > nc;
                            }

                        case "<":
                            {
                                return nv < nc;
                            }

                        case "=":
                            {
                                return nv == nc;
                            }
                    }
                }

                // String comparison
                switch (op)
                {
                    case "<>":
                        {
                            return Str(value) != cv;
                        }

                    case "=":
                        {
                            return Str(value) == cv;
                        }
                }
            }
        }

        // Exact match
        if (value is CellValue.Number)
            return ((CellValue.Number)value).Value == ToNumber(criteria);
        return Str(value) == criteria;
    }
}

internal record FormulaResult
{
    public CellValue Value { get; set; }
    public int Pos { get; set; }
}

internal record FormulaArguments
{
    public List<List<CellValue>> Args { get; set; }
    public int Pos { get; set; }
}
