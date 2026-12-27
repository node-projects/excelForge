global using System.Text;
global using System.Text.RegularExpressions;
global using System.Security.Cryptography;
global using System.Globalization;
global using System.Text.Json;
using System.Text.Json.Serialization;

[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("Test")]
namespace ExcelForge;

internal static class Conversions
{
    internal static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    internal static string Str(object value) => value switch
    {
        null => "undefined",
        bool b => b ? "true" : "false",
        double d => FormatNumber(d),
        DateTime date => DateString(date),
        IFormattable v => v.ToString(null, Invariant),
        _ => value.ToString()
    };
    static string DateString(DateTime date)
    {
        var local = date.ToLocalTime();
        var zone = TimeZoneInfo.Local;
        var name = zone.IsDaylightSavingTime(local) ? zone.DaylightName : zone.StandardName;
        if (zone.Id is "UTC" or "Etc/UTC")
            name = "Coordinated Universal Time";
        var offset = local.ToString("zzz", Invariant).Replace(":", "");
        return local.ToString("ddd MMM dd yyyy HH:mm:ss", Invariant) + " GMT" + offset + " (" + name + ")";
    }

    static string FormatNumber(double n)
    {
        if (n == 0)
            return "0";
        string s = n.ToString("R", Invariant);
        var p = s.Split('E');
        if (p.Length == 1)
            return s;
        int exp = int.Parse(p[1]);
        if (exp < -6 || exp >= 21)
            return p[0] + "e" + (exp >= 0 ? "+" : "") + exp;
        string digits = p[0].TrimStart('-').Replace(".", "");
        return (n < 0 ? "-" : "") + (exp < 0 ? "0." + new string('0', -1 - exp) + digits : exp + 1 >= digits.Length ? digits.PadRight(exp + 1, '0') : digits.Insert(exp + 1, "."));
    }

    internal static bool IsNonzero(double? value) => value is double d && d != 0 && !double.IsNaN(d);
    internal static int Round(double n) => (int)Math.Floor(n + 0.5);
    internal static string Radix(int value, int radix) => Convert.ToString(value, radix);
    internal static int ParseInt(string value, int radix = 10)
    {
        if (radix == 16)
            return Convert.ToInt32(value, 16);
        return int.TryParse(value, NumberStyles.Integer, Invariant, out var i) ? i : 0;
    }

    internal static double ParseFloat(string value) => double.TryParse(value, NumberStyles.Float, Invariant, out var d) ? d : double.NaN;
    internal static double ToNumber(string value) => string.IsNullOrWhiteSpace(value) ? 0 : ParseFloat(value);
    internal static string ToFixed(double value, int decimals) => value.ToString("F" + decimals, Invariant);
    internal static string ToExponential(double value, int decimals) => Regex.Replace(value.ToString("e" + decimals, Invariant), @"e([+-])0+(\d+)", "e$1$2");
    internal static string CharString(int n) => ((char)n).ToString();
    internal static string CharString(params int[] codes) => new(codes.Select(x => (char)x).ToArray());
    internal static string CharAt(this string s, int i) => i < 0 || i >= s.Length ? null : s[i].ToString();
    internal static string IsoDateString(DateTime date) => date.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", Invariant);
    internal static DateTime MakeDate(DateTime d) => d;
    internal static DateTime MakeDate(string s) => DateTime.Parse(s, Invariant, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal);
    internal static DateTime MakeDate(int year, int month, int day) => new(year, month + 1, day, 0, 0, 0, DateTimeKind.Local);
    internal static DateTime MakeDate(double ms) => DateTime.UnixEpoch.AddMilliseconds(ms);
    internal static double Milliseconds(DateTime d) => (d.ToUniversalTime() - DateTime.UnixEpoch).TotalMilliseconds;
    internal static double UtcMilliseconds(int year, int month, int day) => Milliseconds(new DateTime(year, month + 1, day, 0, 0, 0, DateTimeKind.Utc));
    internal static string Atob(string s) => Encoding.Latin1.GetString(Convert.FromBase64String(s));
    internal static string Btoa(string s) => Convert.ToBase64String(Encoding.Latin1.GetBytes(s));
    internal static byte[] Bytes(IEnumerable<int> a) => a.Select(x => (byte)x).ToArray();
    internal static byte[] Bytes(IEnumerable<byte> a) => a.ToArray();
    internal static int[] Ints(IEnumerable<int> a) => a.ToArray();
    internal static T[] Filled<T>(this T[] a, T value)
    {
        Array.Fill(a, value);
        return a;
    }

    internal static V? GetOptional<K, V>(this Dictionary<K, V> d, K key)
        where V : struct => d.TryGetValue(key, out var v) ? v : null;
    internal static T At<T>(this IReadOnlyList<T> a, int index) => index >= 0 && index < a.Count ? a[index] : default;
    internal static T Pop<T>(this List<T> a)
    {
        if (a.Count == 0)
            return default;
        var item = a[^1];
        a.RemoveAt(a.Count - 1);
        return item;
    }

    internal static T Shift<T>(this List<T> a)
    {
        if (a.Count == 0)
            return default;
        var item = a[0];
        a.RemoveAt(0);
        return item;
    }

    internal static void Unshift<T>(this List<T> a, T value) => a.Insert(0, value);
    internal static void AddItems<T>(this List<T> a, params T[] items) => a.AddRange(items);
    internal static string JoinText<T>(this IEnumerable<T> items, string separator = ",") => string.Join(separator, items.Select(t => t == null ? "" : Str(t)));
    internal static List<T> Sorted<T>(this List<T> items, Func<T, T, double> cmp)
    {
        var sorted = items.OrderBy(t => t, Comparer<T>.Create((a, b) => Math.Sign(cmp(a, b)))).ToList();
        items.Clear();
        items.AddRange(sorted);
        return items;
    }

    internal static List<T> Sorted<T>(this List<T> items)
    {
        items.Sort();
        return items;
    }

    internal static void ForEach<T>(this List<T> items, Action<T, int> apply)
    {
        for (int i = 0; i < items.Count; i++)
            apply(items[i], i);
    }

    internal static List<T> Concat<T>(this List<T> items, List<T> other) => [.. items, .. other];
    static int Bound(int i, int n) => Math.Clamp(i < 0 ? n + i : i, 0, n);
    internal static string SliceRange(this string s, int start = 0, int? end = null)
    {
        int i = Bound(start, s.Length);
        return s[i..Math.Max(i, Bound(end ?? s.Length, s.Length))];
    }

    internal static string SubstringRange(this string s, int start, int? end = null) => s.SliceRange(start, end);
    internal static T[] SliceRange<T>(this T[] s, int start = 0, int? end = null)
    {
        int i = Bound(start, s.Length);
        return s[i..Math.Max(i, Bound(end ?? s.Length, s.Length))];
    }

    internal static List<T> SliceRange<T>(this List<T> s, int start = 0, int? end = null)
    {
        int i = Bound(start, s.Count);
        return s.GetRange(i, Math.Max(0, Bound(end ?? s.Count, s.Count) - i));
    }

    internal static bool StartsWith(this string s, string token, int start) => s.AsSpan(start).StartsWith(token, StringComparison.Ordinal);
    internal static List<string> SplitParts(this string s, string delimiter, int limit = int.MaxValue) => (delimiter == "" ? s.Select(c => c.ToString()) : s.Split(delimiter)).Take(limit).ToList();
    internal static List<string> SplitParts(this string s, Regex r) => r.Split(s).ToList();
    internal static string ReplaceMatch(this string s, string needle, string replacement)
    {
        int idx = s.IndexOf(needle, StringComparison.Ordinal);
        return idx < 0 ? s : s[..idx] + replacement + s[(idx + needle.Length)..];
    }

    internal static string ReplaceMatch(this string s, Regex r, string replacement) => r.Replace(s, replacement, Limit(r));
    internal static string ReplaceMatch(this string s, Regex r, Func<string, string> replace) => r.Replace(s, m => replace(m.Value), Limit(r));
    internal static string ReplaceMatch(this string s, Regex r, Func<string, string, string> replace) => r.Replace(s, m => replace(m.Value, m.Groups[1].Value), Limit(r));
    internal static string ReplaceMatch(this string s, Regex r, Func<string, string, string, string> replace) => r.Replace(s, m => replace(m.Value, m.Groups[1].Value, m.Groups[2].Value), Limit(r));
    internal static string[] MatchGroups(this string s, Regex r)
    {
        if (Limit(r) == 1)
            return Groups(r.Match(s));
        var all = r.Matches(s);
        return all.Count == 0 ? null : all.Select(m => m.Value).ToArray();
    }

    static string[] Groups(Match m) => !m.Success ? null : m.Groups.Cast<Group>().Select(g => g.Success ? g.Value : null).ToArray();
    internal sealed class SearchPattern(string pattern, RegexOptions options, bool global) : Regex(pattern, options, TimeSpan.FromSeconds(10))
    {
        internal bool Global { get; } = global;
        internal IEnumerable<string[]> MatchRows(string text)
        {
            foreach (Match match in Matches(text))
                yield return Groups(match);
        }
    }

    internal static string ReplaceMatch(this string s, Regex r, Func<string, int, string> replace) => r.Replace(s, m => replace(m.Value, m.Index), Limit(r));
    internal static string ReplaceMatch(this string s, Regex r, Func<string, string, string, string, string, string> replace) => r.Replace(s, m => replace(m.Value, m.Groups[1].Value, m.Groups[2].Value, m.Groups[3].Value, m.Groups[4].Value), Limit(r));
    static int Limit(Regex r) => r is SearchPattern { Global: true } ? -1 : 1;
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<(string, string), SearchPattern> Patterns = new();

    internal static SearchPattern Rx(string pattern, string flags = "")
    {
        if (Patterns.TryGetValue((pattern, flags), out var cached)) return cached;
        var regex = new SearchPattern(pattern, RegexOptions.CultureInvariant | RegexOptions.ECMAScript | (flags.Contains('i') ? RegexOptions.IgnoreCase : 0) | (flags.Contains('m') ? RegexOptions.Multiline : 0), flags.Contains('g'));
        if (Patterns.Count < 512) Patterns.TryAdd((pattern, flags), regex);
        return regex;
    }
    static readonly JsonSerializerOptions jsonOptions = new()
    {
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };
    internal static string Json<T>(T value) => JsonSerializer.Serialize(value, jsonOptions);
    internal static T ParseJson<T>(string text) => JsonSerializer.Deserialize<T>(text, jsonOptions);
    internal static List<K> Keys<K, V>(Dictionary<K, V> d) => d.Keys.ToList();
    internal static List<KeyValuePair<K, V>> Entries<K, V>(Dictionary<K, V> d) => d.ToList();
}
