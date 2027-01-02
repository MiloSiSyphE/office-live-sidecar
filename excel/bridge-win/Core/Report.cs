using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal static partial class ChartRules
{
    internal static string[]? Strings(JsonElement input, string key) => input.TryGetProperty(key, out var array)
        ? array.EnumerateArray().Select(v=>v.GetString()!).ToArray() : null;

    internal static void Validate(JsonElement input, bool verify)
    {
        string? Text(string key) => input.TryGetProperty(key, out var value) ? value.GetString() : null;
        var names = Strings(input, verify ? "expected_series" : "series_names");
        if (names != null && names.Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length)
            throw new ArgumentException("Choose unique series names.");
        if (verify)
        {
            var (a,b) = Cell.Rectangle(Text("range")!);
            if ((long)(b.Row-a.Row+1)*(b.Col-a.Col+1) > 500)
                throw new ArgumentException("Limit report checks to 500 cells.");
            if (Text("chart_name") == null && (names != null || Text("chart_sheet") != null))
                throw new ArgumentException("Supply chart_name to verify a chart.");
            if (names != null) Source(Text("range"),null,"line",names.Length);
            return;
        }

        string? range = Text("source_range"), pivot = Text("pivot_name");
        string type = Text("chart_type")!;
        Source(range, pivot, type, names?.Length);
        var colors = Strings(input,"series_colors");
        if (pivot != null && (names != null || colors != null || input.TryGetProperty("line_width",out _)))
            throw new ArgumentException("Individual series options require a regular source_range.");
        if (colors != null)
        {
            if (VisualRules.SeriesLayer(TypeId(type)) == null) throw new ArgumentException("Do not flatten pie or doughnut slice colors.");
            var (a,b) = Cell.Rectangle(range!);
            if (colors.Length != (names?.Length ?? b.Col-a.Col))
                throw new ArgumentException("Supply one #RRGGBB per selected series.");
            foreach (string hex in colors) Cells.OleColor(hex);
        }
        if (input.TryGetProperty("line_width",out var width) &&
            (VisualRules.SeriesLayer(TypeId(type)) != "Line" || width.GetDouble() is < 0.25 or > 10))
            throw new ArgumentException("Use line_width from 0.25 to 10 for line charts.");
        if (type is "pie" or "doughnut" && (Text("axis_format") != null || Text("axis_title") != null || input.TryGetProperty("gridlines",out _)))
            throw new ArgumentException("This chart has no axes.");
        LiteralLabels(input, true);
    }

    internal static void LiteralLabels(JsonElement input, bool create)
    {
        foreach (var key in new[] {"title","chart_name","axis_title","axis_format","label_format"})
        {
            if (key == "chart_name" && !create) continue;
            if (input.TryGetProperty(key,out var field) && field.GetString() is string text &&
                (text.Length > (key == "chart_name" ? 128 : 255) || text.Any(char.IsControl) || text.TrimStart().StartsWith('=')))
                throw new ArgumentException($"Use short literal text for {key}.");
        }
    }

    internal static int[] Columns(int firstCol, object?[] headers, string[]? requested)
    {
        if (requested == null) return Enumerable.Range(firstCol+1, headers.Length-1).ToArray();
        var columns = new List<int>();
        foreach (var name in requested)
        {
            var matches = Enumerable.Range(1,headers.Length-1)
                .Where(i=>string.Equals(Convert.ToString(headers[i],CultureInfo.InvariantCulture),name,StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new ArgumentException($"在数据区域的表头中找到了 {matches.Length} 个「{name}」，需要恰好一个。请检查区域是否包含表头及列名是否一致。");
            columns.Add(firstCol + matches[0]);
        }
        return columns.ToArray();
    }

    // Match all three SERIES arguments, with or without local workbook
    // qualification. Never use a substring match that confuses D with AD.
    internal static bool Bound(string formula, string book, string sheet, Cell first, Cell last, int col, int index)
    {
        string Prefix(string name) => "(?:" + Regex.Escape(name) + "|'" + Regex.Escape(name.Replace("'","''")) + "')";
        var prefix = "(?:" + Prefix(sheet) + "|" + Prefix($"[{book}]{sheet}") + ")!";
        string A1(int row,int column) => @"\$?" + Cell.Column(column) + @"\$?" + row.ToString(CultureInfo.InvariantCulture);
        string Span(int column)
        {
            string a = A1(first.Row+1,column), b = A1(last.Row,column);
            return prefix+a+(a==b ? "(?::"+b+")?" : ":"+b);
        }
        string source = prefix + A1(first.Row,col) + "," + Span(first.Col) + "," + Span(col);
        return Regex.IsMatch(formula, @"\A=SERIES\(" + source + "," + index + @"\)\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
    }
}
