using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

// Input is an ephemeral guard, never part of a suggestion or an error message.
internal sealed record StyleGuard(string Workbook, string Sheet, string Address, string ObjectName)
{
    internal static StyleGuard Parse(string? line)
    {
        if (line is not { Length: > 0 and <= 8192 }) throw new ArgumentException();
        var x = JsonSerializer.Deserialize<StyleGuard>(line, Program.Json);
        if (x == null || string.IsNullOrWhiteSpace(x.Workbook) || string.IsNullOrWhiteSpace(x.Sheet)
            || x.Address == null || x.ObjectName == null ||
            (x.Address.Length == 0 && string.IsNullOrWhiteSpace(x.ObjectName))) throw new ArgumentException();
        if (x.Address.Length > 0) Cell.Rectangle(x.Address);
        return x;
    }

    internal bool Matches(string book, string sheet, string address, string name) =>
        Workbook == book && Sheet == sheet &&
        (Address.Length > 0 ? address.Length > 0 && name.Length == 0 && Address == address :
            address.Length == 0 && ObjectName.Length > 0 && ObjectName == name);
}

internal sealed record StyleResult(string Kind, int Rows, int Cols, int Sampled,
    Dictionary<string,object> Suggested, string[] Warnings)
{
    public bool Ok => true;
}
internal sealed class StyleUnavailable(string message) : Exception(message);
internal readonly record struct StyleFace(string? Font, int? Size, bool? Bold = null,
    string? Background = null, string? Foreground = null);
internal readonly record struct StyleSeries(string Name, string? Color);
internal readonly record struct StyleColumn(string Label, bool Numeric, string? Format);

// Only the keys below and fixed diagnostics are serialized. Cell and series
// labels classify the data locally. Never use labels as keys, notes or errors.
internal static class SampleStyle
{
    internal const int MaxRows = 6, MaxCols = 16, MaxSeries = 12;
    internal const string Failed = "无法读取样式。请重新选择普通图表或含表头的连续区域，退出单元格编辑后重试。";

    internal static nint Window(string text) =>
        uint.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n != 0
            ? (nint)n : throw new ArgumentException();

    static string Normal(string s)
    {
        if (s.Length > 80 || s.TrimStart().StartsWith('=') || s.Any(char.IsControl)) return "";
        string value = s.Trim().ToLowerInvariant().Replace(" ", "").Replace("_", "")
            .Replace("（","(").Replace("）",")");
        return Regex.Replace(value, @"(?:\((?:usd|cny|rmb|元|美元|人民币)\)|usd|cny|rmb|美元|人民币|元)$", "");
    }
    static string? Role(string label)
    {
        string name = Normal(label);
        if (Regex.IsMatch(name, "率|比|占|数|量|笔|编号|编码|次数|单价|%|^id|count|rate|pct|share|growth|qty"))
            return null;
        if (name is "净成交" or "净支付" or "净销售" or "net" or "netsales" or "netgmv" or "netrevenue" or "netamount"
            || name.Contains("净成交额") || name.Contains("净销售额") || name.Contains("净支付额")) return "netColor";
        if (name is "退款" or "退货额" or "refund" or "refunds" or "refundamount" or "refundvalue"
            || name.Contains("退款额") || name.Contains("退款金额")) return "refundColor";
        if (name is "支付" or "成交" or "销售" or "gmv" or "sales" or "revenue" or "payment" or "payments"
            or "paid" or "paidamount" or "paymentamount" or "grosssales" or "grossgmv"
            || name.Contains("支付额") || name.Contains("支付金额") || name.Contains("成交额") || name.Contains("销售额"))
            return "primaryColor";
        return null;
    }

    static bool IsAmount(string name) =>
        Role(name) != null || name is "金额" or "价格" or "客单价" or "单价" or "售价" or "总价"
            or "amount" or "price" or "unitprice" or "orderamount" or "aov" or "asp"
        || Regex.IsMatch(name, @"^(?:订单|商品|折扣|优惠|实付|到账|成交|销售|收入|原始|应付|净|总|平均|实际)(?:金额|价格|单价|客单价)$");
    static bool Excluded(string name) =>
        name != "paid" && Regex.IsMatch(name, @"编号|编码|数量|单量|笔数|人数|件数|次数|单数|场数|序号|时长|用户数|销量|访客|uv|count|qty|identifier|id$|^id");
    static bool Known(string raw)
    {
        string name=Normal(raw);
        return IsAmount(name) || Excluded(name) || Regex.IsMatch(name,"日期|周次|月份|名称|时间|站点|品类|地区|类目|卖家|占比|率$|^date$|^category$|^week$|^month$");
    }

    internal static bool HasHeader(StyleColumn[] cols, bool structured)
    {
        var names=cols.Where(c => !string.IsNullOrEmpty(Normal(c.Label))).ToArray();
        if (names.Length == 0 || names.Length*2 < cols.Length ||
            names.Select(c => c.Label.Trim()).Distinct(StringComparer.OrdinalIgnoreCase).Count() != names.Length) return false;
        return structured || names.Count(c => Known(c.Label)) >= 2 ||
            names.Any(c => c.Numeric && Known(c.Label)) || names.Count(c => c.Numeric) >= 2;
    }

    internal static (string Key,object Value)? Number(StyleColumn column)
    {
        if (!column.Numeric || column.Format is not {Length:>0 and <=255} code) return null;
        string label = Normal(column.Label);
        if (string.IsNullOrWhiteSpace(label) || Excluded(label)) return null;
        string fmt = code.Split(';')[0].Trim().ToLowerInvariant();
        string date = fmt.Replace("\\-", "-").Replace("\\/", "/").Replace("\"-\"", "-").Replace("\"/\"", "/");
        if (date is "yyyy-mm-dd" or "yyyy/mm/dd" or "yyyy-mm") return ("dateFormat", date);
        // Quoted text, currency tags and accounting spacing are not digits.
        fmt = Regex.Replace(fmt, @"""[^""]*""|\[\$[^\]]*\]|[_*].|\\[$¥￥€£ ]|[ $¥￥€£]", "");
        var m = Regex.Match(fmt, @"^(?:#,##)?0(?:\.(0{1,4}))?(%?)\z");
        if (!m.Success) return null;
        int decimals = m.Groups[1].Length;
        if (m.Groups[2].Length != 0) return ("percentDecimals", decimals);
        return IsAmount(label) ? ("amountDecimals", decimals) : null;
    }
    internal static string? ReadRgb(object? raw) => raw switch
    {
        int x when x is >=0 and <=0xFFFFFF => Cells.HexColor(x),
        double x when x is >=0 and <=0xFFFFFF && x==Math.Truncate(x) => Cells.HexColor((int)x),
        _ => null
    };
    static bool ValidColor(string? color) => color != null && Regex.IsMatch(color, @"^#[0-9A-Fa-f]{6}\z");
    internal static string? FontName(string? name) =>
        name is {Length:>=1 and <=31} && name.Any(char.IsLetter) &&
        Regex.IsMatch(name, @"^[\p{L}\p{M}0-9 .-]+\z") ? name.Trim() : null;

    static void Consensus(Dictionary<string,object> result, string key, IEnumerable<object?> samples)
    {
        var all = samples.ToArray();
        var mode = all.Where(x => x != null).GroupBy(x => x).OrderByDescending(g => g.Count()).FirstOrDefault();
        if (mode?.Key != null && mode.Count()*2 > all.Length) result.Add(key,mode.Key);
    }
    static void Face(Dictionary<string,object> result, string prefix, StyleFace[] faces)
    {
        Consensus(result,prefix+"Font",faces.Select(f => FontName(f.Font)));
        Consensus(result,prefix+"Size",faces.Select(f => f.Size is >=6 and <=48 ? (object)f.Size.Value : null));
        if (prefix != "header") return;
        Consensus(result,"headerBold",faces.Select(f=>(object?)f.Bold));
        Consensus(result,"headerColor",faces.Select(f=>ValidColor(f.Background)?f.Background:null));
        Consensus(result,"headerTextColor",faces.Select(f=>ValidColor(f.Foreground)?f.Foreground:null));
    }

    internal static StyleResult Range(int rows, StyleColumn[] columns, StyleFace[] header, StyleFace[] body,
        bool structured, bool capped)
    {
        var result = new Dictionary<string,object>();
        var notes = new List<string>();
        if (rows is <1 or >MaxRows || columns.Length is <1 or >MaxCols || !HasHeader(columns,structured))
            throw new StyleUnavailable("未能确认表头。请选中表头和几行数据后重新取样。");
        if (capped) notes.Add("只检查区域左上角最多 6 行、16 列。");
        Face(result,"header",header);
        Face(result,"body",body);
        var formats = columns.Select(Number).Where(x=>x.HasValue).Select(x=>x.GetValueOrDefault())
            .GroupBy(pair => pair.Key);
        foreach (var group in formats)
        {
            var candidates=group.Select(x=>x.Value).Distinct().ToList();
            if (candidates.Count == 1) result[group.Key]=candidates[0];
            else if (!notes.Contains("同类列的格式不一致，已跳过冲突项。")) notes.Add("同类列的格式不一致，已跳过冲突项。");
        }
        if (!result.ContainsKey("amountDecimals") && !result.ContainsKey("percentDecimals") && !result.ContainsKey("dateFormat"))
            notes.Add("没有识别出可靠的金额、百分比或日期格式。");
        if (!result.ContainsKey("headerColor") || !result.ContainsKey("bodyFont"))
            notes.Add("部分配色或字体无法确定，未提取的设置保持不变。");
        if (result.Count==0) throw new StyleUnavailable(Failed);
        return new StyleResult("range",rows,columns.Length,rows*columns.Length,result,notes.ToArray());
    }

    internal static StyleResult Chart(StyleSeries[] series,bool capped)
    {
        if (series.Length is <1 or >MaxSeries) throw new StyleUnavailable(Failed);
        var result=new Dictionary<string,object>();
        var warnings=new List<string>();
        if (capped) warnings.Add("仅检查前 12 个可见系列。");
        var groups=series.Where(x=>ValidColor(x.Color)).GroupBy(x=>Role(x.Name));
        bool conflict=false;
        foreach(var g in groups)
        {
            if (g.Key==null) continue;
            var colors=g.Select(x=>x.Color!).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
            if (colors.Length==1) result[g.Key]=colors[0];
            else conflict=true;
        }
        if (result.Count==0 && !conflict && ValidColor(series[0].Color) && Role(series[0].Name)==null)
        {
            result["primaryColor"]=series[0].Color!;
            warnings.Add("未识别系列含义，仅将首个系列的颜色作为候选主色，请确认。");
        }
        if (result.Count==0) throw new StyleUnavailable("未匹配到明确的系列配色。请选中普通折线图、柱形图、条形图或面积图。");
        if (conflict || series.Any(x=>!ValidColor(x.Color)) || (series.Length>1 && series.Any(x=>Role(x.Name)==null))) warnings.Add("未采用含义不明、配色冲突或颜色不可读的系列。");
        return new StyleResult("chart",1,series.Length,series.Length,result,warnings.ToArray());
    }
}
