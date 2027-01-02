using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace ExcelLive;

internal sealed record AdvancedStep(string Sheet, string Action, string? Range = null, string? Chart = null,
    string? Series = null, string? Axis = null, string[]? Items = null, string? Text = null, double? Number = null,object? Expected = null)
{
    internal string Target => Sheet+"!"+(Chart != null ? Chart+" / "+Series : Range);
}

// This is a tiny declarative interpreter. No powershell.exe, runspace, expression
// evaluation, variable interpolation, file references or dynamic COM dispatch.
internal static class AdvancedSpec
{
    internal const int Limit = 32;
    static readonly string[] Actions = ["list","ratio","row_height","column_width","one_page","series_axis","number_format","fill"];
    internal static readonly Tool Definition = new("advanced_batch",
        "Advanced Chat only. One exact approval for 1–32 steps on ONE named sheet, including all list and ratio validations. " +
        "Do not ask for another confirmation or pass confirm. Requires a pre-edit snapshot. Existing valid inputs are preserved unless both expected and value are supplied for a guarded change. " +
        "No shell or arbitrary scripts. Respect a denied request. On failure read every step result. " +
        "To retry unfinished steps after resolving the cause submit the SAME batch with the latest retry_token.",
        true,
        new("sheet","Exact existing worksheet in the referenced workbook."),
        new("steps","An ordered array, or instead provide restricted_ps.","advanced_steps",true),
        new("restricted_ps","Only with separate approval. Prefer typed steps. No PowerShell host. Allowed assignments on the declared sheet, one per line: $sheet.Range('B2').RowHeight = 22 or ColumnWidth = 16, $sheet.ChartObjects('Trend').Chart.SeriesCollection('Sales').AxisGroup = 2, or all four consecutive $sheet.PageSetup properties PrintArea = 'A1:P35', Zoom = $false, FitToPagesWide = 1, FitToPagesTall = 1.",Optional:true),
        new("retry_token","Only to resume the exact same, previously failed batch on the same live workbook.",Optional:true));

    public static object Schema() => new
    {
        type="array", minItems=1, maxItems=Limit,
        description="Use one step per control. Apply to the specified sheet. List and ratio cells must be single, unmerged and not formulas.",
        items=new {
            type="object", required=new[]{"action"}, additionalProperties=false,
            properties=new Dictionary<string,object>{
                ["action"]=new {type="string",@enum=Actions},
                ["range"]=new {type="string",description="Local A1 rectangle except series_axis. Use a single cell for list/ratio. Size changes affect entire rows/columns. one_page sets print area and fits to one page."},
                ["items"]=new {type="array",minItems=2,maxItems=64,items=new{type="string"},description="List only. Unique literal options, no commas, semicolons or formula prefixes. Total length <= 255."},
                ["expected"]=new {type=new[]{"string","number"},description="Existing list/ratio input to replace. Only with value. Already-applied changes are idempotent."},
                ["value"]=new {type=new[]{"string","number"},description="Defaults for empty inputs: optional exact list item or ratio 0..1. Otherwise required: row height 1..409 points, column width 1..255, format code or #RRGGBB."},
                ["chart"]=new {type="string",description="series_axis only. Embedded chart name."},
                ["series"]=new {type="string",description="series_axis only. Exact unique series name."},
                ["axis"]=new {type="string",@enum=new[]{"primary","secondary"}}
            }
        }
    };

    public static void ValidateSteps(JsonElement value)
    {
        if (value.ValueKind!=JsonValueKind.Array || value.GetArrayLength() is <1 or >Limit)
            throw new ArgumentException("Expected 1–32 advanced steps.");
        foreach (var item in value.EnumerateArray()) _=ParseStep("",item);
    }

    static string Label(string? text,int limit=255)
    {
        if (string.IsNullOrWhiteSpace(text) || text.Length>limit || text!=text.Trim() ||
            text.Any(c=>char.IsControl(c)||char.GetUnicodeCategory(c) is UnicodeCategory.Format or UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator))
            throw new ArgumentException("Use a short non-empty literal without control or surrounding whitespace.");
        return text;
    }

    static string SheetName(string? text)
    {
        var s=Label(text,31);
        if (s.IndexOfAny(['[',']','*','?',':','/','\\'])>=0)
            throw new ArgumentException("Expected a single worksheet name.");
        return s;
    }

    static string A1(string? text)
    {
        var (a,b)=Cell.Rectangle(Label(text,32));
        if ((long)(b.Row-a.Row+1)*(b.Col-a.Col+1)>10000)
            throw new ArgumentException("Limit each advanced range to 10,000 cells.");
        return a==b?a.ToString():$"{a}:{b}";
    }

    static AdvancedStep Size(string sheet,string action,string address,double value)
    {
        if (!double.IsFinite(value)||value<1||value>(action=="row_height"?409:255))
            throw new ArgumentException("Row height must be 1–409 pt and column width 1–255 characters.");
        return new(sheet,action,address,Number:value);
    }

    static AdvancedStep ParseStep(string sheet,JsonElement item)
    {
        if (item.ValueKind!=JsonValueKind.Object) throw new ArgumentException("Expected an object per step.");
        var fields=new Dictionary<string,JsonElement>(StringComparer.Ordinal);
        foreach (var pair in item.EnumerateObject())
            if (!fields.TryAdd(pair.Name,pair.Value)) throw new ArgumentException("Duplicate step field.");
        string Read(string key) => fields.TryGetValue(key,out var v) && v.ValueKind==JsonValueKind.String
            ?Label(v.GetString()):throw new ArgumentException("Missing or invalid "+key);
        double Number(string key="value") => fields.TryGetValue(key,out var v) && v.ValueKind==JsonValueKind.Number &&
            v.TryGetDouble(out double d) && double.IsFinite(d) ?d:throw new ArgumentException("Expected numeric value.");
        string action=Read("action");
        if (!Actions.Contains(action)) throw new ArgumentException("Unsupported advanced action.");
        string[] allowed=action switch {
            "series_axis"=>["action","chart","series","axis"],
            "one_page"=>["action","range"],
            "list"=>["action","range","items","value","expected"],
            "ratio"=>["action","range","value","expected"],
            _=>["action","range","value"]
        };
        if (fields.Keys.Any(key=>!allowed.Contains(key))) throw new ArgumentException("Unexpected field for "+action);
        if (action=="series_axis")
        {
            string axis=Read("axis");
            if (axis is not ("primary" or "secondary")) throw new ArgumentException("Choose primary or secondary.");
            return new(sheet,action,Chart:Read("chart"),Series:Read("series"),Axis:axis);
        }
        string range=A1(Read("range"));
        if (action is "list" or "ratio" && range.Contains(':'))
            throw new ArgumentException("Use a single input cell for each validation.");
        bool match=fields.ContainsKey("expected");
        if (match && !fields.ContainsKey("value")) throw new ArgumentException("Supply value with expected.");
        switch (action)
        {
            case "list":
                if (!fields.TryGetValue("items",out var options)||options.ValueKind!=JsonValueKind.Array||
                    options.GetArrayLength() is <2 or >64)
                    throw new ArgumentException("Provide 2 to 64 options.");
                var items=options.EnumerateArray().Select(v=>Label(v.ValueKind==JsonValueKind.String?v.GetString():null)).ToArray();
                if (items.Any(s=>s[0] is '=' or '+' or '-' or '@' or '\'' or '"' || s.Contains(',') || s.Contains(';') || s.Contains('"')) ||
                    string.Join(',',items).Length>255 || items.Distinct(StringComparer.OrdinalIgnoreCase).Count()!=items.Length)
                    throw new ArgumentException("Only unique literal list items, no formula prefixes, separators or quotes, 255 characters total.");
                string? value=fields.ContainsKey("value")?Read("value"):null;
                if (value!=null&&!items.Contains(value)) throw new ArgumentException("Default is not a list option.");
                string? before=match?Read("expected"):null;
                if (before!=null && !items.Contains(before)) throw new ArgumentException("Existing option must belong to items.");
                return new(sheet,action,range,Items:items,Text:value,Expected:before);
            case "ratio":
                double? val=fields.ContainsKey("value")?Number():null;
                if (val is <0 or >1) throw new ArgumentException("Expected a ratio between zero and one.");
                double? original=match?Number("expected"):null;
                if (original is <0 or >1) throw new ArgumentException("Expected prior ratio between zero and one.");
                return new(sheet,action,range,Number:val,Expected:original);
            case "one_page": return new(sheet,action,range);
            case "row_height" or "column_width": return Size(sheet,action,range,Number());
            default:
                string format=Read("value");
                if (action=="fill") _=Cells.OleColor(format);
                else if (format.StartsWith('=')||format.Length>100) throw new ArgumentException("Expected a short literal number format.");
                return new(sheet,action,range,Text:format);
        }
    }

    static readonly Regex Assignment = new(
        """\A[ \t]*\$sheet\.Range\('(?<range>[a-zA-Z0-9:$]{2,32})'\)\.(?<property>RowHeight|ColumnWidth)[ \t]*=[ \t]*(?<value>[0-9]{1,3}(?:\.[0-9]{1,4})?)[ \t]*\z""",
        RegexOptions.CultureInvariant|RegexOptions.NonBacktracking,TimeSpan.FromSeconds(1));

    static readonly Regex ChartAssignment = new(
        """\A[ \t]*\$sheet\.ChartObjects\('(?<chart>[^'\r\n]+)'\)\.Chart\.SeriesCollection\('(?<series>[^'\r\n]+)'\)\.AxisGroup[ \t]*=[ \t]*(?<axis>[12])[ \t]*\z""",
        RegexOptions.CultureInvariant|RegexOptions.NonBacktracking,TimeSpan.FromSeconds(1));

    static readonly Regex PageAssignment = new(
        """\A[ \t]*\$sheet\.PageSetup\.PrintArea[ \t]*=[ \t]*'(?<range>[a-zA-Z0-9:$]{2,32})'[ \t]*\z""",
        RegexOptions.CultureInvariant|RegexOptions.NonBacktracking,TimeSpan.FromSeconds(1));

    static bool PageSetting(string line,string name,string literal)
    {
        var pair=line.Split('=');
        return pair.Length==2 && pair[0].Trim(' ','\t')=="$sheet.PageSetup."+name && pair[1].Trim(' ','\t')==literal;
    }

    static IReadOnlyList<AdvancedStep> Script(string sheet,string source)
    {
        const string problem="仅支持固定 $sheet 上的行高、列宽、命名图表系列轴组及完整的四行单页打印设置。已禁用 PowerShell 执行和任意表达式。";
        if (source.Length is 0 or >8192) throw new ArgumentException(problem);
        var lines=source.Replace("\r\n","\n").TrimEnd('\n').Split('\n');
        if (lines.Length>Limit) throw new ArgumentException("Maximum 32 assignments.");
        var result=new List<AdvancedStep>();
        // Compile the entire source before dispatch. Never send text to an
        // evaluator, invoke a dynamic member or resolve an Excel application.
        for(int i=0;i<lines.Length;i++)
        {
            var line=lines[i];
            Match m=Assignment.Match(line);
            if(m.Success) {
                result.Add(Size(sheet,m.Groups["property"].Value=="RowHeight"?"row_height":"column_width",
                    A1(m.Groups["range"].Value),double.Parse(m.Groups["value"].Value,CultureInfo.InvariantCulture)));
                continue;
            }
            m=ChartAssignment.Match(line);
            if(m.Success) {
                result.Add(ParseStep(sheet,JsonSerializer.SerializeToElement(new {action="series_axis",
                    chart=m.Groups["chart"].Value,series=m.Groups["series"].Value,
                    axis=m.Groups["axis"].Value=="2"?"secondary":"primary"})));
                continue;
            }
            m=PageAssignment.Match(line);
            if(!m.Success || i+3>=lines.Length || !PageSetting(lines[i+1],"Zoom","$false") ||
                !PageSetting(lines[i+2],"FitToPagesWide","1") || !PageSetting(lines[i+3],"FitToPagesTall","1"))
                throw new ArgumentException(problem);
            result.Add(ParseStep(sheet,JsonSerializer.SerializeToElement(new {action="one_page",range=m.Groups["range"].Value})));
            i+=3;
        }
        return result;
    }

    public static IReadOnlyList<AdvancedStep> Parse(JsonElement args)
    {
        string sheet=SheetName(args.GetProperty("sheet").GetString());
        bool steps=args.TryGetProperty("steps",out var array);
        if (steps==args.TryGetProperty("restricted_ps",out var script))
            throw new ArgumentException("Supply exactly one of steps or restricted_ps.");
        if (args.TryGetProperty("retry_token",out var token)&&!Guid.TryParseExact(token.GetString(),"N",out _))
            throw new ArgumentException("Invalid retry token.");
        if (steps) ValidateSteps(array);
        var result=steps?array.EnumerateArray().Select(item=>ParseStep(sheet,item)).ToArray():Script(sheet,script.GetString()!);
        var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var step in result)
        {
            string key=step.Action switch{
                "list" or "ratio"=>"input:"+step.Range,
                "series_axis"=>"axis:"+step.Chart+"\0"+step.Series,
                "one_page"=>"page",
                _=>step.Action+":"+step.Range
            };
            if (!seen.Add(key)) throw new ArgumentException("Specify only one update per control or property.");
        }
        return result;
    }
}
