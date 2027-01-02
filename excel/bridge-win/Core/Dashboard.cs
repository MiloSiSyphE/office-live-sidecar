using System.Text.Json;

namespace ExcelLive;

internal static class DashboardTools
{
    internal static readonly Tool[] All=[
        new("build_live_dashboard","Build a new dashboard from the 12-column CBT live Raw schema. Five dropdowns, one threshold, two linked charts, checked formulas and page layout. Returns final Excel readbacks of print settings, text contrast, integer amounts, chart series and all four balances. No shell, excel_object or follow-up styling required. Never overwrites a sheet.",true,
            new("sheet","New dashboard sheet"),new("source_sheet","Source detail worksheet"),new("calc_sheet","New helper sheet, defaults to 联动计算",Optional:true),
            new("style_refs","1-based indices of pinned style references, as strings","strings",true)),
        new("polish_dashboard","Format an existing dashboard and inspect print area, chart bindings, axis limits and overlap. Only assign roles to exact subranges in range. Amounts display as integers without changing values. Returns actual print settings, text contrast samples, amount formats and charts. Do not use Bash or excel_object for these checks.",true,
            new("sheet","Existing sheet"),new("range","Canvas including all style zones, A1 rectangle"),
            new("title","Title band",Optional:true),new("metrics","KPI strip",Optional:true),new("details","Details including headers",Optional:true),
            new("alerts","Warning band",Optional:true),new("amounts","Money-only cells",Optional:true),
            new("style_refs","1-based indices of pinned style references, as strings","strings",true))
    ];
    internal static void Validate(Tool tool,JsonElement args)
    {
        string? Text(string k)=>args.TryGetProperty(k,out var v)?v.GetString():null;
        var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        void Name(string name){
            if(name.Length is <1 or >31 || name.StartsWith('\'')||name.EndsWith('\'')||name.Any(char.IsControl)||
                name.IndexOfAny(['[',']',':','*','?','/','\\','|'])>=0 || !names.Add(name))
                throw new ArgumentException("工作表名必须有效且互不重复。");
        }
        Name(Text("sheet")!);
        if(args.TryGetProperty("style_refs",out var styles)){
            var ids=new HashSet<int>();
            foreach(var id in styles.EnumerateArray())
                if(!int.TryParse(id.GetString(),out int index)||index is <1 or >32||!ids.Add(index))
                    throw new ArgumentException("请指定本轮已固定的样式参考序号。");
        }
        if(tool.Name=="build_live_dashboard"){
            Name(Text("source_sheet")!);Name(Text("calc_sheet")??"联动计算");return;
        }
        var (start,end)=Cell.Rectangle(Text("range")!);
        if((long)(end.Row-start.Row+1)*(end.Col-start.Col+1)>5000)
            throw new ArgumentException("看板美化每次最多 5,000 个单元格。");
        foreach(string key in new[]{"title","metrics","details","alerts","amounts"}){
            if(Text(key) is not string area)continue;
            var (a,b)=Cell.Rectangle(area);
            if(a.Row<start.Row||a.Col<start.Col||b.Row>end.Row||b.Col>end.Col)
                throw new ArgumentException($"区域 {key} 超出指定画布。");
        }
    }
}
