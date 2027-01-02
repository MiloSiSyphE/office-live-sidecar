using System.Text.Json;

namespace ExcelLive;

// No dynamic COM path or shell. Colors are pure math; sheet inspection reads
// only the same fixed set of properties that the dashboard builder verifies.
internal static class PresentationCheck
{
    internal static readonly Tool Definition=new("check_presentation",
        "Read-only. Verify all print settings for one sheet in a single call and/or check text/background contrast without external commands. Do not repeat checks already returned by build_live_dashboard or polish_dashboard.",
        false,
        new("sheet","Explicit worksheet name to read print area, orientation, centering, zoom and fit. Omit for colors only.",Optional:true),
        new("color_pairs","Up to 32 literal foreground/background pairs, e.g. #142F4E/#FFFFFF. No expressions.","strings",true));

    internal static void Validate(JsonElement input)
    {
        bool colors=input.TryGetProperty("color_pairs",out var pairs);
        if(input.TryGetProperty("sheet",out var name)){
            var text=name.GetString()!;
            if(text.Length>31||text.Any(char.IsControl)||text.IndexOfAny(['[',']',':','*','?','/','\\'])>=0)
                throw new ArgumentException("请使用当前工作簿中已存在的工作表名。");
        }else if(!colors)throw new ArgumentException("请提供 sheet 或 color_pairs。");
        if(!colors)return;
        if(pairs.GetArrayLength()>32)throw new ArgumentException("每次请检查 1–32 组配色。");
        foreach(var pair in pairs.EnumerateArray()){
            var s=pair.GetString()!;
            if(s.Length!=15||s[7]!='/')throw new ArgumentException("配色格式为 #RRGGBB/#RRGGBB。");
            Cells.OleColor(s[..7]);Cells.OleColor(s[8..]);
        }
    }

    internal static object Results(JsonElement input,DashboardPrint? print)
    {
        var samples=new List<DashboardContrast>();
        if(input.TryGetProperty("color_pairs",out var colors))
            foreach(var color in colors.EnumerateArray()){
                var s=color.GetString()!;
                samples.Add(DashboardReport.Sample($"pair {samples.Count+1}",s[..7],s[8..]));
            }
        bool readable=samples.All(s=>s.Passed);
        return new {
            sheet=BoundReference.Text(input,"sheet"),
            status=print is {Verified:false} || !readable ? "partial":"complete",
            printSetup=print,
            contrast=samples.Count==0?null:new{verified=readable,minimum=4.5,samples},
        };
    }
    internal static object ColorsOnly(JsonElement input)=>Results(input,null);
}
