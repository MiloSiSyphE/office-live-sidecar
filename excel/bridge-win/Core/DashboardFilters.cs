using System.Globalization;
using System.Text.Json;

namespace ExcelLive;

internal sealed record FilterChange(DashboardControl Control,object Value);
internal static class FilterSpec
{
    internal static readonly Tool Definition=new("set_dashboard_filters",
        "Change or restore live dashboard filters in ONE call. Include every requested control, omit unchanged controls. " +
        "For site and category reset send B3=全站, E3=全部 together. Uses existing validations only. Do not split changes with write_range.",
        true,new("sheet","Existing live dashboard worksheet."),
        new("B3","Site.",Optional:true,Choices:DashboardPlan.Sites),
        new("E3","Category.",Optional:true,Choices:DashboardPlan.Categories),
        new("H3","Observation week.",Optional:true,Choices:DashboardPlan.Weeks),
        new("K3","Comparison week.",Optional:true,Choices:DashboardPlan.Weeks),
        new("N3","Main metric.",Optional:true,Choices:DashboardPlan.Metrics),
        new("P3","Warning ratio, inclusive 0 through 1.","number",true));

    internal static FilterChange[] Parse(JsonElement input)
    {
        var changes=new List<FilterChange>();
        foreach (var control in DashboardPlan.ControlSpec)
        {
            if(!input.TryGetProperty(control.Cell,out var value)) continue;
            if(control.Items!=null && value.ValueKind==JsonValueKind.String && control.Items.Contains(value.GetString()))
                changes.Add(new(control,value.GetString()!));
            else if(control.Items==null && value.ValueKind==JsonValueKind.Number && value.TryGetDouble(out double ratio)
                && ratio is >=0 and <=1)
                changes.Add(new(control,ratio));
            else throw new ArgumentException($"{control.Cell} 不在看板允许的选项或比例范围内。");
        }
        if(changes.Count==0) throw new ArgumentException("请指定至少一个看板筛选项。");
        return [.. changes];
    }

    internal static bool MatchesRule(DashboardControl control,int type,string first,string? second,int op)
    {
        if(control.Items is {} items)
            return type==3 && (first==string.Join(",",items) || first==string.Join(";",items));
        static bool Bound(string? value,decimal expected) => value!=null &&
            decimal.TryParse(value.StartsWith('=')?value[1..]:value,NumberStyles.Float,CultureInfo.InvariantCulture,out var n)
            && n==expected;
        return type==2 && op==1 && Bound(first,0) && Bound(second,1);
    }

    // Preflight the entire set. Excel has no COM transaction, so compensate in
    // reverse only while the same live rules, target and written value survive.
    internal static string[] Apply(FilterChange[] changes, Func<DashboardControl,object> read,
        Action<DashboardControl,object,object> write)
    {
        var previous=new Dictionary<string,object>();
        foreach(var change in changes)
        {
            try { previous[change.Control.Cell]=read(change.Control); }
            catch(Exception error) {
                throw new InvalidOperationException($"{change.Control.Cell} 检查失败，整批未写入。{error.Message}",error);
            }
        }
        var attempted=new List<FilterChange>();
        string current="";
        try
        {
            foreach(var change in changes)
            {
                var control=change.Control;
                current=control.Cell;
                if(!Equals(read(control),previous[current]))
                    throw new InvalidOperationException("输入已变化，请重新读取。");
                if(Equals(change.Value,previous[current])) continue;
                attempted.Add(change);
                write(control,previous[current],change.Value);
                if(!Equals(read(control),change.Value)) throw new InvalidOperationException("控件回读与请求不符。");
            }
            foreach(var change in changes)
            {
                current=change.Control.Cell;
                if(!Equals(read(change.Control),change.Value)) throw new InvalidOperationException("批次回读与请求不符。");
            }
            return attempted.Select(change=>change.Control.Cell).ToArray();
        }
        catch(Exception error)
        {
            var uncertain=new List<string>();
            foreach(var change in attempted.AsEnumerable().Reverse())
            {
                var control=change.Control;
                try
                {
                    var now=read(control);
                    if(Equals(now,previous[control.Cell])) continue;
                    if(Equals(now,change.Value)) write(control,change.Value,previous[control.Cell]);
                    if(!Equals(read(control),previous[control.Cell])) uncertain.Add(control.Cell);
                }
                catch { uncertain.Add(control.Cell); }
            }
            string result=uncertain.Count>0?$"无法确认恢复 {string.Join("、",uncertain)}，请核对快照。":
                attempted.Count>0?"本批尝试写入的控件已核对恢复。":"整批未写入。";
            throw new InvalidOperationException($"筛选项 {current} 更新失败。{result}{error.Message}",error);
        }
    }
}
