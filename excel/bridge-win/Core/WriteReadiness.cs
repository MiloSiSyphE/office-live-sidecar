using System.Text.Json;

namespace ExcelLive;

// Only the read-only readiness probe can be retried. No mutator, including an
// idempotent-looking format change, is ever replayed after a COM rejection.
internal static partial class WriteReadiness
{
    private static partial Exception NotReady();

    internal static void Wait(Func<bool> isReady,Action revalidate,Action<int>? pause=null)
    {
        pause??=Thread.Sleep;
        Exception? last=null;
        for (int i=0;i<=8;i++) {
            bool ready;
            try { ready=isReady(); }
            catch(Exception e) when(ReferenceState.Error(e)==ReferenceState.Busy){last=e;ready=false;}
            if(ready){
                if(i>0) revalidate();
                return;
            }
            if(i<8)pause(i<2?125:400);
        }
        throw new InvalidOperationException("Excel 正在编辑或忙碌，当前写入已暂停。请退出编辑并核对结果。",
            last??NotReady());
    }

    internal static string Explain(Exception ex)
    {
        if(ReferenceState.Error(ex)!=ReferenceState.Busy || ex is UnauthorizedAccessException)return ex.Message;
        string code=$"0x{ex.GetBaseException().HResult:X8}";
        bool detail=ex.Message.StartsWith("看板未完成",StringComparison.Ordinal)
            || ex.Message.StartsWith("批量格式未完成",StringComparison.Ordinal)
            || ex.Message.StartsWith("筛选项 ",StringComparison.Ordinal)
            || ex.Message.Contains("检查失败，整批未写入",StringComparison.Ordinal);
        string original=detail?ex.Message+" ":"";
        return original+"Excel 正在编辑或忙碌"+(original.Contains(code,StringComparison.OrdinalIgnoreCase)?"":$"（{code}）")+
            "。已停止后续写入，请退出编辑后先核对结果，仅补未完成项。";
    }
}

// The dashboard owns its KPI formats for the remainder of its creation turn.
// A generic report styling pass may still apply other style properties. The
// next message uses a new journal so a user can change these formats normally.
internal sealed partial class TurnJournal
{
    const string Boards="built-dashboards.json";
    internal void Delivered(string sheet,string stamp)
    {
        var prior=ReadState(Boards)?.Deserialize<Dictionary<string,string>>()??[];
        prior[sheet]=stamp;
        SetState(Boards,prior);
    }

    internal bool IsDelivered(string sheet,Func<string> stamp)
    {
        if(ReadState(Boards) is not JsonElement state)return false;
        foreach (var item in state.EnumerateObject())
            if (string.Equals(item.Name,sheet,StringComparison.OrdinalIgnoreCase)){
                if (item.Value.GetString()!=stamp())throw new ReferenceChanged("新建看板身份已变化，请核对工作表后再修改。");
                return true;
            }
        return false;
    }
    internal static bool KeepCardFormat(bool protect,string address,RangeStyle style)
    {
        if(!protect || !style.Range.Any(p=>p.Member=="NumberFormat")) return false;
        var (a,b)=Cell.Rectangle(address);
        if(a.Row>8||b.Row<6||!new[]{1,5,9,13}.Any(c=>a.Col<=c&&b.Col>=c))return false;
        return style.Range.RemoveAll(p=>p.Member=="NumberFormat")>0;
    }
    internal const string FormatNote="本轮新建看板已核验。保留与指标卡相交区块的原数字格式，其他格式照常处理。概览金额按整数显示，公式与原始精度保持不变。";
}
