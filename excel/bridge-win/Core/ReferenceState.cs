namespace ExcelLive;

internal sealed record ReferenceState(string State, string Reason, object? Selection=null)
{
    internal static readonly ReferenceState Valid=new("valid","");
    internal static readonly ReferenceState Busy=new("busy","Excel 正在编辑或忙碌，退出编辑后重试。");
    internal static ReferenceState Error(Exception error)
    {
        int code=error.GetBaseException().HResult;
        if (code is unchecked((int)0x80010001) or unchecked((int)0x8001010A) or unchecked((int)0x800AC472)
            || error.Message.Contains("编辑模式",StringComparison.Ordinal)) return Busy;
        return new("invalid",error is ReferenceChanged ? error.Message : "对象已删除、重命名或无法访问，请重新绑定该项。");
    }
}
internal sealed class ReferenceChanged(string message):InvalidOperationException(message);
