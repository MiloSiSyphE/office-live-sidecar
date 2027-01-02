using System.Text.Json;

namespace ExcelLive;

internal sealed record DiagnosisGuard(string Path, int ExcelPid)
{
    internal static DiagnosisGuard Parse(string? line)
    {
        if (line is { Length: > 0 and <= 200000 } &&
            JsonSerializer.Deserialize<DiagnosisGuard>(line,Program.Json) is { ExcelPid: > 0 } input &&
            !string.IsNullOrWhiteSpace(input.Path)) return input;
        throw new ArgumentException("缺少绑定的工作簿路径或 Excel 进程标识。");
    }
}

internal sealed record DiagnosisFailure(string Item, string Reason, string Sheet, string Code)
{
    internal static DiagnosisFailure From(string item, string sheet, Exception error)
    {
        var cause = error.GetBaseException();
        string reason = error.Message.Replace('\r',' ').Replace('\n',' ').Trim();
        string code=$"0x{cause.HResult:X8}";
        reason=reason.Replace("("+code+")","",StringComparison.OrdinalIgnoreCase)
            .Replace("（"+code+"）","",StringComparison.OrdinalIgnoreCase)
            .Replace(code,"",StringComparison.OrdinalIgnoreCase).Trim();
        if (reason.Length > 260) reason = reason[..(char.IsHighSurrogate(reason[259]) ? 259 : 260)] + "…";
        if (reason.Length == 0) reason = "Excel 未返回详细错误，请退出单元格编辑状态后重试。";
        return new(item, reason, sheet, code);
    }
}
