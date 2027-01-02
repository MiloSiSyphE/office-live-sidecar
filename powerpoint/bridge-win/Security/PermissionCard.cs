using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

/// <summary>Builds the approval card the user sees. Script text is shown to the user and never logged.</summary>
internal static class PermissionCard
{
    const int ScriptCap = 20000;

    static readonly Dictionary<string, string> Titles = new()
    {
        ["delete_slide"] = "删除页面", ["delete_selected"] = "删除对象", ["template_deck"] = "应用模板到整个副本",
        ["powershell_com"] = "通过 PowerShell 操作 PowerPoint", ["Bash"] = "在本机运行命令（Bash）", ["PowerShell"] = "在本机运行 PowerShell",
        ["Write"] = "写入本机文件", ["Edit"] = "编辑本机文件", ["MultiEdit"] = "编辑本机文件", ["NotebookEdit"] = "编辑本机笔记本",
    };

    public static J Build(string id, string tool, JsonNode? input, Risk risk, bool canCopy)
    {
        var args = input as J ?? new J();
        string name = tool.StartsWith(ToolPolicy.McpPrefix, StringComparison.Ordinal) ? tool[ToolPolicy.McpPrefix.Length..] : tool;
        bool script = ToolPolicy.IsScript(tool);
        var detail = new J();
        foreach (var key in new[] { "slideId", "refNo", "slideIndex" })
            if (args[key] is JsonValue v && v.TryGetValue<int>(out var n)) detail[key] = n;
        if (args["ids"] is JsonArray ids)
            detail["ids"] = new JsonArray(ids.Select(x => x is JsonValue v && v.TryGetValue<int>(out var n) ? (JsonNode?)JsonValue.Create(n) : null).Where(x => x != null).ToArray());

        string summary = script ? "将在本机运行下面的脚本。" : name switch
        {
            "Write" or "Edit" or "MultiEdit" or "NotebookEdit" => "将修改本机文件：" + Clip(args["file_path"]?.ToString() ?? args["notebook_path"]?.ToString() ?? "（未知路径）", 200),
            _ when tool.StartsWith(ToolPolicy.McpPrefix, StringComparison.Ordinal) => Describe(detail),
            _ => "工具 " + Clip(tool, 80) + " 请求运行。",
        };
        var card = new J
        {
            { "id", id }, { "tool", tool }, { "risk", script ? "script" : risk == Risk.High ? "high" : "regular" },
            { "title", Titles.TryGetValue(name, out var t) ? t : name }, { "summary", summary }, { "detail", detail },
            { "canCopyAllow", canCopy && risk == Risk.Regular },
        };
        if (script)
        {
            string text = args["script"]?.ToString() ?? args["command"]?.ToString() ?? "";
            card["script"] = Clip(text, ScriptCap);
            if (text.Length > ScriptCap) card["scriptTruncated"] = true;
            card["warning"] = ToolPolicy.ScriptWarning;
        }
        else if (risk == Risk.High) card["warning"] = "此操作每次都需要确认，不能被副本放行覆盖。";
        return card;
    }

    static string Describe(J detail)
    {
        var parts = new List<string>();
        if (detail["slideId"] != null) parts.Add($"页标识 {detail["slideId"]}");
        else if (detail["refNo"] != null) parts.Add($"引用 @{detail["refNo"]}");
        if (detail["ids"] is JsonArray { Count: > 0 } ids) parts.Add("对象 " + string.Join("、", ids.Select(x => "#" + x)));
        return parts.Count == 0 ? "将修改当前工作副本。" : "将修改：" + string.Join("，", parts) + "。";
    }

    static string Clip(string s, int max) => s.Length <= max ? s : s[..max];
}
