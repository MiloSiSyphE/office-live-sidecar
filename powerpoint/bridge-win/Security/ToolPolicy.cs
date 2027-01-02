// COM-free permission policy. Nothing here may touch COM, Office or Session (tests/optical-boundary.py).
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal enum PermissionMode { ReadOnly, Controlled, FullTools }

/// <summary>ReadOnly runs unprompted. Regular asks once (copy-allow may cover it). High asks every time, never covered. Denied never runs.</summary>
internal enum Risk { ReadOnly, Regular, High, Denied }

internal static class ToolPolicy
{
    public const string McpPrefix = "mcp__ppt_live__";
    public const string ScriptWarning = "具本机用户权限，外部副作用不可回退。";

    // Tools that can delete content, replace the whole deck, or run arbitrary code. Never covered by copy-allow.
    static readonly HashSet<string> HighMcp = ["delete_slide", "delete_selected", "template_deck", "powershell_com"];
    // Host-owned confirmation flag: only the host may set it, and only after a verified approval.
    public static readonly HashSet<string> NeedsConfirmed = ["delete_slide", "delete_selected", "template_deck"];
    static readonly HashSet<string> HighBuiltin = ["Bash", "PowerShell", "Write", "Edit", "MultiEdit", "NotebookEdit"];
    static readonly HashSet<string> ReadBuiltin = ["Read", "Glob", "Grep", "LS", "TodoWrite"];

    /// <param name="writes">Catalog of this server's tools: name -> mutates the deck.</param>
    public static Risk Classify(string tool, IReadOnlyDictionary<string, bool> writes)
    {
        if (tool.StartsWith(McpPrefix, StringComparison.Ordinal))
        {
            string op = tool[McpPrefix.Length..];
            if (HighMcp.Contains(op)) return Risk.High;
            return writes.TryGetValue(op, out bool write) ? (write ? Risk.Regular : Risk.ReadOnly) : Risk.Denied;
        }
        if (HighBuiltin.Contains(tool)) return Risk.High;
        if (ReadBuiltin.Contains(tool)) return Risk.ReadOnly;
        return Risk.High; // unknown built-ins and other MCP servers: default to asking every time
    }

    public static bool IsScript(string tool) => tool is "Bash" or "PowerShell" || tool == McpPrefix + "powershell_com";

    /// <summary>Exact tool names allowed in the read-only profile (no wildcard).</summary>
    public static IReadOnlyList<string> ReadOnlyTools(IReadOnlyDictionary<string, bool> writes) =>
        writes.Where(kv => !kv.Value && !HighMcp.Contains(kv.Key)).Select(kv => McpPrefix + kv.Key).OrderBy(x => x, StringComparer.Ordinal).ToList();

    /// <summary>Stable digest of tool arguments. The model-controlled "confirmed" flag never counts.</summary>
    public static string ArgsHash(JsonNode? args) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(Canonical(args)))).ToLowerInvariant();

    static string Canonical(JsonNode? n) => n switch
    {
        null => "null",
        J o => "{" + string.Join(",", o.Where(p => p.Key != "confirmed").OrderBy(p => p.Key, StringComparer.Ordinal).Select(p => System.Text.Json.JsonSerializer.Serialize(p.Key) + ":" + Canonical(p.Value))) + "}",
        JsonArray a => "[" + string.Join(",", a.Select(Canonical)) + "]",
        _ => n.ToJsonString(),
    };
}
