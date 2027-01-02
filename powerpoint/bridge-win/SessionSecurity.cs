// Host side of the permission model: one PermissionGate per process, audit rows, and the executor-side
// re-check that Session.Execute / PrepareScript run for every agent call. Policy itself is COM-free (Security/).
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal static partial class Session
{
    static readonly PermissionGate gate = new(Mcp.Ops.ToDictionary(k => k.Key, v => v.Value.write), () => Office.BindingLost ? null : Office.BindingId, () => Office.Original, Audit);

    internal static string ModeName(PermissionMode m) => m switch { PermissionMode.ReadOnly => "readonly", PermissionMode.FullTools => "full_tools", _ => "controlled" };

    /// <summary>permission.* rows: tool name, risk, mode and reason only. Never arguments, scripts or document text.</summary>
    static void Audit(AuditEvent e) =>
        Log(e.Kind, new J(), "ok", new { tool = e.Tool, risk = e.Risk.ToString().ToLowerInvariant(), mode = ModeName(e.Mode), reason = e.Reason });

    static object PermissionState() => new { mode = gate.Active ? ModeName(gate.Mode) : Office.Original ? "readonly" : "controlled", copyAllow = gate.CopyAllow, fullTools = gate.FullToolsEnabled };

    /// <summary>Wipes copy-allow after a document switch, loss, rewind or original. Called from the poll loop.</summary>
    internal static void SyncPermission()
    {
        if (gate.SyncBinding(out var withdrawn)) Wire.Push("permission_state", new { copyAllow = false, reason = "文稿已切换或失效，副本放行已清除。" });
        foreach (var id in withdrawn) Wire.Push("permission_cancel", new { id });
    }

    internal static void ContinueOnRevision(string previous, string successor)
    {
        if (turn == null || turnBinding != previous || !gate.ContinueRevision(previous, successor, out var withdrawn)) return;
        turnBinding = successor;
        foreach (var id in withdrawn) Wire.Push("permission_cancel", new { id });
    }

    /// <summary>Ops that must work while a turn is running (the card answers arrive mid-turn).</summary>
    internal static object PermissionOp(string op, J a)
    {
        switch (op)
        {
            case "permission_decide":
                var r = gate.Decide(a.S("id"), a.S("decision"));
                if (r.CopyGranted) Wire.Push("permission_state", new { copyAllow = true });
                return new { ok = true, allowed = r.Allowed, reason = r.Reason };
            case "permission_revoke":
                if (gate.RevokeCopy()) Wire.Push("permission_state", new { copyAllow = false, reason = "已撤销副本放行。" });
                return PermissionState();
            default: // permission_full_tools
                gate.SetFullTools(a.B("enable"), a.S("confirm"));
                Log("permission.full_tools", new J(), "ok", new { enabled = gate.FullToolsEnabled });
                return PermissionState();
        }
    }

    static PermissionMode ChooseMode(J a)
    {
        if (Office.Original) return PermissionMode.ReadOnly;
        return a.S("mode") switch
        {
            "readonly" => PermissionMode.ReadOnly,
            "controlled" => PermissionMode.Controlled,
            "full_tools" => gate.FullToolsEnabled && a.B("fullToolsConfirmed") ? PermissionMode.FullTools
                : throw new InvalidOperationException("全工具需要先在设置中启用并再次确认。"),
            _ => a.B("allow") ? PermissionMode.Controlled : PermissionMode.ReadOnly, // legacy boolean = controlled, never full
        };
    }

    /// <summary>
    /// Executor-side authorization for an agent call: current bindingId, this turn's mode and a real approval record.
    /// The model's own "confirmed" is discarded. The host sets it only after the approval is verified.
    /// </summary>
    static void AuthorizeAgent(string op, J a)
    {
        var auth = gate.Authorize(ToolPolicy.McpPrefix + op, a, consume: true);
        if (!auth.Allowed) throw new UnauthorizedAccessException("未获批准：" + auth.Reason + "。");
        a.Remove("confirmed");
        if (ToolPolicy.NeedsConfirmed.Contains(op)) a["confirmed"] = true;
    }
}
