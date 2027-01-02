using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal enum Verdict { Allow, Ask, Deny }
internal sealed record Evaluation(Verdict Verdict, Risk Risk, string Reason, string? PendingId, J? Card);
/// <summary>Audit rows carry tool name, risk, mode and a reason only. Never arguments, scripts or document text.</summary>
internal sealed record AuditEvent(string Kind, string Tool, Risk Risk, PermissionMode Mode, string Reason);

/// <summary>
/// One gate per host. Evaluate() answers Claude's can_use_tool; Authorize() is the executor-side re-check used by
/// the named-pipe relay (peek) and Session.Execute (consume). Both look at the CURRENT bindingId, the turn's mode,
/// and a real approval record, so a stale binding, an out-of-mode tool or a model-supplied flag cannot run anything.
/// </summary>
internal sealed class PermissionGate(IReadOnlyDictionary<string, bool> writes, Func<string?> binding, Func<bool> original, Action<AuditEvent> audit)
{
    readonly ApprovalLedger ledger = new();
    readonly object sync = new();
    readonly Dictionary<string, (TaskCompletionSource<Resolution> Waiter, string Tool, Risk Risk)> waiting = new();
    PermissionMode mode = PermissionMode.ReadOnly;
    string? turnBinding; string turnId = ""; bool active;

    public bool FullToolsEnabled { get; private set; }
    public PermissionMode Mode { get { lock (sync) return mode; } }
    public bool Active { get { lock (sync) return active; } }
    public bool CopyAllow => ledger.CopyAllowed(binding());
    public int PendingCount => ledger.PendingCount;
    public ApprovalLedger Ledger => ledger;

    public void BeginTurn(PermissionMode m, string? bindingId, string turn)
    {
        lock (sync) { mode = m; turnBinding = bindingId; turnId = turn; active = bindingId != null; }
    }

    /// <summary>Ends the turn. Returns the pending request ids that were withdrawn so the UI can drop their cards.</summary>
    public IReadOnlyList<string> EndTurn()
    {
        lock (sync)
        {
            active = false;
            return WithdrawTurnApprovals();
        }
    }

    IReadOnlyList<string> WithdrawTurnApprovals()
    {
        var gone = ledger.EndTurn(turnId);
        foreach (var id in gone)
            if (waiting.Remove(id, out var w)) w.Waiter.TrySetCanceled();
        return gone;
    }

    public bool ContinueRevision(string previous, string successor, out IReadOnlyList<string> withdrawn)
    {
        lock (sync)
        {
            withdrawn = [];
            if (!active || previous == successor || turnBinding != previous || binding() != successor || original())
                return false;
            withdrawn = WithdrawTurnApprovals();
            ledger.ContinueRevision(previous, successor);
            turnBinding = successor;
            return true;
        }
    }

    public void SetFullTools(bool enable, string confirm)
    {
        if (enable && confirm != "ENABLE-FULL-TOOLS") throw new ArgumentException("需要输入确认词 ENABLE-FULL-TOOLS。");
        FullToolsEnabled = enable;
    }

    /// <summary>Clears copy-allow and foreign grants when the binding changed. True when copy-allow was just cleared.</summary>
    public bool SyncBinding() => SyncBinding(out _);

    public bool SyncBinding(out IReadOnlyList<string> withdrawn)
    {
        bool cleared;
        lock (sync)
        {
            string? current = binding();
            withdrawn = active && current != turnBinding ? WithdrawTurnApprovals() : [];
            cleared = ledger.OnBinding(current, original());
        }
        if (cleared) audit(new AuditEvent("permission.block", "", Risk.Regular, Mode, "副本放行已随绑定变化清除"));
        return cleared;
    }
    public bool RevokeCopy()
    {
        bool cleared = ledger.ClearCopy();
        if (cleared) audit(new AuditEvent("permission.block", "", Risk.Regular, Mode, "用户撤销副本放行"));
        return cleared;
    }

    string? Stale() => !active ? "没有进行中的授权轮次" : binding() != turnBinding ? "固定的文稿已变化" : null;

    Evaluation Block(string tool, Risk risk, string reason)
    {
        audit(new AuditEvent("permission.block", tool, risk, Mode, reason));
        return new Evaluation(Verdict.Deny, risk, reason, null, null);
    }

    /// <summary>Claude asked can_use_tool. Allow and Deny are final. Ask registers a pending request to wait on.</summary>
    public Evaluation Evaluate(string tool, JsonNode? input)
    {
        lock (sync)
        {
            var risk = ToolPolicy.Classify(tool, writes);
            if (Stale() is { } stale) return Block(tool, risk, stale);
            if (risk == Risk.Denied) return Block(tool, risk, "未知的工具");
            PermissionMode m = Mode;
            if (risk == Risk.ReadOnly) return new Evaluation(Verdict.Allow, risk, "只读", null, null);
            if (m == PermissionMode.ReadOnly) return Block(tool, risk, "只读模式不允许写入或运行");
            if (original()) return Block(tool, risk, "原件只读，不能写入");
            if (m == PermissionMode.FullTools)
            {
                if (!FullToolsEnabled) return Block(tool, risk, "全工具未启用");
                audit(new AuditEvent("permission.allow", tool, risk, m, "显式全工具"));
                return new Evaluation(Verdict.Allow, risk, "显式全工具", null, null);
            }
            string current = turnBinding!;
            if (risk == Risk.Regular && ledger.CopyAllowed(current))
            {
                // No grant needed: ApprovalLedger.Check accepts Regular tools while this binding is copy-allowed.
                audit(new AuditEvent("permission.copy_allow", tool, risk, m, "本次副本会话放行"));
                return new Evaluation(Verdict.Allow, risk, "副本放行", null, null);
            }
            string id = ledger.Request(tool, input, risk, current, turnId);
            var tcs = new TaskCompletionSource<Resolution>(TaskCreationOptions.RunContinuationsAsynchronously);
            waiting[id] = (tcs, tool, risk);
            audit(new AuditEvent("permission.request", tool, risk, m, risk == Risk.High ? "高风险，逐次审批" : "常规写入"));
            return new Evaluation(Verdict.Ask, risk, "等待用户审批", id, PermissionCard.Build(id, tool, input, risk, canCopy: true));
        }
    }

    public Task<Resolution> Wait(string pendingId)
    {
        lock (sync) return waiting.TryGetValue(pendingId, out var w) ? w.Waiter.Task : throw new InvalidOperationException("授权请求已失效。");
    }

    /// <summary>The user's answer from the card: allow_once, copy_allow or deny.</summary>
    public Resolution Decide(string pendingId, string decision)
    {
        lock (sync)
        {
            (TaskCompletionSource<Resolution> Waiter, string Tool, Risk Risk) w;
            if (!waiting.Remove(pendingId, out w)) throw new InvalidOperationException("授权请求已处理或已失效。");
            Resolution r;
            try { r = ledger.Resolve(pendingId, decision, Stale() == null && !original() ? turnBinding : null); }
            catch (ArgumentException) { w.Waiter.TrySetResult(new Resolution(false, false, "无效的决定")); throw; }
            string kind = !r.Allowed ? "permission.deny" : r.CopyGranted ? "permission.copy_allow" : "permission.allow";
            audit(new AuditEvent(kind, w.Tool, w.Risk, Mode, r.Reason));
            w.Waiter.TrySetResult(r);
            return r;
        }
    }

    /// <summary>control_cancel_request from Claude. Returns true when a pending card was withdrawn.</summary>
    public bool Cancel(string pendingId)
    {
        lock (sync)
        {
            bool had = ledger.Cancel(pendingId);
            if (waiting.Remove(pendingId, out var w)) w.Waiter.TrySetCanceled();
            return had;
        }
    }

    /// <summary>Executor-side check. consume=false is a peek (relay), consume=true spends a one-shot grant (Execute).</summary>
    public Authorization Authorize(string tool, JsonNode? args, bool consume)
    {
        lock (sync)
        {
            var risk = ToolPolicy.Classify(tool, writes);
            if (Stale() is { } stale) return Deny(tool, risk, stale);
            if (risk == Risk.Denied) return Deny(tool, risk, "未知的工具");
            if (risk == Risk.ReadOnly) return new Authorization(true, "read", "只读");
            PermissionMode m = Mode;
            if (m == PermissionMode.ReadOnly) return Deny(tool, risk, "只读模式不允许写入或运行");
            if (original()) return Deny(tool, risk, "原件只读，不能写入");
            if (m == PermissionMode.FullTools) return FullToolsEnabled ? new Authorization(true, "full_tools", "显式全工具") : Deny(tool, risk, "全工具未启用");
            var a = ledger.Check(tool, args, risk, turnBinding!, turnId, consume);
            return a.Allowed ? a : Deny(tool, risk, a.Reason);
        }
    }

    Authorization Deny(string tool, Risk risk, string reason)
    {
        audit(new AuditEvent("permission.block", tool, risk, Mode, reason));
        return new Authorization(false, "none", reason);
    }
}
