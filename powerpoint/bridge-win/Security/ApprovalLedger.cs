using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal sealed record Authorization(bool Allowed, string Source, string Reason);
internal sealed record Resolution(bool Allowed, bool CopyGranted, string Reason);

/// <summary>
/// Approval state machine. Pending requests become one-shot grants bound to (tool, argument digest, bindingId, turnId).
/// Copy-allow is memory only, tied to one bindingId, covers Regular tools only, and is wiped when the binding
/// changes, is lost, is rewound or turns out to be an original. High-risk tools never use it.
/// </summary>
internal sealed class ApprovalLedger
{
    sealed record Pending(string Id, string Tool, string Hash, Risk Risk, string BindingId, string TurnId);
    sealed record Grant(string Tool, string Hash, string BindingId, string TurnId, DateTime Expires);

    readonly object sync = new();
    readonly Dictionary<string, Pending> pending = new();
    readonly List<Grant> grants = [];
    string? copyBinding;
    public static TimeSpan GrantLifetime = TimeSpan.FromMinutes(10);
    public Func<DateTime> Now = () => DateTime.UtcNow;

    public string? CopyAllowBinding { get { lock (sync) return copyBinding; } }
    public bool CopyAllowed(string? binding) { lock (sync) return binding != null && copyBinding == binding; }
    public int PendingCount { get { lock (sync) return pending.Count; } }

    public string Request(string tool, JsonNode? args, Risk risk, string binding, string turn)
    {
        lock (sync)
        {
            string id = Guid.NewGuid().ToString("N");
            pending[id] = new Pending(id, tool, ToolPolicy.ArgsHash(args), risk, binding, turn);
            return id;
        }
    }

    public Resolution Resolve(string id, string decision, string? currentBinding)
    {
        lock (sync)
        {
            if (!pending.Remove(id, out var p)) throw new InvalidOperationException("授权请求已处理或已失效。");
            if (decision == "deny") return new Resolution(false, false, "用户拒绝");
            if (decision is not ("allow_once" or "copy_allow")) throw new ArgumentException("未知的授权决定。");
            if (currentBinding == null || currentBinding != p.BindingId) return new Resolution(false, false, "绑定已变化，授权作废");
            if (decision == "copy_allow" && p.Risk != Risk.Regular) return new Resolution(false, false, "高风险操作不能副本放行");
            grants.Add(new Grant(p.Tool, p.Hash, p.BindingId, p.TurnId, Now() + GrantLifetime));
            if (decision == "copy_allow") copyBinding = p.BindingId;
            return new Resolution(true, decision == "copy_allow", decision == "copy_allow" ? "本次副本会话放行" : "允许一次");
        }
    }

    public bool Cancel(string id) { lock (sync) return pending.Remove(id); }

    /// <summary>Executor-side check of a Regular/High call. Consuming removes the matching one-shot grant.</summary>
    public Authorization Check(string tool, JsonNode? args, Risk risk, string binding, string turn, bool consume)
    {
        lock (sync)
        {
            if (risk == Risk.Regular && copyBinding == binding) return new Authorization(true, "copy", "副本放行");
            grants.RemoveAll(g => g.Expires < Now());
            string hash = ToolPolicy.ArgsHash(args);
            int i = grants.FindIndex(g => g.Tool == tool && g.Hash == hash && g.BindingId == binding && g.TurnId == turn);
            if (i < 0) return new Authorization(false, "none", "没有对应的审批记录");
            if (consume) grants.RemoveAt(i);
            return new Authorization(true, "grant", "已审批");
        }
    }

    /// <summary>Returns true when copy-allow was active and has just been cleared.</summary>
    public bool ClearCopy() { lock (sync) { bool was = copyBinding != null; copyBinding = null; return was; } }

    public IReadOnlyList<string> EndTurn(string turn)
    {
        lock (sync)
        {
            grants.RemoveAll(g => g.TurnId == turn);
            var gone = pending.Values.Where(p => p.TurnId == turn).Select(p => p.Id).ToList();
            foreach (var id in gone) pending.Remove(id);
            return gone;
        }
    }

    // Only the host-verified successor inherits the copy session. Approvals for
    // particular calls still refer to the old canvas and must be requested again.
    public void ContinueRevision(string previous, string successor)
    {
        lock (sync)
            if (copyBinding == previous) copyBinding = successor;
    }

    /// <summary>Drops everything tied to another binding. Returns whether copy-allow was cleared.</summary>
    public bool OnBinding(string? binding, bool original)
    {
        lock (sync)
        {
            grants.RemoveAll(g => g.BindingId != binding);
            foreach (var id in pending.Values.Where(p => p.BindingId != binding).Select(p => p.Id).ToList()) pending.Remove(id);
            if (copyBinding != null && (original || copyBinding != binding)) { copyBinding = null; return true; }
            return false;
        }
    }
}
