// Offline checks for the permission policy, approval ledger and gate. No Office, no Claude, no network.
using System.Text.Json.Nodes;
using J = System.Text.Json.Nodes.JsonObject;

internal static class SecurityChecks
{
    sealed class Rig
    {
        public string? Binding = "b1"; public bool Original;
        public readonly List<AuditEvent> Audit = [];
        public readonly PermissionGate Gate;
        public Rig(Dictionary<string, bool> writes) => Gate = new PermissionGate(writes, () => Binding, () => Original, Audit.Add);
        public bool Logged(string kind, string tool = "") => Audit.Any(e => e.Kind == kind && (tool == "" || e.Tool == tool));
    }

    const string Read = ToolPolicy.McpPrefix + "slide_read", Edit = ToolPolicy.McpPrefix + "text_edit", Edit2 = ToolPolicy.McpPrefix + "layout_align",
        Delete = ToolPolicy.McpPrefix + "delete_selected", Script = ToolPolicy.McpPrefix + "powershell_com";

    public static int Run()
    {
        int n = 0;
        void Check(bool ok, string what) { if (!ok) throw new Exception("security check failed: " + what); n++; }
        var writes = Mcp.Ops.ToDictionary(k => k.Key, v => v.Value.write);
        Rig NewRig(PermissionMode mode, string binding = "b1")
        {
            var r = new Rig(writes) { Binding = binding };
            r.Gate.BeginTurn(mode, binding, "t1");
            return r;
        }

        // ---- the old auto-confirm back door stays closed ----
        foreach (var op in new[] { "delete_selected", "delete_slide", "template_deck" })
        {
            var call = JsonNode.Parse("""{"slideId":256,"ids":[4]}""")!.AsObject();
            new Conversation(new J(), new { }, []).Resolve(op, call);
            Check(call["confirmed"] == null, $"Conversation.Resolve does not auto-confirm {op}");
        }

        // ---- classification ----
        Check(ToolPolicy.Classify(Read, writes) == Risk.ReadOnly && ToolPolicy.Classify(Edit, writes) == Risk.Regular, "read vs regular write");
        foreach (var op in new[] { "delete_slide", "delete_selected", "template_deck", "powershell_com" })
            Check(ToolPolicy.Classify(ToolPolicy.McpPrefix + op, writes) == Risk.High, op + " is high risk");
        foreach (var builtin in new[] { "Bash", "PowerShell", "Write", "Edit", "NotebookEdit" }) Check(ToolPolicy.Classify(builtin, writes) == Risk.High, builtin + " is high risk");
        Check(ToolPolicy.Classify("mcp__other__thing", writes) == Risk.High && ToolPolicy.Classify("WebFetch", writes) == Risk.High, "unknown tools ask every time");
        Check(ToolPolicy.Classify(ToolPolicy.McpPrefix + "no_such_op", writes) == Risk.Denied, "unknown op on our server is denied");
        Check(ToolPolicy.Classify("Read", writes) == Risk.ReadOnly, "built-in Read is read only");
        var whitelist = ToolPolicy.ReadOnlyTools(writes);
        Check(whitelist.Count > 10 && whitelist.All(t => !t.Contains('*')) && whitelist.Contains(Read) && !whitelist.Contains(Edit) && !whitelist.Contains(Script) && !whitelist.Contains(Delete), "read-only whitelist is exact");
        Check(ToolPolicy.ArgsHash(JsonNode.Parse("""{"a":1,"b":[1,2],"confirmed":true}""")) == ToolPolicy.ArgsHash(JsonNode.Parse("""{"b":[1,2],"a":1}""")), "digest ignores key order and the model's confirmed flag");
        Check(ToolPolicy.ArgsHash(JsonNode.Parse("""{"a":1}""")) != ToolPolicy.ArgsHash(JsonNode.Parse("""{"a":2}""")), "digest changes with arguments");

        // ---- read-only mode ----
        var ro = NewRig(PermissionMode.ReadOnly);
        Check(ro.Gate.Evaluate(Read, new J()).Verdict == Verdict.Allow && ro.Audit.Count == 0, "read-only: reads pass silently");
        Check(ro.Gate.Evaluate(Edit, new J()).Verdict == Verdict.Deny && ro.Gate.Evaluate(Script, new J()).Verdict == Verdict.Deny, "read-only: writes and scripts denied");
        Check(!ro.Gate.Authorize(Edit, new J(), false).Allowed && ro.Gate.Authorize(Read, new J(), false).Allowed && ro.Logged("permission.block", Edit), "read-only: executor refuses writes too");

        // ---- controlled: one-shot approval ----
        var c = NewRig(PermissionMode.Controlled);
        var args = JsonNode.Parse("""{"slideId":256,"ids":[4],"text":"x"}""")!;
        var ask = c.Gate.Evaluate(Edit, args);
        Check(ask.Verdict == Verdict.Ask && ask.PendingId != null && ask.Card!["risk"]!.ToString() == "regular" && ask.Card["canCopyAllow"]!.GetValue<bool>(), "regular write asks with a copy-allow option");
        Check(!c.Gate.Authorize(Edit, args, false).Allowed, "no approval, no execution");
        var wait = c.Gate.Wait(ask.PendingId!);
        var decided = c.Gate.Decide(ask.PendingId!, "allow_once");
        Check(decided.Allowed && wait.IsCompletedSuccessfully && wait.Result.Allowed && c.Logged("permission.request") && c.Logged("permission.allow"), "allow once completes the waiter and is audited");
        Check(c.Gate.Authorize(Edit, args, false).Allowed && c.Gate.Authorize(Edit, args, true).Allowed, "peek then consume");
        Check(!c.Gate.Authorize(Edit, args, true).Allowed, "a grant is spent after one use");
        c.Gate.Evaluate(Edit, args); // new ask
        Check(!c.Gate.Authorize(Edit, JsonNode.Parse("""{"slideId":256,"ids":[5],"text":"x"}"""), false).Allowed, "a grant never transfers to other arguments");
        Check(c.Gate.Evaluate(Edit, args).PendingId is { } && c.Gate.CopyAllow == false, "each call asks again without copy-allow");
        try { c.Gate.Decide(ask.PendingId!, "allow_once"); Check(false, "double decide"); } catch (InvalidOperationException) { Check(true, "a request is decided once"); }

        var d = NewRig(PermissionMode.Controlled);
        var denyAsk = d.Gate.Evaluate(Edit, args);
        var denyWait = d.Gate.Wait(denyAsk.PendingId!);
        d.Gate.Decide(denyAsk.PendingId!, "deny");
        Check(!denyWait.Result.Allowed && !d.Gate.Authorize(Edit, args, false).Allowed && d.Logged("permission.deny"), "deny: waiter refused, nothing executable, audited");

        // ---- model-supplied confirmed is worthless ----
        var del = NewRig(PermissionMode.Controlled);
        var delArgs = JsonNode.Parse("""{"slideId":256,"ids":[4],"confirmed":true}""")!;
        Check(!del.Gate.Authorize(Delete, delArgs, true).Allowed, "confirmed=true without an approval is refused");
        var delAsk = del.Gate.Evaluate(Delete, delArgs);
        Check(delAsk.Verdict == Verdict.Ask && delAsk.Card!["risk"]!.ToString() == "high" && !delAsk.Card["canCopyAllow"]!.GetValue<bool>() && delAsk.Card["warning"] != null, "delete asks with a high-risk card and no copy-allow");

        // ---- copy-allow ----
        var cp = NewRig(PermissionMode.Controlled);
        var first = cp.Gate.Evaluate(Edit, args);
        var copy = cp.Gate.Decide(first.PendingId!, "copy_allow");
        Check(copy.Allowed && copy.CopyGranted && cp.Gate.CopyAllow && cp.Logged("permission.copy_allow"), "copy-allow granted for this binding");
        var other = cp.Gate.Evaluate(Edit2, JsonNode.Parse("""{"mode":"left"}"""));
        Check(other.Verdict == Verdict.Allow && cp.Gate.Authorize(Edit2, JsonNode.Parse("""{"mode":"left"}"""), true).Allowed, "copy-allow covers other regular writes");
        Check(cp.Gate.Evaluate(Delete, delArgs).Verdict == Verdict.Ask && cp.Gate.Evaluate(Script, JsonNode.Parse("""{"script":"1"}""")).Verdict == Verdict.Ask, "copy-allow never covers high-risk tools");
        Check(cp.Gate.Evaluate("Bash", JsonNode.Parse("""{"command":"dir"}""")).Verdict == Verdict.Ask && cp.Gate.Evaluate("Write", JsonNode.Parse("""{"file_path":"a"}""")).Verdict == Verdict.Ask, "copy-allow never covers built-in Bash/Write");
        Check(!cp.Gate.Authorize(Delete, delArgs, true).Allowed, "executor refuses a high-risk call with only copy-allow");
        var hiAsk = cp.Gate.Evaluate(Delete, delArgs);
        Check(!cp.Gate.Decide(hiAsk.PendingId!, "copy_allow").Allowed && !cp.Gate.Authorize(Delete, delArgs, true).Allowed, "copy_allow on a high-risk request is refused and grants nothing");

        // ---- copy-allow dies with the binding ----
        cp.Binding = "b2";
        Check(!cp.Gate.Authorize(Edit2, JsonNode.Parse("""{"mode":"left"}"""), false).Allowed, "stale binding: executor refuses even with copy-allow");
        Check(cp.Gate.Evaluate(Edit2, new J()).Verdict == Verdict.Deny, "stale binding: can_use_tool denied");
        Check(cp.Gate.SyncBinding() && !cp.Gate.CopyAllow, "document switch clears copy-allow");
        cp.Gate.BeginTurn(PermissionMode.Controlled, "b2", "t2");
        Check(cp.Gate.Evaluate(Edit2, new J()).Verdict == Verdict.Ask, "new document asks again");
        cp.Binding = null;
        Check(!cp.Gate.Authorize(Read, new J(), false).Allowed || cp.Gate.Authorize(Read, new J(), false).Allowed == false, "no binding: nothing runs");

        var revision = NewRig(PermissionMode.Controlled);
        Check(revision.Gate.Decide(revision.Gate.Evaluate(Edit, args).PendingId!, "copy_allow").Allowed, "revision copy allow granted");
        var approved = revision.Gate.Evaluate(Delete, delArgs);
        Check(revision.Gate.Decide(approved.PendingId!, "allow_once").Allowed, "one-shot approval bound to previous canvas");
        var revisionPending = revision.Gate.Evaluate(Delete, delArgs).PendingId!;
        var waiter = revision.Gate.Wait(revisionPending);
        revision.Binding = "verified-successor";
        Check(!revision.Gate.Authorize(Read, new J(), false).Allowed, "replacement is stale until host verifies continuation");
        Check(!revision.Gate.ContinueRevision("other", revision.Binding, out _), "wrong predecessor cannot migrate approvals");
        revision.Original = true;
        Check(!revision.Gate.ContinueRevision("b1", revision.Binding, out _), "original cannot inherit permissions");
        revision.Original = false;
        Check(revision.Gate.ContinueRevision("b1", revision.Binding, out var revisionWithdrawals) && revisionWithdrawals.SequenceEqual([revisionPending]) && waiter.IsCanceled,
            "only verified successor advances the live turn and withdraws old cards");
        Check(revision.Gate.Authorize(Read, new J(), false).Allowed && revision.Gate.Authorize(Edit, args, true).Allowed,
            "same-turn reads and regular copy-allowed writes continue");
        Check(!revision.Gate.Authorize(Delete, delArgs, true).Allowed, "one-shot high-risk approvals never migrate");
        revision.Binding = "rewind";
        Check(revision.Gate.Evaluate(Read, new J()).Verdict == Verdict.Deny && !revision.Gate.Authorize(Edit, args, true).Allowed &&
            revision.Gate.SyncBinding() && !revision.Gate.CopyAllow, "rewind and other external replacements stop the turn and revoke copy allow");
        revision.Gate.EndTurn();
        Check(!revision.Gate.ContinueRevision("verified-successor", "rewind", out _), "ended turn cannot advance");

        // ---- original is never writable ----
        var og = NewRig(PermissionMode.Controlled);
        og.Original = true;
        Check(og.Gate.Evaluate(Edit, args).Verdict == Verdict.Deny && og.Gate.Evaluate(Delete, delArgs).Verdict == Verdict.Deny && !og.Gate.Authorize(Edit, args, false).Allowed, "original: writes and high-risk denied");
        Check(og.Gate.Evaluate(Read, new J()).Verdict == Verdict.Allow, "original: reads still fine");

        // ---- turn end, cancel, expiry ----
        var t = NewRig(PermissionMode.Controlled);
        var pending = t.Gate.Evaluate(Edit, args);
        var pendingWait = t.Gate.Wait(pending.PendingId!);
        var withdrawn = t.Gate.EndTurn();
        Check(withdrawn.SequenceEqual([pending.PendingId!]) && pendingWait.IsCanceled && !t.Gate.Authorize(Read, new J(), false).Allowed, "end of turn withdraws pending cards and closes the gate");
        t.Gate.BeginTurn(PermissionMode.Controlled, "b1", "t3");
        var cancelAsk = t.Gate.Evaluate(Edit, args);
        var cancelWait = t.Gate.Wait(cancelAsk.PendingId!);
        Check(t.Gate.Cancel(cancelAsk.PendingId!) && cancelWait.IsCanceled, "control_cancel_request withdraws the card");
        try { t.Gate.Decide(cancelAsk.PendingId!, "allow_once"); Check(false, "decide after cancel"); } catch (InvalidOperationException) { Check(true, "a withdrawn card cannot be answered"); }
        var ledger = new ApprovalLedger { Now = () => DateTime.UtcNow };
        string id = ledger.Request(Edit, args, Risk.Regular, "b1", "t1");
        ledger.Resolve(id, "allow_once", "b1");
        ledger.Now = () => DateTime.UtcNow + ApprovalLedger.GrantLifetime + TimeSpan.FromSeconds(1);
        Check(!ledger.Check(Edit, args, Risk.Regular, "b1", "t1", false).Allowed, "grants expire");
        var bound = new ApprovalLedger();
        bound.Resolve(bound.Request(Edit, args, Risk.Regular, "b1", "t1"), "allow_once", "b1");
        Check(!bound.Check(Edit, args, Risk.Regular, "b2", "t1", false).Allowed, "a grant is bound to its bindingId");
        Check(!bound.Check(Edit, args, Risk.Regular, "b1", "t2", false).Allowed, "a grant is bound to its turn");
        Check(bound.Check(Edit, args, Risk.Regular, "b1", "t1", false).Allowed, "the matching binding and turn may use it");
        Check(!bound.Check(Delete, args, Risk.High, "b1", "t1", false).Allowed, "a grant is bound to its tool");
        var ledger2 = new ApprovalLedger();
        string id2 = ledger2.Request(Edit, args, Risk.Regular, "b1", "t1");
        Check(!ledger2.Resolve(id2, "allow_once", "b9").Allowed, "an approval for a binding that has since changed is void");

        // ---- full tools ----
        var f = NewRig(PermissionMode.FullTools);
        Check(f.Gate.Evaluate(Edit, args).Verdict == Verdict.Deny && f.Gate.Evaluate(Script, new J()).Verdict == Verdict.Deny, "full tools stays off until enabled");
        try { f.Gate.SetFullTools(true, "yes"); Check(false, "weak confirm"); } catch (ArgumentException) { Check(true, "full tools needs the exact confirmation phrase"); }
        f.Gate.SetFullTools(true, "ENABLE-FULL-TOOLS");
        Check(f.Gate.Evaluate(Script, new J()).Verdict == Verdict.Allow && f.Gate.Authorize(Delete, delArgs, true).Allowed && f.Logged("permission.allow", Script), "full tools allows everything and says so in the audit");
        f.Original = true;
        Check(f.Gate.Evaluate(Edit, args).Verdict == Verdict.Deny && !f.Gate.Authorize(Edit, args, false).Allowed, "full tools never writes an original");

        // ---- privacy: cards show the script, audit never does ----
        const string secret = "SECRET-SCRIPT-7731 <img src=x onerror=alert(1)>";
        var p = NewRig(PermissionMode.Controlled);
        var scriptAsk = p.Gate.Evaluate(Script, JsonNode.Parse($$"""{"script":"{{secret.Replace("\"", "'")}}","slideId":256,"ids":[4,6],"refNo":7}""")!);
        var card = scriptAsk.Card!;
        Check(card["risk"]!.ToString() == "script" && card["script"]!.ToString().Contains("SECRET-SCRIPT-7731") && card["script"]!.ToString().Contains("<img"), "script card shows the script verbatim for the user to read");
        Check(card["warning"]!.ToString().Contains("本机用户权限") && card["warning"]!.ToString().Contains("不可回退") && !card["canCopyAllow"]!.GetValue<bool>(), "script card carries the risk note and no copy-allow");
        Check(card["detail"]!["slideId"]!.GetValue<int>() == 256 && card["detail"]!["ids"]!.AsArray().Count == 2 && card["detail"]!["refNo"]!.GetValue<int>() == 7, "script card names target slide and object ids");
        p.Gate.Decide(scriptAsk.PendingId!, "deny");
        Check(!string.Concat(p.Audit.Select(e => e.Kind + e.Tool + e.Reason)).Contains("SECRET") && !p.Audit.Any(e => e.Reason.Contains("onerror")), "audit rows carry no script text");
        var bash = p.Gate.Evaluate("Bash", JsonNode.Parse("""{"command":"del secret.txt"}"""));
        Check(bash.Card!["risk"]!.ToString() == "script" && bash.Card["script"]!.ToString() == "del secret.txt", "Bash approval shows the command");
        var write = p.Gate.Evaluate("Write", JsonNode.Parse("""{"file_path":"C:\\x\\y.txt","content":"DOCUMENT-BODY"}"""));
        Check(write.Card!["risk"]!.ToString() == "high" && !write.Card.ToJsonString().Contains("DOCUMENT-BODY"), "file write card does not echo file contents");
        return n;
    }
}
