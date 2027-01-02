"""Process-level permission flow: real host + real MCP relay, scripted Claude double speaking bidirectional stream-json.

No Office, no model, no network. Covers readonly flags, controlled approvals (once / copy / deny), executor-side
re-checks, high-risk interception, cancel, full-tools gating and audit redaction.
"""
import json
import os
import pathlib
import subprocess as sp
import sys
import tempfile
import time

root = pathlib.Path(__file__).resolve().parents[1]
if os.name == "nt":
    raise SystemExit("Linux/macOS only")
dll = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else root / "bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll"

FAKE = r'''#!/usr/bin/env python3
import json, sys, subprocess as sp
argv = sys.argv
flag = lambda name: argv[argv.index(name) + 1] if name in argv else None
stream = '--input-format' in argv
if stream:
    first = json.loads(sys.stdin.readline())
    req = json.loads(first['message']['content'])
else:
    req = json.load(sys.stdin)
task = req['task']
cfg = json.load(open(flag('--mcp-config')))['mcpServers']['ppt_live']
mcp = sp.Popen([cfg['command'], *cfg['args']], stdin=sp.PIPE, stdout=sp.PIPE, text=True)
n = [0]
def emit(p): print(json.dumps(p), flush=True)
def call(name, **a):
    print(json.dumps(dict(jsonrpc="2.0", id=9, method='tools/call', params=dict(name=name, arguments=a))), file=mcp.stdin, flush=True)
    r = json.loads(mcp.stdout.readline())['result']
    text = r['content'][0]['text']
    return r.get('isError', False), text
def ask(tool, tool_input):
    n[0] += 1
    rid = 'r%d' % n[0]
    emit(dict(type='control_request', request_id=rid, request=dict(subtype='can_use_tool', tool_name=tool, input=tool_input)))
    while True:
        line = sys.stdin.readline()
        assert line, 'stdin closed while waiting for a control_response'
        msg = json.loads(line)
        if msg.get('type') == 'control_response' and msg['response']['request_id'] == rid:
            body = msg['response']['response']
            if body['behavior'] == 'allow': assert body['updatedInput'] == tool_input, body
            return body['behavior']
P = 'mcp__ppt_live__'
ok = lambda r: not r[0]
if task == 'ro':
    assert not stream and flag('--permission-mode') == 'dontAsk' and '--strict-mcp-config' in argv and flag('--tools') == ''
    allowed = flag('--allowedTools').split(',')
    assert all(t.startswith(P) and '*' not in t for t in allowed) and P + 'slide_read' in allowed and P + 'layout_transform' not in allowed and P + 'powershell_com' not in allowed
    assert ok(call('slide_read', slideId=256))
    assert call('layout_transform', slideId=256, ids=[4], dx=10)[0]
    assert call('delete_selected', slideId=256, ids=[4])[0]
elif task == 'full':
    assert not stream and flag('--permission-mode') == 'bypassPermissions'
    r = call('delete_selected', slideId=256, ids=[4])
    assert ok(r) and json.loads(r[1])['count'] == 1, r
else:
    assert stream and flag('--permission-prompt-tool') == 'stdio' and flag('--permission-mode') == 'default'
    assert 'bypassPermissions' not in argv and '--tools' not in argv and '--allowedTools' not in argv and '--strict-mcp-config' not in argv
    move = dict(slideId=256, ids=[4], dx=10)
    if task == 'once':
        assert ask(P + 'slide_read', dict(slideId=256)) == 'allow'
        assert ask(P + 'layout_transform', move) == 'allow'
        assert ok(call('layout_transform', **move))
        refused = call('layout_transform', **move)          # the grant was one-shot
        assert refused[0] and '未获批准' in refused[1], refused
    elif task == 'deny':
        assert ask(P + 'layout_transform', move) == 'deny'
        refused = call('layout_transform', **move)          # a model that ignores the answer still cannot write
        assert refused[0] and '未获批准' in refused[1], refused
    elif task == 'copy1':
        assert ask(P + 'layout_transform', move) == 'allow' and ok(call('layout_transform', **move))
        move2 = dict(slideId=256, ids=[4], dx=3)
        assert ask(P + 'layout_transform', move2) == 'allow' and ok(call('layout_transform', **move2))   # no card for this one
        delete = dict(slideId=256, ids=[6])
        assert ask(P + 'delete_selected', delete) == 'deny'
        for extra in ({}, dict(confirmed=True)):
            refused = call('delete_selected', **delete, **extra)
            assert refused[0] and '未获批准' in refused[1], refused
    elif task == 'copy2':
        assert ask(P + 'layout_transform', dict(slideId=256, ids=[4], dx=2)) == 'allow'    # copy-allow outlives the turn, not the document
        assert ask(P + 'delete_selected', dict(slideId=256, ids=[6])) == 'allow'
        r = call('delete_selected', slideId=256, ids=[6])
        assert ok(r) and json.loads(r[1])['count'] == 1, r
    elif task == 'script':
        assert ask(P + 'powershell_com', dict(script="SECRET-SCRIPT-7731 Start-Sleep 1", slideId=256, ids=[4], refNo=7)) == 'deny'
        assert ask('Bash', dict(command="del SECRET-CMD-5521")) == 'deny'
        assert ask('Write', dict(file_path="C:/x/y.txt", content="SECRET-BODY-1180")) == 'deny'
        refused = call('powershell_com', script="SECRET-SCRIPT-7731")
        assert refused[0] and '未获批准' in refused[1], refused
    elif task == 'wait':
        ask(P + 'layout_transform', move)
        call('layout_transform', **move)
mcp.stdin.close()
mcp.wait(timeout=10)
emit(dict(type='result', result='done'))
if stream:
    sys.stdin.read()
'''

# Unix domain socket paths are short on macOS: keep the scratch folder under /tmp.
with tempfile.TemporaryDirectory(dir="/tmp" if os.path.isdir("/tmp") else None) as tmp:
    d = pathlib.Path(tmp)
    exe = d / "claude"
    exe.write_text(FAKE)
    exe.chmod(0o700)
    env = dict(os.environ, PATH=tmp + os.pathsep + os.environ["PATH"], TMPDIR=tmp, XDG_DATA_HOME=tmp)
    proc = sp.Popen(["dotnet", str(dll), "--test-dialog", str(root / "examples/Practice.pptx"), "--host"],
                    env=env, text=True, stdin=sp.PIPE, stdout=sp.PIPE)
    events, seq = [], [0]

    def write(i, op, **args):
        print(json.dumps(dict(id=i, op=op, args=args)), file=proc.stdin, flush=True)

    def run(op, decisions=(), until=None, **args):
        """Sends one op, answers permission cards from `decisions`, returns (reply, seen permission cards)."""
        seq[0] += 1
        rid = "q%d" % seq[0]
        write(rid, op, **args)
        queue, cards = list(decisions), []
        while True:
            line = proc.stdout.readline()
            assert line, "host exited"
            r = json.loads(line)
            if r.get("event") == "permission":
                card = r["data"]
                cards.append(card)
                risk, decision = queue.pop(0)
                assert card["risk"] == risk, (card["risk"], risk, card)
                seq[0] += 1
                write("d%d" % seq[0], "permission_decide", id=card["id"], decision=decision)
            elif r.get("event") in ("permission_state", "permission_cancel"):
                events.append(r)
            elif r.get("event") == "progress" and until and until(r):
                until(r)
            elif r.get("id") == rid:
                assert not queue, "expected cards not shown: %s reply=%s" % (queue, json.dumps(r, ensure_ascii=False)[:600])
                return r, cards
            elif str(r.get("id", "")).startswith("d"):
                assert r["ok"], r

    def ok(reply):
        assert reply["ok"], reply
        return reply["result"]

    ref = dict(slideId=256, shapes=[dict(id=i) for i in [4, 6]])
    chat = lambda task, decisions=(), **kw: run("chat", decisions, prompt=task, pinned=ref, references=[ref], **kw)

    def x_of(shape_id):
        slide = ok(run("slide_read", slideId=256)[0])
        return next(s["x"] for s in slide["shapes"] if s["id"] == shape_id)

    def shape_ids():
        return [s["id"] for s in ok(run("slide_read", slideId=256)[0])["shapes"]]

    status = ok(run("status")[0])
    assert status["permission"] == dict(mode="controlled", copyAllow=False, fullTools=False), status["permission"]
    start_x = x_of(4)

    # 1. read-only: exact whitelist, no prompts, writes refused by the relay.
    r, cards = chat("ro", mode="readonly")
    assert ok(r) and not cards and x_of(4) == start_x

    # 2. legacy allow=true is controlled, never bypass. Regular write: one card, allow once, then the grant is spent.
    r, cards = chat("once", [("regular", "allow_once")], allow=True)
    assert ok(r) and len(cards) == 1 and cards[0]["canCopyAllow"] and cards[0]["tool"].endswith("layout_transform"), cards
    assert x_of(4) == start_x + 10, "the approved write ran exactly once"

    # 3. deny: zero side effects even when the model tries anyway.
    r, cards = chat("deny", [("regular", "deny")], mode="controlled")
    assert ok(r) and len(cards) == 1 and x_of(4) == start_x + 10

    # 4. copy-allow: second regular write needs no card; delete still asks and is refused without approval.
    r, cards = chat("copy1", [("regular", "copy_allow"), ("high", "deny")], mode="controlled")
    assert ok(r) and len(cards) == 2 and not cards[1]["canCopyAllow"] and cards[1]["tool"].endswith("delete_selected"), cards
    assert x_of(4) == start_x + 23 and 6 in shape_ids(), "both regular writes ran, delete did not"
    assert any(e["event"] == "permission_state" and e["data"]["copyAllow"] for e in events)
    assert ok(run("status")[0])["permission"]["copyAllow"] is True

    # 5. copy-allow survives into the next turn of the same document; a high-risk approval still works once.
    r, cards = chat("copy2", [("high", "allow_once")], mode="controlled")
    assert ok(r) and len(cards) == 1 and 6 not in shape_ids(), "approved delete ran, with host-set confirmation"

    ref["shapes"] = [dict(id=4)]  # shape 6 is gone; the stable reference must follow

    # 6. revoking copy-allow makes regular writes ask again.
    assert ok(run("permission_revoke")[0])["copyAllow"] is False
    r, cards = chat("deny", [("regular", "deny")], mode="controlled")
    assert ok(r) and len(cards) == 1

    # 7. scripts and built-ins: shown in full, high risk, no copy-allow, and nothing runs.
    r, cards = chat("script", [("script", "deny"), ("script", "deny"), ("high", "deny")], mode="controlled")
    assert ok(r) and len(cards) == 3
    script = cards[0]
    assert "SECRET-SCRIPT-7731" in script["script"] and "本机用户权限" in script["warning"] and "不可回退" in script["warning"]
    assert script["detail"]["ids"] == [4] and script["detail"]["slideId"] == 256 and not script["canCopyAllow"]
    assert cards[1]["script"] == "del SECRET-CMD-5521" and cards[2]["risk"] == "high" and "SECRET-BODY-1180" not in json.dumps(cards[2])

    # 8. cancelling a turn that is waiting for approval withdraws the card and writes nothing.
    write("wait", "chat", prompt="wait", mode="controlled", pinned=ref, references=[ref])
    card = None
    while card is None:
        r = json.loads(proc.stdout.readline())
        if r.get("event") == "permission":
            card = r["data"]
    write("stop", "cancel")
    gone = False
    while True:
        r = json.loads(proc.stdout.readline())
        gone = gone or (r.get("event") == "permission_cancel" and r["data"]["id"] == card["id"])
        if r.get("id") == "wait":
            assert not r["ok"] and "停止" in r["error"]
            break
    assert gone, "the pending card was withdrawn"
    stale, _ = run("permission_decide", id=card["id"], decision="allow_once")
    assert not stale["ok"], "a withdrawn card cannot be answered"
    assert x_of(4) == start_x + 23

    # 9. full tools: off by default, exact phrase to enable, bypass only then, still no model-set confirmation needed.
    r, _ = chat("full", mode="full_tools", fullToolsConfirmed=True)
    assert not r["ok"] and "全工具" in r["error"]
    assert not run("permission_full_tools", enable=True, confirm="yes")[0]["ok"]
    assert ok(run("permission_full_tools", enable=True, confirm="ENABLE-FULL-TOOLS")[0])["fullTools"] is True
    r, _ = chat("full", mode="full_tools")
    assert not r["ok"], "full tools needs the per-turn confirmation as well"
    assert 4 in shape_ids()
    r, cards = chat("full", mode="full_tools", fullToolsConfirmed=True)
    assert ok(r) and not cards
    assert ok(run("permission_full_tools", enable=False, confirm="")[0])["fullTools"] is False

    # 10. audit: request/allow/deny/copy_allow/block exist, keyed by binding and turn, with no script or document text.
    proc.stdin.close()
    assert proc.wait(timeout=10) == 0
    log = next(d.rglob("operations.jsonl")).read_text(encoding="utf-8")
    rows = [json.loads(line) for line in log.splitlines()]
    kinds = {r["op"] for r in rows}
    assert {"permission.request", "permission.allow", "permission.deny", "permission.copy_allow", "permission.block"} <= kinds, kinds
    perm = [r for r in rows if r["op"].startswith("permission.")]
    assert all(r["bindingId"] and r["extra"]["tool"] is not None and r["extra"]["mode"] in ("readonly", "controlled", "full_tools") for r in perm if r["op"] != "permission.full_tools")
    assert any(r["turnId"] for r in perm if r["op"] == "permission.request")
    assert any(r["op"] == "chat" and (r["extra"] or {}).get("mode") == "full_tools" for r in rows), "full tools turns are distinguishable in the log"
    assert any(r["op"] == "chat" and (r["extra"] or {}).get("mode") == "controlled" for r in rows)
    for secret in ("SECRET-SCRIPT-7731", "SECRET-CMD-5521", "SECRET-BODY-1180", "Start-Sleep"):
        assert secret not in log, "leaked into the diagnostic log: " + secret
    print("PASS permission flow: readonly whitelist, controlled once/copy/deny, executor re-check, high-risk, cancel, full tools, redacted audit")
