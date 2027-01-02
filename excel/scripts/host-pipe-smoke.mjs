// Process-level smoke for the single-STA host: real `--host --pipe` and `--mcp --pipe` processes over a real
// CurrentUserOnly named pipe. No Excel, no Claude, no network. Only non-COM calls are made.
//   node scripts/host-pipe-smoke.mjs bridge-win/bin/Release/net8.0/ExcelComBridge.dll
import { spawn } from 'node:child_process';
import { createInterface } from 'node:readline';
import { randomBytes } from 'node:crypto';
import { resolve } from 'node:path';
import assert from 'node:assert/strict';

const file = resolve(process.argv[2] || 'bridge-win/bin/Release/net8.0/win-x64/publish/ExcelComBridge.exe');
const runner = file.endsWith('.dll') ? 'dotnet' : process.env.EXCEL_BRIDGE_RUNNER;
const launch = args => (runner ? [runner, [file, ...args]] : [file, args]);
const BINDING = '0000002a' + randomBytes(12).toString('hex');
const OTHER = '0000002b' + randomBytes(12).toString('hex');
const pipe = 'excel-live-' + randomBytes(4).toString('hex');
const within = (ms, promise, what) => Promise.race([promise, new Promise((_, no) => setTimeout(() => no(new Error('timeout: ' + what)), ms))]);

function start(args, binding) {
  const [cmd, argv] = launch(args);
  const child = spawn(cmd, argv, { env: { ...process.env, EXCEL_SIDECAR_BINDING_ID: binding }, stdio: ['pipe', 'pipe', 'pipe'], windowsHide: true });
  const lines = [];
  const waiters = [];
  createInterface({ input: child.stdout }).on('line', line => { const w = waiters.shift(); if (w) w(line); else lines.push(line); });
  const next = () => (lines.length ? Promise.resolve(lines.shift()) : new Promise(r => waiters.push(r)));
  const exit = new Promise(r => child.on('exit', (code, signal) => r({ code, signal })));
  return { child, next, exit, send: text => child.stdin.write(text + '\n') };
}
const rpc = (id, method, params = {}) => JSON.stringify({ jsonrpc: '2.0', id, method, params });
async function ask(proc, id, method, params) {
  proc.send(rpc(id, method, params));
  return JSON.parse(await within(20000, proc.next(), `${method} reply`));
}

const host = start(['--host', '--pipe', pipe], BINDING);
const ready = JSON.parse(await within(20000, host.next(), 'host_ready'));
assert.deepEqual(ready, { event: 'host_ready', pipe });

// 1. Normal dispatch through the relay: initialize, 49 tools, validation error, unknown tool.
const relay = start(['--mcp', '--pipe', pipe], BINDING);
const init = await ask(relay, 1, 'initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'smoke', version: '1' } });
assert.equal(init.result.serverInfo.name, 'excel-live');
relay.send(JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' })); // a notification must stay silent
const tools = await ask(relay, 2, 'tools/list');
assert.equal(tools.result.tools.length, 49);
const invalid = await ask(relay, 3, 'tools/call', { name: 'format_range', arguments: { sheet: 'Raw', range: 'A1', font_size: -1 } });
assert.equal(invalid.error.code, -32602, 'argument validation still runs on the host');
assert.equal((await ask(relay, 4, 'tools/call', { name: 'not_a_tool' })).error.code, -32602);
assert.deepEqual((await ask(relay, 5, 'ping')).result, {});

// 2. A relay carrying a stale bindingId is refused by the host. Nothing is dispatched.
const stale = start(['--mcp', '--pipe', pipe], OTHER);
const refused = await ask(stale, 10, 'tools/list');
assert.equal(refused.id, 10);
assert.equal(refused.error.data.code, 'binding_stale');
assert.equal(refused.result, undefined);
stale.child.stdin.end();
assert.equal((await within(10000, stale.exit, 'stale relay exit')).code, 0);

// 3. The sidecar invalidates the binding (workbook closed or replaced): even the original relay is refused.
host.send(JSON.stringify({ op: 'invalidate' }));
await new Promise(r => setTimeout(r, 150));
assert.equal((await ask(relay, 6, 'tools/list')).error.data.code, 'binding_stale');
host.send(JSON.stringify({ op: 'bind', bindingId: OTHER }));
await new Promise(r => setTimeout(r, 150));
assert.equal((await ask(relay, 7, 'tools/list')).error.data.code, 'binding_stale', 'rebinding retires the old id');
const fresh = start(['--mcp', '--pipe', pipe], OTHER);
assert.equal((await ask(fresh, 1, 'tools/list')).result.tools.length, 49, 'the new binding is admitted');
fresh.child.stdin.end();
await within(10000, fresh.exit, 'fresh relay exit');

// 4. Closing the host's stdin shuts it down and reclaims it. The orphaned relay reports it and exits.
host.child.stdin.end();
assert.equal((await within(15000, host.exit, 'host exit')).code, 0);
const orphan = await ask(relay, 8, 'ping');
assert.equal(orphan.error.data.code, 'closing');
assert.equal((await within(10000, relay.exit, 'relay exit')).code, 1);

// 5. Guard rails: bad pipe names never form a path, and a relay with no host fails fast.
const [c1, a1] = launch(['--host', '--pipe', '../escape']);
const bad = spawn(c1, a1, { stdio: ['pipe', 'pipe', 'pipe'] });
assert.equal((await within(15000, new Promise(r => bad.on('exit', code => r(code))), 'bad name')), 2);
console.log('host pipe smoke OK: dispatch, stale bindingId refused, invalidate/rebind, host shutdown reclaimed');
