// Runs against the real stdio server, even if Excel is not installed.
// No valid write, sheet, formatting or macro calls are sent.
import { spawnSync } from 'node:child_process';
import { resolve, join } from 'node:path';
import { tmpdir } from 'node:os';
import { mkdtempSync, mkdirSync, readFileSync, writeFileSync, rmSync } from 'node:fs';
import { randomUUID } from 'node:crypto';
import assert from 'node:assert/strict';

const file = resolve(process.argv[2] || 'bridge-win/bin/Release/net8.0/win-x64/publish/ExcelComBridge.exe');
const runner = file.endsWith('.dll') ? 'dotnet' : process.env.EXCEL_BRIDGE_RUNNER;
const expected = [
  'plan_task', 'advanced_batch', 'build_live_dashboard', 'polish_dashboard',
  'get_active_context', 'read_range', 'write_range', 'format_range', 'batch_write', 'batch_format', 'verify_report', 'check_presentation','vba_project_status','set_dashboard_filters',
  'inspect_workbook_structure', 'diagnose_workbook', 'manage_sheet', 'create_pivot_or_table',
  'create_chart', 'list_charts', 'vba_list_modules', 'vba_upsert_module', 'vba_run_macro',
  'describe_chart', 'modify_chart', 'list_pivots', 'describe_pivot', 'modify_pivot',
  'list_shapes', 'modify_shape', 'list_slicers', 'filter_slicer', 'create_slicer',
  'workbook_catalog', 'inspect_range', 'find_cells', 'edit_range', 'sort_range',
  'filter_range', 'modify_table', 'manage_name', 'edit_validation', 'conditional_format',
  'worksheet_view', 'sheet_layout', 'recalculate', 'save_workbook_copy', 'export_sheet_pdf',
  'excel_object'
];
function request(id, method, params) {
  return JSON.stringify({ jsonrpc: '2.0', id, method, params });
}
const input = [
  request(1, 'initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 'smoke', version: '1' } }),
  request(undefined, 'notifications/initialized'),
  request('tools', 'tools/list', {}),
  request(3, 'tools/call', { name: 'write_range', arguments: { sheet: '测试', start_cell: 'B2', values: [[1, 2], [3]] } }),
  request(4, 'tools/call', { name: 'not_a_tool' }),
  request(5, 'not/a/method'),
  '{invalid',
  request(7, 'tools/call', { name: 'get_active_context', arguments: {} }),
  request(0, 'ping'),
  request(8, 'tools/call', { name: 'format_range', arguments: { sheet: 'Raw', range: 'A1', font_size: -1 } }),
  request(9, 'tools/call', { name: 'format_range', arguments: { sheet: 'Raw', range: 'A1', border_color_hex: '#123456' } }),
  request(10, 'tools/call', { name: 'modify_chart', arguments: { sheet: 'Raw', chart_name: 'W', series_color_hex: '#145155' } }),
  request(11, 'tools/call', { name: 'batch_write', arguments: { sheet: 'Report', blocks: [{ start_cell:'A1',is_formula:true,values:[['=INDIRECT(A1)']] }] } }),
  request(12, 'tools/call', { name: 'batch_format', arguments: { sheet: 'Report', formats: [{range:'A1',highlight_above:1}] } }),
  request(13, 'tools/call', { name: 'verify_report', arguments: { sheet: 'Report', range:'A1:E13',expected_series:['Net'] } }),
  request(14, 'tools/call', { name: 'create_chart', arguments: { source_sheet:'Report',source_range:'A1:D13',dest_sheet:'Report',dest_range:'F2:Q20',
    chart_type:'line',chart_name:'Net',title:'Net',series_names:['Net','Net'] } }),
  request(15, 'tools/call',{name:'check_presentation',arguments:{color_pairs:['#FFFFFF/#000000','#FFFFFF/#FFFFFF']}}),
  request(16, 'tools/call',{name:'check_presentation',arguments:{sheet:'Raw',member:'Activate'}}),
  ''
].join('\n');
// Exercise the real argument dispatcher. A probe without a binding must
// fail closed (including on Windows), never fall through to the usage path.
const probe=spawnSync(runner || file, runner ? [file,'--probe-anchor'] : ['--probe-anchor'], {
  env: {...process.env,EXCEL_SIDECAR_BINDING_ID:'invalid',EXCEL_SIDECAR_PROBE_STAMP:''},
  input:'',encoding:'utf8',windowsHide:true,timeout:20000
});
if(probe.error) throw probe.error;
assert.notEqual(probe.status,0);
assert.doesNotMatch(probe.stderr,/Usage:/);
assert.equal(probe.stdout,'');
const child = spawnSync(runner || file, runner ? [file, '--mcp'] : ['--mcp'], {
  // A nonempty, nonexistent HWND file disables standalone Excel discovery.
  env: { ...process.env, EXCEL_SIDECAR_HWND_FILE: 'smoke-missing-' + randomUUID() },
  input, encoding: 'utf8', windowsHide: true, timeout: 60000, maxBuffer: 4 * 1024 * 1024
});
if (child.error) throw child.error;
assert.equal(child.status, 0, child.stderr);
const lines = child.stdout.trim().split(/\r?\n/).map(line => JSON.parse(line));
assert.deepEqual(lines.map(x => x.id), [1, 'tools', 3, 4, 5, null, 7, 0, 8, 9, 10, 11, 12, 13, 14, 15, 16]);
assert(lines.every(x => x.jsonrpc === '2.0' && !!x.result !== !!x.error));
assert.equal(lines[0].result.protocolVersion, '2025-06-18');
assert(lines[0].result.capabilities.tools);
assert.equal(lines[0].result.serverInfo.version,'0.8.0');
const { tools } = lines[1].result;
assert.deepEqual(tools.map(t => t.name).sort(), expected.sort());
for (const { inputSchema: s } of tools) {
  assert.equal(s.type, 'object');
  assert(s.required.every(key => Object.hasOwn(s.properties, key)));
  assert.equal(s.additionalProperties, false);
  for (const [field, prop] of Object.entries(s.properties)) {
    assert(['string','integer','number','boolean','array'].includes(prop.type),field);
    if(prop.type==='array') assert(prop.items,field);
    if(prop.enum) assert.equal(prop.type,'string',field);
    if (field === 'values') assert.equal(prop.items.type, 'array');
  }
}
const schema = name => tools.find(t=>t.name===name).inputSchema.properties;
assert.equal(schema('excel_object').path.items.type,'array');
assert.equal(schema('modify_chart').series_index.type,'integer');
assert.equal(schema('modify_shape').font_size.type,'number');
assert.equal(schema('modify_chart').series_color_hex.type,'string');
assert.equal(schema('format_range').font_size.type,'number');
assert.equal(schema('format_range').wrap_text.type,'boolean');
assert.deepEqual(schema('format_range').border.enum,['outline','grid','bottom']);
assert.deepEqual(schema('format_range').autofit.enum,['columns','rows','both']);
assert.deepEqual(lines.slice(8,15).map(x=>x.error.code),Array(7).fill(-32602));
assert.equal(tools.find(t=>t.name==='check_presentation').annotations.readOnlyHint,true);
const colors=JSON.parse(lines[15].result.content[0].text);
assert.deepEqual(colors.contrast.samples.map(p=>[p.ratio,p.passed]),[[21,true],[1,false]]);
assert.equal(colors.printSetup,null);
assert.equal(lines[16].error.code,-32602);
assert.equal(schema('batch_write').blocks.items.additionalProperties,false);
assert.deepEqual(schema('batch_write').blocks.items.required,['start_cell','values']);
assert.equal(schema('batch_write').blocks.items.properties.values.items.type,'array');
assert.equal(schema('batch_format').formats.items.properties.highlight_above.type,'number');
assert.equal(schema('create_chart').series_names.items.type,'string');
assert.equal(schema('modify_chart').line_width.type,'number');
assert.equal(tools.find(t=>t.name==='verify_report').annotations.readOnlyHint,true);
assert.equal(schema('filter_slicer').items.type,'array');
assert.equal(schema('edit_range').confirm.type,'boolean');
assert.deepEqual(lines.slice(2, 6).map(x => x.error.code), [-32602, -32602, -32601, -32700]);
const { isError, content } = lines[6].result;
assert.equal(isError, true, 'No workbook may be accessible during this test.');
assert.equal(content[0].type, 'text');
assert(content[0].text.length > 0);

assert.deepEqual(lines[7].result, {});
// Actual stdio calls with a host-created task file. Do not attach to Excel.
assert.deepEqual(schema('plan_task').mode.enum,['standard','advanced']);
assert.equal(schema('advanced_batch').steps.items.additionalProperties,false);
assert.equal(tools.find(t=>t.name==='plan_task').annotations.readOnlyHint,true);
assert.equal(tools.find(t=>t.name==='build_live_dashboard').annotations.readOnlyHint,false);
const root = mkdtempSync(join(tmpdir(),'sidecar-plan-'));
try {
  const turn=join(root,'1');
  mkdirSync(turn);
  writeFileSync(join(root,'current.txt'),'1');
  writeFileSync(join(turn,'sidecar-request.json'),JSON.stringify({mode:'auto',references:[]}));
  const call=(id,args)=>request(id,'tools/call',{name:'plan_task',arguments:args});
  const payload=[
    request(1,'initialize',{protocolVersion:'2025-06-18'}),
    call(2,{mode:'standard',reason:'本轮只读两项数据。',roles:[]}),
    call(3,{mode:'advanced',reason:'需要联动图表。',dependencies:['确认数据源','再绑定图表']}),
    call(4,{mode:'standard',reason:'不能静默降级。'}),
    call(5,{mode:'auto',reason:'非法模式'}),
    request(6,'tools/call',{name:'advanced_batch',arguments:{sheet:'A',restricted_ps:'not an instruction'}}),
    request(7,'ping',{}),''
  ].join('\n');
  const task=spawnSync(runner || file,runner?[file,'--mcp']:['--mcp'],{
    env:{...process.env,EXCEL_SIDECAR_TURNS:root,EXCEL_SIDECAR_REQUIRE_PLAN:'1',EXCEL_SIDECAR_HWND_FILE:join(root,'missing')},
    input:payload,encoding:'utf8',windowsHide:true,timeout:30000
  });
  if (task.error) throw task.error;
  assert.equal(task.status,0,task.stderr);
  const replies=task.stdout.trim().split(/\r?\n/).map(s=>JSON.parse(s));
  assert.deepEqual(replies.map(reply=>reply.id),[1,2,3,4,5,6,7]);
  for(const [index,mode] of [[1,'standard'],[2,'advanced']]) {
    assert.equal(replies[index].result.isError,false);
    assert.equal(JSON.parse(replies[index].result.content[0].text).mode,mode);
  }
  assert.equal(replies[3].result.isError,true);
  assert.deepEqual(replies.slice(4,6).map(reply=>reply.error.code),[-32602,-32602]);
  assert.equal(JSON.parse(readFileSync(join(turn,'sidecar-plan.json'),'utf8')).mode,'advanced');
  assert.deepEqual(replies[6].result,{});
} finally {
  rmSync(root,{recursive:true,force:true,maxRetries:3});
}
console.log('MCP smoke passed. 49 tools, notifications, schema, validation, recovery, isolated no-Excel response and ping.');
