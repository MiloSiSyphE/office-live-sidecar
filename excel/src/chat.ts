import { tr, systemText } from './i18n'
import type { TaskMode } from './references'
import type { Status } from './selection'
import type { Report as ImportReport } from './components/WorkbookImport'
import { batchPreview, briefToolError, chartLookupError, dashboardImpact, progressKind, readBatch, readDashboard, readPlan, readVerification, verificationHeaderError, verificationNotice, type DashboardResult, type BatchResult, type Plan, type ProgressKind } from './task-progress'
type Json = Record<string, unknown>
const obj = (v: unknown): Json => v && typeof v === 'object' ? v as Json : {}
const str = (v: unknown) => typeof v === 'string' ? v : ''
const items = (v: unknown) => Array.isArray(v) ? v.map(obj) : []

export type ChatEvent = { event:'data'; data:Json } | { event:'exit'; code:number | null; message?:string | null }
export interface Question { question:string; options:{ label:string; description:string }[]; multiSelect:boolean }
export interface Permission {
  requestId:string
  tool:string
  input:Json
  remember:boolean
  clarify?:boolean
  questions:Question[]
}
export interface Tool {
  kind?:ProgressKind
  plan?:Plan
  batch?:BatchResult
  dashboard?:DashboardResult
  verify?:VerifyTarget
  check?:ReturnType<typeof readVerification>
  id:string
  label:string
  labelEn?:string
  scope:string
  scopeEn?:string
  state:'running' | 'done' | 'failed' | 'unknown'
  error?:string
}
export interface Turn {
  bindingId?:string
  workbookKey?:string
  requested:TaskMode
  prompt:string
  cited?:string
  targets?:string
  text:string
  partial:string
  tools:Tool[]
  state:'running' | 'done' | 'error' | 'stopped'
  error?:string
  unsent?:boolean
}

export interface Operation {
  seq:number
  callSeq?:number
  tool:string
  phase:'started'|'succeeded'|'failed'
  mutating:boolean
  risk?:'read'|'write'|'high'|'external'
  sheet?:string
  range?:string
  action?:string
}
export interface RewindPreview {
  turnId:number | null
  hasSnapshot:boolean
  operations:Operation[]
  workbook?:string
  warning?:string
}
export interface RewindResult {
  id:number
  workbookRestored:boolean
  status?:Status
  report?:ImportReport
  backupPath?:string
  restoredPath?:string
  warning?:string
}

// Keep the call's original position even if several calls overlap.
export function operationHistory(events:Operation[]) {
  const calls = new Map<number,Operation>()
  for(const entry of [...events].sort((a,b)=>a.seq-b.seq)) {
    const key = entry.callSeq ?? entry.seq
    const start = calls.get(key)
    calls.set(key, start ? {...start,...entry,seq:start.seq,
      sheet:entry.sheet || start.sheet,range:entry.range || start.range,action:entry.action || start.action,
      mutating:start.mutating || entry.mutating} : entry)
  }
  return Array.from(calls.values())
}

export function newTurn(prompt:string, cited?:string,requested:TaskMode='auto'): Turn {
  return { prompt, cited, requested, text:'', partial:'', tools:[], state:'running' }
}
type Label = [string,string]
const actions: Record<string,Label> = {
  set_dashboard_filters:['更新看板筛选','Update dashboard filters'],vba_project_status:['检查 VBA 工程状态','Check the VBA project'],check_presentation:['检查配色与打印','Check colors and printing'],plan_task:['选择任务模式','Choose task mode'],advanced_batch:['执行整批 Excel 操作','Run a batch of Excel operations'],build_live_dashboard:['新建联动看板','Build an interactive dashboard'],polish_dashboard:['统一看板样式与打印布局','Format the dashboard and print layout'],
  get_active_context:['确认当前工作簿','Check the current workbook'], read_range:['读取单元格','Read cells'], write_range:['写入单元格','Write cells'], format_range:['设置格式','Format cells'],
  inspect_workbook_structure:['梳理工作簿结构','Inspect workbook structure'], diagnose_workbook:['检查公式与数据','Check formulas and data'], manage_sheet:['管理工作表','Manage sheets'],
  create_pivot_or_table:['创建透视表或数据表','Create a PivotTable or table'], list_charts:['列出图表','List charts'], create_chart:['创建图表','Create a chart'],
  describe_chart:['检查图表','Inspect a chart'], modify_chart:['编辑图表','Edit a chart'], list_pivots:['列出透视表','List PivotTables'], describe_pivot:['检查透视表','Inspect a PivotTable'],
  modify_pivot:['编辑透视表','Edit a PivotTable'], inspect_range:['检查单元格','Inspect cells'], edit_range:['编辑单元格','Edit cells'], sort_range:['排序','Sort'],
  filter_range:['筛选','Filter'], modify_table:['编辑结构化表','Edit a table'], list_shapes:['列出形状','List shapes'], modify_shape:['编辑形状','Edit a shape'],
  list_slicers:['列出切片器','List slicers'], filter_slicer:['筛选切片器','Filter a slicer'], create_slicer:['创建切片器','Create a slicer'], manage_name:['管理名称','Manage names'],
  edit_validation:['数据验证','Set data validation'],conditional_format:['条件格式','Set conditional formatting'],worksheet_view:['调整视图','Change the sheet view'],sheet_layout:['编辑布局','Edit sheet layout'],
  find_cells:['查找单元格','Find cells'],recalculate:['重算公式','Recalculate formulas'],workbook_catalog:['工作簿目录','List workbook objects'],export_sheet_pdf:['导出 PDF','Export to PDF'],
  save_workbook_copy:['另存工作簿副本','Save a workbook copy'],excel_object:['访问 Excel 对象','Access an Excel object'],
  batch_write:['批量写入','Write multiple ranges'], batch_format:['批量设置格式','Format multiple ranges'], verify_report:['核对报表与图表','Verify the report and charts'],
  vba_list_modules:['读取 VBA 模块','Read VBA modules'], vba_upsert_module:['写入 VBA 模块','Write a VBA module'], vba_run_macro:['执行 VBA 宏','Run a VBA macro'],
}
export function toolLabel(name:string) {
  const key = name.replace(/^mcp__excel-live__/, '')
  return Object.hasOwn(actions,key) ? tr(...actions[key]!) : name
}
const sheetActions:Record<string,Label> = {
  create:['新建工作表','Create a sheet'], duplicate:['复制工作表','Copy a sheet'], rename:['重命名工作表','Rename a sheet'], move:['移动工作表','Move a sheet'], delete:['删除工作表','Delete a sheet'],
}
const rangeActions:Record<string,Label> = {
  clear:['清空区域','Clear a range'], clear_contents:['清空内容','Clear contents'], clear_formats:['清除格式','Clear formatting'], delete_up:['删除并向上移动单元格','Delete cells and shift up'],
  delete_left:['删除并向左移动单元格','Delete cells and shift left'], deduplicate:['删除重复项','Remove duplicates'], merge:['合并单元格','Merge cells'], insert_down:['插入单元格并向下移动','Insert cells and shift down'], insert_right:['插入单元格并向右移动','Insert cells and shift right'],
}
const nativeActions:Record<string,Label> = {
  set:['修改 Excel 对象属性','Change an Excel object property'], call:['执行 Excel 对象方法','Call an Excel object method'], get:['读取 Excel 对象属性','Read an Excel object property'], capabilities:['查看 Excel 对象支持的操作','List supported Excel operations'],
}
const externalActions:Record<string,Label> = {
  Bash:['运行系统命令','Run a system command'], PowerShell:['运行系统命令','Run a system command'], Write:['写入本地文件','Write a local file'], Edit:['编辑本地文件','Edit a local file'], Read:['读取本地文件','Read a local file'],
  WebFetch:['访问网站','Visit a website'], WebSearch:['搜索网络','Search the web'], AskUserQuestion:['询问信息','Ask a question'],
}
function operationLabel(name:string,input:Json):Label {
  if (!name.startsWith('mcp__excel-live__')) return Object.hasOwn(externalActions,name)
    ? externalActions[name]! : name.startsWith('mcp__')?['调用其他 MCP 工具','Use another MCP tool']:['调用其他工具','Use another tool']
  const key = name.slice('mcp__excel-live__'.length)
  const action = str(input.action)
  const labels = key==='manage_sheet' ? sheetActions : key==='edit_range' ? rangeActions : key==='excel_object' ? nativeActions : null
  if (labels && Object.hasOwn(labels,action)) return labels[action]!
  return Object.hasOwn(actions,key) ? actions[key]! : ['调用其他 Excel 工具','Use another Excel tool']
}
const location = (sheet:unknown,address:unknown)=>[sheet,address].map(str).filter(Boolean).join('!')
function selectedSeries(value:unknown) {
  return Array.isArray(value) ? value.map(str).filter(Boolean) : []
}
function operationScope(input:Json,showSeries=false):Label {
  const blocks = items(input.blocks), formats = items(input.formats)
  const source = location(input.sheet || input.source_sheet || input.sheet_name, input.range || input.source_range
    || input.start_cell || input.pivot_name || input.chart_name || input.shape_name || input.slicer_name
    || input.table_name || input.object_name || input.module_name || input.macro_name || input.member || input.name
    || input.path || input.file_path)
  const dest = location(input.dest_sheet || input.target_sheet,input.dest_range || input.dest_cell)
  const count = blocks.length || formats.length
  const series = showSeries ? selectedSeries(input.series_names || input.expected_series) : []
  const place=[source,dest].filter(Boolean).join(' → ')
  return [
    place+(count ? ' · '+count+' 个区域' : '')+(series.length ? ' · '+series.join('、') : ''),
    place+(count ? ' · '+count+(count===1?' range':' ranges') : '')+(series.length ? ' · '+series.join(', ') : ''),
  ]
}
function blockSize(block:Json) {
  const v = block.values
  return Array.isArray(v) && Array.isArray(v[0])
    ? tr(v.length+' 行 × '+v[0].length+' 列',v.length+' × '+v[0].length) : ''
}
export function describePermission(permission:Permission) {
  const {tool,input} = permission
  const label = tr(...operationLabel(tool,input))
  let scope = tr(...operationScope(input))
  const key = tool.startsWith('mcp__excel-live__') ? tool.slice('mcp__excel-live__'.length) : ''
  let impact = tr('请核对该操作及参数。','Review the operation and its arguments.')
  const series = selectedSeries(input.series_names)
  const sep=tr('、',', ')
  if (!key) {
    impact = input.command && (tool==='Bash' || tool==='PowerShell') ? tr('可能影响本机或外部系统。请先核对完整命令。','This may affect your computer or external systems. Check the full command first.') :
      tr('此操作不属于 Excel 常规权限范围，请先核对工具及完整参数。','This action falls outside standard Excel permissions. Check the tool and all arguments first.')
  } else if (key==='check_presentation') {
    const pairs=selectedSeries(input.color_pairs)
    const checks=[input.sheet?tr('指定工作表的打印属性','sheet print settings'):'',pairs.length?tr('配色对比度（'+pairs.join('、')+'）','color contrast ('+pairs.join(', ')+')'):'']
    const what=checks.filter(Boolean).join(tr('和',' and ')) || tr('配色和打印设置','colors and print settings')
    impact=tr('只读核对'+what+'。不会更改工作簿或运行系统命令。','Check '+what+'. This read-only check leaves the workbook unchanged and runs no system commands.')
  } else if (key==='plan_task') impact=tr('由模型声明本轮任务模式与引用用途。不会更改工作簿或授予额外权限。','Claude chooses the task mode and how to use references. This grants no extra permissions and leaves your workbook unchanged.')
  else if (key==='advanced_batch') {
    const steps=batchPreview(input)
    if (steps.length) scope+=' · '+steps.length+tr(' 项操作',steps.length===1?' step':' steps')
    impact=(input.retry_token ? tr('仅重试上次未完成的步骤。','Retry unfinished steps only. ') : '')+
      (input.restricted_ps ? tr('只解析允许的 Excel COM 操作，不启动系统脚本。','Only approved Excel COM operations will run. No system script will start. ') :
       steps.some(s=>s.validation) ? tr('将设置输入校验，请核对已有值和变更范围。','Check current values and ranges before applying validation. ') : '')+
      tr('本次授权限于下列批次。写入前建立恢复点，失败后停止后续步骤。','Approval covers only this batch. A restore point is created before writing. If a step fails, the batch stops.')
  }
  else if (key==='build_live_dashboard' || key==='polish_dashboard') impact=dashboardImpact(input,key==='build_live_dashboard')
  else if (key==='read_range') impact=tr('读取区域中的数值与公式，发送给 Claude 进行分析。','Send values and formulas in this range to Claude for analysis.')
  else if (key==='get_active_context') impact=tr('读取固定工作簿的上下文和已添加的引用。','Read the pinned workbook context and attached references.')
  else if (key==='vba_project_status') impact=tr('只检查固定工作簿是否包含 VBA 工程，不读取模块源码。','Only check whether the pinned workbook has a VBA project. Module source code stays unread.')
  else if (key==='set_dashboard_filters') {
    const requested=Object.keys(input).filter(k=>/^(B3|E3|H3|K3|N3|P3)$/.test(k))
    scope=[scope,...requested].filter(Boolean).join(' · ')
    impact=tr('按看板的验证规则修改输入格，其余控件保留原值。','Update the listed cells using dashboard validation rules. Other controls stay unchanged. ')+requested.map(k=>k+' → '+String(input[k])).join(tr('，',', '))
  }
  else if (key==='vba_list_modules') impact=tr('读取 VBA 模块源码，可能包含敏感信息。','Read VBA module source code, which may contain sensitive information.')
  else if (key==='vba_run_macro') impact=tr('宏可能修改工作簿、本机文件或外部系统。请核对源码和参数。','Macros may affect your workbook, local files or external systems. Check the code and arguments.')
  else if (key==='vba_upsert_module') impact=tr('添加或替换 VBA 模块代码。请核对完整源码并备份原模块。','Add or replace VBA module code. Review the full source and back up the original module first.')
  else if (key==='sort_range') impact=tr('调整区域中的记录顺序。请确认每一行都包含完整记录。','Reorder records in the range. Check that each row includes the entire record.')
  else if (key==='manage_name') impact=tr('更改工作簿中的名称定义，引用该名称的公式可能受影响。','Changing a defined name may affect formulas that use it.')
  else if (key==='save_workbook_copy') impact=tr('将整个工作簿及其包含的 VBA 保存到指定位置。','Save the entire workbook, including VBA, to the specified location.')
  else if (key==='export_sheet_pdf') impact=tr('将工作表打印区域导出到本机 PDF 文件。','Save the sheet print area to a local PDF.')
  else if (key==='recalculate') impact=tr('重新计算指定范围内的公式，计算结果可能变化。','Recalculate formulas in the specified range. Results may change.')
  else if (key==='write_range') impact=tr('从指定位置写入'+blockSize(input)+(input.is_formula?'公式':'数据')+'，可能覆盖已有内容。',
    'Write '+[blockSize(input),input.is_formula?'formulas':'values'].filter(Boolean).join(' ')+' at the selected location. Existing content may be overwritten.')
  else if (key==='batch_write') impact=tr('在空白区域写入数据或公式。','Write data or formulas to blank ranges. ')+items(input.blocks).map(b=>str(b.start_cell)+tr(' 起 ',' · ')+blockSize(b)).join(sep)
  else if (key==='batch_format' || key==='format_range') {
    const formats = key==='format_range' ? [input] : items(input.formats)
    impact=tr('调整显示样式，保留数值和公式。','Change formatting and keep values and formulas. ')+(formats.some(f=>f.autofit)?tr('自动调整会影响整行或整列。','AutoFit affects entire rows or columns. '):'')+
      (key==='batch_format'?formats.map(f=>str(f.range)).join(sep):'')
  } else if (key==='create_chart') impact=tr('在目标区域创建原生图表'+(series.length?'，系列为「'+series.join('、')+'」':'')+'。',
    'Create a native Excel chart at the destination'+(series.length?' with series “'+series.join(', ')+'”':'')+'.')
  else if (key==='verify_report') impact=tr('回读公式、错误与指定图表的系列，检查输出是否符合要求。','Verify formulas, errors and the series in the selected charts.')
  else if (key==='manage_sheet' && input.action==='delete') impact=tr('工作表及其内容将被删除，其他公式引用可能失效。','Deleting this sheet and its contents may break formulas that refer to it.')
  else if (key==='manage_sheet' && input.action==='create') impact=tr('为当前工作簿增加一张新表。','Add a sheet to this workbook.')
  else if (key==='excel_object') impact=tr('目标属性或方法为「'+(str(input.member)||'未指定')+'」。请核对对象路径与参数。',
    'Check the object path and arguments for property or method “'+(str(input.member)||'unspecified')+'”.')
  else if (input.confirm || key==='edit_range') impact=tr('可能改变已有内容、结构或引用。请核对范围并备份工作簿。','This may change content, structure or references. Check the range and back up the workbook.')
  return {label,scope,impact}
}
// Retain labels in both languages so completed turns can be relabeled without
// retaining cell contents, raw tool input or rebuilding a conversation.
export const displayLabel=(t:Tool)=>tr(t.label,t.labelEn??t.label)
export const displayScope=(t:Tool)=>tr(t.scope,t.scopeEn??t.scope)
type VerifyTarget = {sheet:string; range:string; chartSheet:string; chartName:string; series:string[]; formulas:string[]}
function verifyTarget(input:Json):VerifyTarget|undefined {
  const normalize=(v:unknown)=>str(v).toLowerCase()
  const sheet=normalize(input.sheet),range=normalize(input.range).replaceAll('$','')
  const chartName=normalize(input.chart_name)
  if (!sheet || !range) return
  const chartSheet=chartName ? normalize(input.chart_sheet)||sheet : ''
  const names=(v:unknown)=>Array.isArray(v)?v.map(normalize).filter(Boolean):[]
  return {sheet,range,chartSheet,chartName,series:names(input.expected_series),formulas:names(input.formula_columns)}
}

function resolvesVerification(previous:Tool, later:Tool) {
  const a=previous.verify,b=later.verify
  if (!a || !b || later.state!=='done' || !later.check?.ok || a.sheet!==b.sheet || a.chartSheet!==b.chartSheet) return false
  const lookupFailure=previous.check?.chartLookupOnly ?? chartLookupError.test(previous.error ?? '')
  if (lookupFailure) {
    // A lookup failure never established a chart identity. A corrected name
    // still needs a verified chart and the same source scope.
    if (!a.chartName || !b.chartName || a.range!==b.range || !later.check.chartVerified) return false
  } else {
    const headerFailure=previous.check?.headerOnly ?? verificationHeaderError.test(previous.error ?? '')
    if (a.chartName!==b.chartName || a.range!==b.range && !headerFailure) return false
  }
  const sameSeries=a.series.length===b.series.length && a.series.every((name,i)=>name===b.series[i])
  return (!a.series.length || sameSeries && later.check.chartVerified) && a.formulas.every(col=>b.formulas.includes(col))
}

export function reviewIssues(tools:Tool[]) {
  return tools.filter((tool,i)=>(tool.state==='failed' || tool.state==='unknown') &&
    (tool.kind!=='verify_report' || !tools.slice(i+1).some(later=>resolvesVerification(tool,later))))
}

function putTool(tools:Tool[], block:Json) {
  const id = str(block.id)
  const name = str(block.name)
  if (!id || !name) return tools
  const input = obj(block.input)
  const kind=progressKind(name)
  const verify=kind==='verify_report' ? verifyTarget(input) : undefined
  const [scope,scopeEn] = operationScope(input,true), [label,labelEn] = operationLabel(name,input)
  const old = tools.find(t => t.id === id)
  if (old) return Object.keys(input).length ? tools.map(t => t.id === id ? { ...t,scope,scopeEn,label,labelEn,kind,verify } : t) : tools
  return [...tools, { id, label,labelEn, scope,scopeEn, kind, verify, state:'running' as const }]
}

// Collapse adjacent confirmations of the same operation; failed, incomplete
// and overlapping calls stay visible at their original positions.
export function groupTools(tools:Tool[]) {
  const groups:Tool[][] = []
  for (const tool of tools) {
    const prev = groups.at(-1)
    if (tool.state==='done' && prev?.[0]?.state==='done' && prev[0].label===tool.label) prev.push(tool)
    else groups.push([tool])
  }
  return groups
}
// Keep only the matching diagnostic phrase. CLI text may include credentials,
// paths, account identifiers or prompt contents on the same line.
export function cliConnectionIssue(value:string) {
  const missing=/(未找到本机 Claude Code|Claude Code (?:CLI )?(?:not found|is unavailable)|command not found: claude)/i.exec(value)
  const login=/(Not logged in(?: [·–—-] Please run \/login)?|Please run \/login|\bunauthorized\b|\bauthentication (?:failed|error|required)\b|invalid API key|API Error: 401|登录已失效)/i.exec(value)
  if (missing) return {detail:missing[0], short:tr('未安装','CLI unavailable'),
    message:tr('找不到 Claude Code。请先安装，在终端运行 claude --version 确认安装成功，然后点「重新连接」。',
      'Claude Code could not be found. Install it, run claude --version in a terminal, then choose Reconnect.')}
  if (login) return {detail:login[0],short:tr('需要登录','Sign-in required'),
    message:tr('Claude Code 需要登录。请在终端运行 claude，输入 /login 完成登录，然后点「重新连接」。',
      'Claude Code needs you to sign in. Run claude in a terminal, enter /login, then choose Reconnect.')}
}

export function resultError(packet:Json) {
  return str(packet.result) || (Array.isArray(packet.errors) ? packet.errors.map(str).join('\n') : '')
}

// Apply only to local status/error fields, never to a prompt or an answer.
export function chatNotice(value:string) {
  const verification=verificationNotice(value)
  if (verification) return verification
  const cli=cliConnectionIssue(value)
  if (cli) return cli.message
  switch(value){
    case '对话已中断，请先核对工作簿的实际状态。':return tr(value,'Chat interrupted. Check the workbook before continuing.')
    case 'Claude Code 未完成本次请求。':return tr(value,'Claude Code did not complete this request.')
    case '请在 Windows 桌面应用中使用 Claude Code。':return tr(value,'Use Claude Code in the Windows desktop app.')
    case '固定工作簿连接已暂停。':return tr(value,'The pinned workbook connection is paused.')
  }
  if(/^Claude Code 已退出(?: · -?\d+)?$/.test(value)) return tr(value,value.replace('已退出','exited'))
  const unsent='未发送 · '
  if(value.startsWith(unsent))return tr(unsent,'Not sent · ')+systemText(value.slice(unsent.length))
  const vba='VBA 工程不可访问。未修改信任设置，无法据此判断是否存在宏。'
  if(value.startsWith(vba))return tr(vba,'VBA project access failed. Trust settings are unchanged. Macro presence is unknown. ')+systemText(value.slice(vba.length))
  return systemText(value)
}
export function runStatus(turn:Turn,waiting?:Permission,stopping=false) {
  if (stopping) return tr('正在停止','Stopping')
  if (waiting?.clarify) return tr('等待确认修改范围','Waiting for scope confirmation')
  if (waiting) return waiting.questions.length ? tr('等待你回答','Waiting for your answer') : tr('等待授权','Waiting for approval')
  if (turn.tools.some(t=>t.kind==='plan_task' && t.state==='running')) return tr('正在选择任务模式','Choosing a task mode')
  if (turn.tools.some(t=>t.state==='running')) return tr('正在执行','Running tools')
  return turn.partial ? tr('正在生成回答','Writing a response') : tr('正在思考','Thinking')
}
function finishTools(tools:Tool[]) {
  return tools.map(t => t.state === 'running' ? { ...t, state:'unknown' as const } : t)
}
function append(text:string, more:string) {
  if (!text || more.startsWith(text)) return more || text
  if (!more || text.endsWith(more)) return text
  return text + '\n\n' + more
}
export function parsePermission(packet:Json):Permission | null {
  const request = obj(packet.request)
  if (packet.type !== 'control_request' || request.subtype !== 'can_use_tool' || !str(packet.request_id)) return null
  const tool = str(request.tool_name)
  const input = obj(request.input)
  const questions = tool === 'AskUserQuestion' ? items(input.questions).map(q => ({
    question:str(q.question), multiSelect:q.multiSelect === true,
    options:items(q.options).map(o => ({ label:str(o.label), description:str(o.description) })),
  })).filter(q => q.question) : []
  // Only the host can mark a validated Excel call eligible for reuse.
  const remember = request.sidecarScope==='remember' && tool.startsWith('mcp__excel-live__')
  const clarify=request.sidecarScope==='clarify' && questions.length===1 && !questions[0]!.multiSelect &&
    questions[0]!.options.length===2 && questions[0]!.options.every(o=>!!o.label)
  return { requestId:str(packet.request_id), tool, input, questions, remember, clarify }
}

// Claude sends both incremental deltas and canonical assistant records. Keep
// unfinished text separate so an acknowledged block appears exactly once.
// Thinking, signatures and tool result data are intentionally not rendered.
export function updateTurn(turn:Turn, packet:Json, stopping=false):Turn {
  if (turn.state !== 'running') return turn
  if (packet.type === 'stream_event') {
    const e = obj(packet.event), block = obj(e.content_block), delta = obj(e.delta)
    if (e.type === 'content_block_start') {
      if (block.type === 'tool_use') return { ...turn, tools:putTool(turn.tools,block) }
      if (block.type === 'text') return { ...turn, text:append(turn.text,turn.partial), partial:str(block.text) }
    }
    if (e.type === 'content_block_delta' && delta.type === 'text_delta') {
      return { ...turn, partial:turn.partial + str(delta.text) }
    }
  }
  if (packet.type === 'assistant') {
    const blocks = items(obj(packet.message).content)
    let tools = turn.tools
    for (const block of blocks) if (block.type === 'tool_use') tools = putTool(tools,block)
    const text = blocks.filter(b => b.type === 'text').map(b => str(b.text)).join('\n\n')
    return { ...turn, tools, text:append(turn.text, text || turn.partial), partial:'' }
  }
  if (packet.type === 'user') {
    let tools = turn.tools
    for (const b of items(obj(packet.message).content)) {
      if (b.type !== 'tool_result') continue
      const error = b.is_error ? briefToolError(str(b.content) || str(items(b.content)[0]?.text)) : undefined
      tools = tools.map(t=>{
        if (t.id!==b.tool_use_id) return t
        const plan=t.kind==='plan_task' && !b.is_error ? readPlan(b.content) : undefined
        const batch=t.kind==='advanced_batch'?readBatch(b.content):undefined
        const board=t.kind==='build_live_dashboard' || t.kind==='polish_dashboard'
        const dashboard=board && !b.is_error?readDashboard(b.content,t.kind==='build_live_dashboard'):undefined
        const detail=t.kind==='vba_list_modules' && error?.includes('0x800A03EC')
          ? 'VBA 工程不可访问。未修改信任设置，无法据此判断是否存在宏。'+error : error
        const verify=t.kind==='verify_report'
        const check=verify && !b.is_error ? readVerification(b.content) : undefined
        return {...t,state:b.is_error || batch?.ok===false || dashboard?.ok===false || check?.ok===false ? 'failed' :
          (board && !dashboard || verify && !check)?'unknown':'done',plan,batch,dashboard,check,
          error:batch ? undefined : check?.error || detail}
      })
    }
    return { ...turn,tools }
  }
  if (packet.type === 'result') {
    const failed = !!packet.is_error || !!str(packet.subtype) && packet.subtype !== 'success'
    const detail = resultError(packet)
    const issue=failed && cliConnectionIssue(detail)
    const text = issue ? '' : append(turn.text,turn.partial)
    return {
      ...turn, text:failed || stopping ? text : append(text,detail), partial:'', tools:finishTools(turn.tools),
      state:stopping ? 'stopped' : failed ? 'error' : 'done',
      error:failed && !stopping ? (issue ? issue.detail : detail) || 'Claude Code 未完成本次请求。' : undefined,
    }
  }
  return turn
}
