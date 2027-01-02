import { tr, systemText } from './i18n'
import { roleNames, type TaskMode } from './references'

type Json=Record<string,unknown>
const text=(v:unknown)=>typeof v==='string' ? v : ''
const asObject=(v:unknown):Json=>v && typeof v==='object' ? v as Json : {}
const strings=(v:unknown)=>Array.isArray(v) ? v.map(text).filter(Boolean) : []

export type Plan={
  mode:Exclude<TaskMode,'auto'>
  reason:string
  dependencies:string[]
  roles:string[]
}
type Step={target:string;action:string;status:'succeeded'|'failed'|'unexecuted';detail:string}
export type BatchResult={steps:Step[];token:string;audit:string;ok:boolean}
export type ProgressKind='build_live_dashboard'|'polish_dashboard'|'plan_task'|'advanced_batch'|'vba_list_modules'|'verify_report'
export function progressKind(tool:string):ProgressKind|undefined {
  switch(tool) {
    case 'mcp__excel-live__build_live_dashboard':return 'build_live_dashboard'
    case 'mcp__excel-live__polish_dashboard':return 'polish_dashboard'
    case 'mcp__excel-live__plan_task':return 'plan_task'
    case 'mcp__excel-live__advanced_batch':return 'advanced_batch'
    case 'mcp__excel-live__verify_report':return 'verify_report'
    case 'mcp__excel-live__vba_list_modules':return 'vba_list_modules'
    default:return undefined
  }
}

// Only consume typed MCP results paired with the corresponding excel-live
// call. Never render arbitrary tool results or infer a mode from a question.
function payload(content:unknown):Json {
  const values=Array.isArray(content)?content:[content]
  for (const v of values) {
    const raw=text(v)||text(asObject(v).text)
    if (!raw || raw.length>256_000) continue
    try { return asObject(JSON.parse(raw)) } catch { continue }
  }
  return {}
}
export const verificationHeaderError = /(?:Expected one matching value-column header for (.+?), found (\d+)\.|在数据区域的表头中找到了 (\d+) 个「(.+?)」，需要恰好一个。)/
export const chartLookupError = /^(?:Error: )?Expected one drawing named ([\s\S]+?), found (\d+)\.(?: Check list_charts and assign a unique name\.)?$/

export function briefToolError(value:string) {
  if (value.length<=300) return value
  const chart=chartLookupError.exec(value)
  if (chart) return `Expected one drawing named ${chart[1]!.slice(0,200)}…, found ${chart[2]}.`
  return value.slice(0,300)
}

export function readVerification(content:unknown) {
  const data=payload(content)
  if (typeof data.ok!=='boolean') return
  const errors=strings(data.errors)
  return {ok:data.ok,chartVerified:data.chartVerified===true,error:errors[0] && briefToolError(errors[0]),
    headerOnly:errors.length>0 && errors.every(error=>verificationHeaderError.test(error)),
    chartLookupOnly:errors.length>0 && errors.every(error=>chartLookupError.test(error))}
}

export function verificationNotice(value:string) {
  const chart=chartLookupError.exec(value)
  if (chart) {
    const [,name,count]=chart
    return count==='0' ? tr(`未找到名为「${name}」的图表（找到 0 个）。请核对图表名称。`,
      `No chart named “${name}” was found. Check the chart name.`)
      : tr(`找到 ${count} 个名为「${name}」的绘图对象。请给目标图表使用唯一名称后重试。`,
        `Found ${count} drawing objects named “${name}”. Give the target chart a unique name and try again.`)
  }
  const header=verificationHeaderError.exec(value)
  if (header) {
    const name=header[1] ?? header[4], count=Number(header[2] ?? header[3])
    return count===0 ? tr(`找不到列名「${name}」。请检查所选范围是否包含表头，以及列名是否一致。`,
      `Column “${name}” was not found. Check that the range includes the header row and that the name matches.`)
      : tr(`列名「${name}」出现了 ${count} 次。请使用唯一的列名后重新核对。`,
        `Column “${name}” appears ${count} times. Use a unique column name and verify again.`)
  }
  const message=value.replace(/^Error: /,'')
  const seriesCount=/^Expected (\d+) chart series, found (\d+)\.$/.exec(message)
  if (seriesCount) return tr(`图表应有 ${seriesCount[1]} 个系列，实际有 ${seriesCount[2]} 个。请核对图表系列。`,
    `The chart has ${seriesCount[2]} series. Expected ${seriesCount[1]}. Check which series the chart uses.`)
  const points=/^Series (\d+) has an unexpected point count\. Check filters or hidden rows\.$/.exec(message)
  if (points) return tr(`第 ${points[1]} 个系列的数据点数量不符。请检查筛选或隐藏行。`,message)
  const source=/^Series (\d+) does not match the expected header, categories and source column ([A-Z]+)\.$/.exec(message)
  if (source) return tr(`第 ${source[1]} 个系列的表头、类别或源数据与 ${source[2]} 列的预期不符。请核对图表引用的数据。`,
    `Series ${source[1]} does not use the expected header, categories or values from column ${source[2]}. Check the chart's data references.`)
  const formulas=/^([A-Z]+\d+:[A-Z]+\d+) contains blank or hard-coded cells\. Expected formulas in every row\.$/.exec(message)
  if (formulas) return tr(`${formulas[1]} 中有空白或手动输入的单元格。请检查每一行是否都有公式。`,
    `Some cells in ${formulas[1]} are blank or contain values. Check that every row has a formula.`)
  const broken=/^([A-Z]+\d+) broken formula reference$/.exec(message)
  if (broken) return tr(`${broken[1]} 的公式引用已失效。请检查公式引用的单元格。`,
    `The formula in ${broken[1]} contains a broken reference. Check which cells it refers to.`)
  if (/^Unexpected object returned for .+\.$/.test(message)) return tr('Excel 返回了其他对象。请核对工作表和对象名称后重试。',
    'Excel returned a different object. Check the worksheet and object name and try again.')
  if (/^Expected one A1 cell, received .+\.$/.test(message)) return tr('单元格地址无效。请使用 A1 格式。',
    'The cell address is invalid. Use A1 notation.')
  switch (message) {
    case 'Choose unique series names.':return tr('每个系列需要使用不同的名称。',message)
    case 'Limit report checks to 500 cells.':return tr('每次最多核对 500 个单元格。请缩小核对范围。','Verify up to 500 cells at a time. Select a smaller range.')
    case 'Supply chart_name to verify a chart.':return tr('请指定要核对的图表名称。','Specify the name of the chart to verify.')
    case 'Supply headers and data rows for formula_columns.':return tr('请把表头和至少一行数据包含在公式核对范围内。','Include the header and at least one data row when checking formulas.')
    case 'Use a header, a category column and 1 to 255 series with 1 to 32000 rows.':return tr('图表数据需包含表头、类别列、1 至 255 个系列和 1 至 32000 行数据。',message)
    case 'Not enough value columns in source_range.':return tr('所选数据范围内的数值列不足。请检查范围和要核对的系列。','The source range has too few value columns. Check the range and selected series.')
    case 'Expected a single A1 rectangle.':return tr('请使用一个连续的 A1 区域，如 A1:E13。','Use a single contiguous A1 range, such as A1:E13.')
    case 'Expected top-left:bottom-right.':return tr('请按左上角到右下角的顺序填写区域地址。','Enter the range from the top-left cell to the bottom-right cell.')
    case "Range exceeds Excel limits. (Parameter 'Cell')":return tr('核对范围超出了 Excel 的行列限制。请检查区域地址。','The range exceeds Excel’s row or column limits. Check the range address.')
    case 'Excel returned fewer cells than expected.':return tr('Excel 返回的单元格比预期少。请检查核对范围后重试。','Excel returned fewer cells than expected. Check the range and try again.')
    case 'Excel calculation is pending. Recheck after calculation finishes.':return tr('Excel 还在计算。请等计算完成后重新核对。',message)
  }
}
export function readPlan(content:unknown):Plan|undefined {
  const result=payload(content)
  const {mode,reason,dependencies,roles}=result.status==='needs_scope' ? asObject(result.plan) : result
  if ((mode!=='standard' && mode!=='advanced') || !text(reason).trim()) return
  const keys=strings(roles).slice(0,32)
  return {mode,reason:text(reason).slice(0,500),dependencies:strings(dependencies).slice(0,64),
    get roles(){return keys.map(v=>Object.hasOwn(roleNames,v)?roleNames[v as keyof typeof roleNames]:tr('未指定','Unassigned'))}}
}

type Pair=[string,string]
const actions:Record<string,Pair>={
  list:['下拉选项','Dropdown list'],ratio:['比例验证','Ratio validation'],row_height:['行高','Row height'],
  column_width:['列宽','Column width'],one_page:['单页打印','Fit to one page'],series_axis:['图表系列轴组','Series axis'],
  number_format:['数字格式','Number format'],fill:['填充颜色','Fill color'],
}
function actionLabel(value:unknown) {
  const op=text(value)
  return Object.hasOwn(actions,op) ? tr(...actions[op]!) : tr('未识别的操作','Unknown operation')
}
export function readBatch(content:unknown):BatchResult|undefined {
  const {steps,ok,retry_token,audit_path}=payload(content)
  if (typeof ok!=='boolean' || !Array.isArray(steps) || !steps.length || steps.length>256) return
  const list:Step[]=[]
  for (const value of steps) {
    const {target,status,detail,action}=asObject(value)
    if (!text(target) || (status!=='succeeded' && status!=='failed' && status!=='unexecuted')) return
    const key=text(action)
    list.push({target:text(target),get action(){return actionLabel(key)},status,detail:text(detail).slice(0,700)})
  }
  const token=!ok && /^[\da-f]{32}$/i.test(text(retry_token)) ? text(retry_token) : ''
  return {steps:list,token,audit:text(audit_path),ok}
}

function value(v:unknown) {
  return typeof v==='string' || typeof v==='number' ? String(v) : ''
}
export function batchPreview(input:Json) {
  if (!Array.isArray(input.steps)) return []
  return input.steps.map(item=>{
    const s=asObject(item)
    const place=text(s.range) || text(s.chart) || tr('待核实','To verify')
    const label=actionLabel(s.action)
    let effect=''
    switch(s.action) {
      case 'ratio':
      case 'list': {
        const choices=s.action==='ratio' ? tr('允许 0 至 1','Allow 0 to 1') : strings(s.items).join(tr('、',', '))
        const change=s.expected!==undefined ? tr('当前值须为「'+value(s.expected)+'」 → 写入「'+value(s.value)+'」',
          'Only if the current value is “'+value(s.expected)+'” → write “'+value(s.value)+'”') :
          s.value!==undefined ? tr('仅空白时填入「'+value(s.value)+'」','Fill blank cells only with “'+value(s.value)+'”') : tr('保留已有合法值','Keep valid values')
        effect=choices+tr('。','. ')+change
        break
      }
      case 'series_axis': {
        const axis=s.axis==='primary'?tr('主轴','primary axis'):s.axis==='secondary'?tr('次轴','secondary axis'):tr('未知轴组','unknown axis')
        effect=tr('系列「'+text(s.series)+'」设为'+axis,'Assign “'+text(s.series)+'” to the '+axis)
        break
      }
      case 'one_page':effect=tr('设置打印区域并缩放至一页','Set the print area and fit it to one page');break
      case 'row_height':effect=tr('整行设为 '+value(s.value)+' 磅','Set row height to '+value(s.value)+' pt');break
      case 'column_width':effect=tr('整列设为 '+value(s.value),'Set column width to '+value(s.value));break
      case 'fill':
      case 'number_format':effect=value(s.value);break
      default:effect=tr('请核对原始参数','Review the original arguments')
    }
    return {place,label,effect,validation:s.action==='list'||s.action==='ratio'}
  })
}
export function dashboardImpact(input:Json,build:boolean) {
  const refs=strings(input.style_refs)
  const sep=tr('、',', ')
  const samples=refs.map(n=>'#'+n).join(sep)
  const styles=refs.length?tr(' 仅读取样式参考 '+samples+'。',' Style references '+samples+' are read-only.'):''
  // The actual default worksheet name belongs to the Excel data contract.
  const calc=text(input.calc_sheet)||'联动计算'
  if(build) return tr('读取「'+text(input.source_sheet)+'」A:L，新建「'+text(input.sheet)+'」A1:P35 和「'+calc+'」A1:I28。两张表必须均不存在。创建 DashPayRefund、DashTrend 与以下六个控件，统一样式并设置单页打印。',
    'Read “'+text(input.source_sheet)+'” A:L. Create “'+text(input.sheet)+'” A1:P35 and “'+calc+'” A1:I28. Both sheets must be new. Add DashPayRefund, DashTrend and the six controls below. Apply consistent formatting and set up one-page printing.')+styles
  const zones=[['title',tr('标题','Title')],['metrics',tr('指标','Metrics')],['details',tr('明细','Details')],['alerts',tr('预警','Alerts')],['amounts',tr('金额','Amounts')]]
    .flatMap(([key,label])=>text(input[key!]) ? [label+' '+text(input[key!])] : [])
  return (zones.length?zones.join(sep)+tr('。','. '):'')+tr('调整样式和单页打印，金额按整数显示，保留计算精度。检查布局、图表和引用。','Update styles and fit printing to one page. Display whole amounts without rounding underlying values. Verify layout, charts and references.')+styles
}

// Dashboard data is shown only when it arrived as the paired result of an
// excel-live tool. Do not expose the rest of the MCP response (e.g. cells).
export type DashboardResult={
  ok:boolean
  sheet:string
  workbook:string
  checks:string[]
  warnings:string[]
}
export function readDashboard(content:unknown,build:boolean):DashboardResult|undefined {
  const data=payload(content)
  if(typeof data.ok!=='boolean' || !text(data.sheet)) return
  // Keep app-authored messages separate from worksheet content. The getters
  // allow a locale switch after a turn has ended without storing raw cells.
  const notes=strings(data.warnings).map(v=>v.slice(0,500))
  const warnings:Pair[]=[], checks:Pair[]=[]
  const seen=(word:string)=>notes.some(w=>w.includes(word))||warnings.some(([zh])=>zh.includes(word))
  const print=asObject(data.printSetup)
  if (print.verified===true && (print.orientation===2 || print.orientation===1) && print.zoom===false && print.fitToPagesWide===1 && print.fitToPagesTall===1)
    checks.push(['打印 · '+(print.orientation===2?'横向':'纵向')+'，宽 1 页 × 高 1 页'+(print.centerHorizontally===true?'，水平居中':''),
      'Print · '+(print.orientation===2?'Landscape':'Portrait')+', 1 page wide × 1 page tall'+(print.centerHorizontally===true?', centered horizontally':'')])
  else if (print.verified===false || data.status==='complete') warnings.push(['单页打印设置未通过核对。','Check the one-page print settings.'])
  const contrast=asObject(data.contrast)
  if(contrast.verified===true && Array.isArray(contrast.samples)) checks.push(['配色 · '+contrast.samples.length+' 组对比度已核对','Color contrast · '+contrast.samples.length+' pairs verified'])
  if(contrast.verified===false && !seen('对比度')) warnings.push(['部分配色对比度未通过核对。','Some colors failed contrast checks.'])
  const view=asObject(data.view)
  if(typeof view.zoom==='number') checks.push(['工作表缩放 · '+view.zoom+'%'+(view.fitsWidth===true?'，横向可见':''),'Sheet zoom · '+view.zoom+'%'+(view.fitsWidth===true?', full width visible':'')])
  if(view.fitsWidth===false && !seen('宽度')) warnings.push(['当前窗口宽度有限，部分控件可能需要水平滚动。','Scroll horizontally to reach controls outside the current window.'])
  if (build) {
    const controls=Array.isArray(data.controls) ? data.controls.length : 0
    const charts=Array.isArray(data.charts) ? data.charts.length : 0
    if (controls===6 && charts===2) checks.unshift(['控件 6 个 · 原生图表 2 张','6 controls · 2 native charts'])
    else warnings.push(['未确认全部六个控件和两张图表。','Could not verify all six controls and both charts.'])
    if(data.sourceUnchanged!==true) warnings.push(['源数据尚未通过核对。','Source data still needs verification.'])
    const amounts=asObject(data.amountFormats)
    if (amounts.A6==='#,##0' && amounts.E6==='#,##0') checks.push(['概览金额按整数显示，保留计算精度','Overview amounts display as integers with full precision retained.'])
    else warnings.push(['请检查 A6、E6 的金额显示和页脚说明。','Check the amounts in A6 and E6 and the footer note.'])
    const formulas=asObject(data.checkedFormulas)
    if (formulas.board===72 && formulas.helper===131 && data.valuesAndFormulasPreserved===true)
      checks.push(['看板和计算表共 203 个公式，美化前后一致','All 203 formulas on the dashboard and calculation sheets match after formatting.'])
    else warnings.push(['公式数量或美化前后的数值仍需核对。','Verify the formula count and compare values before and after formatting.'])
    if(contrast.verified!==true || !Array.isArray(contrast.samples) || !contrast.samples.length) {
      if(!seen('对比度')) warnings.push(['尚未完成配色对比度核验。','Color contrast checks are incomplete.'])
    }
    const balances=asObject(data.balances)
    if(['N26','N27','N28','N29'].every(k=>balances[k]===0)) checks.push(['四项核对差额均为 0','All four differences are zero.'])
    else if (!seen('差额')) warnings.push(['请核对 N26:N29 的差额。','Check the differences in N26:N29.'])
  }
  if(data.valuesAndFormulasPreserved===false) warnings.push(['请检查美化前后的值和公式。','Compare values and formulas before and after formatting.'])
  if (data.status!=='complete' && !notes.length && !warnings.length) warnings.push(['未收到完整验收结果。','Verification results are incomplete.'])
  return {sheet:text(data.sheet),workbook:text(data.workbook),ok:data.ok,
    get checks(){return checks.map(pair=>tr(...pair))},
    get warnings(){return [...new Set([...notes.map(systemText),...warnings.map(pair=>tr(...pair))])]}}
}
