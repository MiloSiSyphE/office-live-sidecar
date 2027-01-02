import { tr } from '../i18n'
import { useEffect, useRef, useState, type ReactNode } from 'react'
import { ChevronRight, X } from 'lucide-react'
import type { ExcelPreferences } from '../preferences'
import { batchPreview } from '../task-progress'
import { describePermission, type Permission } from '../chat'
import type { ApprovalScope } from '../permission-policy'
import { excelTasks, objectTasks, formatTasks, type Preset } from '../object-tasks'
import { citation, type ExcelSelection } from '../selection'

export type Panel = '数据透视表' | '图表' | 'VBA 宏' | 'Excel 操作' | '格式'

function panelTitle(panel: Panel) {
  return tr(panel,{'数据透视表':'PivotTables','图表':'Charts','格式':'Format','Excel 操作':'Excel actions','VBA 宏':'VBA macros'}[panel])
}
function actionMode(mode:Preset[1]) {
  return tr(mode,{'只读':'Read','写入':'Write','运行':'Run'}[mode])
}
function chart(kind:string,english:string): Preset {
  const check = kind==='饼图' || kind==='圆环图' ? '仅使用一列分类和一个非负数值系列，核对各项能否相加。' :
    kind.startsWith('堆积') ? '确认各系列单位一致且可以相加，避免堆叠总计。' : ''
  const validate=kind==='饼图'||kind==='圆环图'?'Use one category column and one nonnegative series. Check that items can be added. ':
    kind.startsWith('堆积')?'Verify that the series share a unit and can be added. Exclude totals from the stack. ':''
  return [tr(kind,english), '写入', tr('请读取已添加的引用并核对表头、分类轴、数值和单位。若没有指定数据范围，请先问我。'+check+'按我的 Excel 操作偏好选择空白区域，用 create_chart 一次创建原生 Excel ' + kind + '，同时设置标题、图例和样式。用 series_names 明确选择我指定的表头，单指标只传一个系列，勿带入其他数值列。最后用 verify_report 的 expected_series 核对实际系列、点数和数据来源。字段或范围不明确时先问我。',
    'Read the attached references and verify headers, categories, values and units. Ask if the source range is missing. '+validate+
    'Follow my Excel preferences, choose a blank area and use create_chart once to create a native Excel '+english+' with title, legend and style. Use series_names to select only the requested headers. For one metric include just one series. Check series, point counts and sources with expected_series in verify_report. Ask first if the fields or range are unclear.')]
}
function presets():Record<Exclude<Panel,'格式'>, Preset[]> {
  const pivotChart:Preset = [tr('原生透视图','Native PivotChart'),'写入',tr('请先查找工作簿中的数据透视表，若有多个请让我选择。按我的 Excel 操作偏好确认位置后，以该透视表为源创建原生 PivotChart，并核实 PivotLayout 关联的源透视表。若不支持，请说明原因，不要用普通图表代替。',
        'Find PivotTables and let me choose one if there are several. Confirm where to place the chart based on my Excel preferences. Create a native PivotChart from that table and verify its PivotLayout link. If unsupported, explain why and do not substitute a regular chart.')]
  return {
    'Excel 操作':excelTasks(),
    '数据透视表': [
      [tr('检查明细与字段','Check data and fields'),'只读',tr('请检查选中的表头、空白、重复项和数值类型，推荐合适的行字段、列字段、值字段和汇总方式。只读，不要修改工作簿。',
        'Inspect selected headers, blanks, duplicates and numeric types. Recommend row, column and value fields and an aggregation method. Leave the workbook unchanged.')],
      [tr('新建数据透视表','Create a PivotTable'),'写入',tr('请根据我添加的引用创建原生 Excel 数据透视表。缺少数据范围时请先问我。按我的 Excel 操作偏好选择空白位置，核对行、列、值字段和汇总方式，字段或位置不明确时先问我，最后核对总计。',
        'Create a native Excel PivotTable from my references. Ask for the source range if missing. Select a blank location using my preferences. Verify rows, columns, values and aggregation. Ask if fields or placement are unclear, then check totals.')],
      pivotChart,
    ],
    '图表': [
      [tr('查看已有图表','List existing charts'),'只读',tr('请列出当前工作簿中已有的图表，按工作表说明每张图表的名称、类型和数据来源。只读，不要修改。',
        'List charts by worksheet with names, types and data sources. Leave the workbook unchanged.')],
      chart('折线图','Line chart'),chart('带标记折线图','Line chart with markers'),chart('簇状柱形图','Clustered column chart'),chart('堆积柱形图','Stacked column chart'),
      chart('条形图','Bar chart'),chart('堆积条形图','Stacked bar chart'),chart('面积图','Area chart'),chart('饼图','Pie chart'),chart('圆环图','Doughnut chart'),pivotChart,
    ],
    'VBA 宏': [
      [tr('检查权限并列出模块','Check access and list modules'),'只读',tr('先用 vba_project_status 只读检查固定工作簿的 VBA 工程。no_project 时直接说明没有宏工程并结束，不要读取源码。有工程时再请求读取，列出所有模块的名称、类型和主要过程。若不可访问，请告诉我具体原因，不要修改信任设置、代码或运行宏。',
        'Use vba_project_status to check the pinned workbook. If it returns no_project, tell me and stop without reading source code. Otherwise request read access, then list module names, types and main procedures. Explain access failures. Do not change trust settings, edit code or run macros.')],
      [tr('查看模块源码','View module code'),'只读',tr('请列出当前工作簿中的 VBA 模块，让我选择要查看的模块。展示所选模块的完整源码，解释触发条件、影响范围和风险。仅查看，不修改或运行。',
        'List VBA modules and let me choose one. Show its full source code. Explain triggers, impact and risks without changing or running it.')],
      [tr('创建标准模块','Create a standard module'),'写入',tr('请先了解我要实现的功能，在确认模块名和代码后，备份当前工作表并新建一个独立的 VBA 标准模块。不要覆盖已有模块，也不要运行宏。',
        'Ask what I need first. After I confirm the module name and code, back up the current sheet and add a separate VBA standard module. Never overwrite modules or run macros.')],
      [tr('更新已有模块','Update a module'),'写入',tr('请先列出 VBA 模块让我指定目标和改动要求。先备份原始模块源码、工作表并展示差异，等我明确确认后再更新指定模块。不要运行宏。',
        'List VBA modules and ask for the target and requested changes. Back up the original source and worksheet, show the differences and wait for my explicit confirmation before updating the chosen module. Do not run macros.')],
      [tr('运行指定宏','Run a macro'),'运行',tr('请先列出当前工作簿中可运行的宏，让我指定宏名和参数。核对源码，说明可能的工作簿、文件或外部影响。等我明确确认“运行它”后再运行所选宏一次，不要写入或修改源码。',
        'List available macros and ask me to select the name and arguments. Review the source and explain possible effects on the workbook, files and external systems. Run the chosen macro only once and only after I explicitly say “Run it”. Do not write or change source code.')],
    ],
  }
}

export function Sheet({title,close,children,action,busy=false}:{title:string;action?:ReactNode;close:()=>void;children:ReactNode;busy?:boolean}) {
  const dialog = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const node = dialog.current!
    node.showModal()
    return () => node.close()
  },[])
  return (
    <dialog className="chat-dialog" ref={dialog} aria-label={title} onCancel={e=>{
      e.preventDefault()
      if (!busy) close()
    }} onClick={e=>{
      if (!busy && e.target === e.currentTarget) close()
    }}>
      <div className="dialog-body">
        <div className="dialog-head">
          <h2>{title}</h2>{action}
          <button type="button" className="tool" aria-label={tr('关闭','Close')} disabled={busy} onClick={close}><X size={16}/></button>
        </div>
        {children}
      </div>
    </dialog>
  )
}

export function Tasks({name,close,choose,context,preferences,openVba}:{preferences?:ExcelPreferences;name:Panel;close:()=>void;choose:(text:string,context?:ExcelSelection)=>void;context:ExcelSelection|null;openVba:()=>void}) {
  const formatting = name==='格式'
  const options = formatting ? (preferences ? formatTasks(context,preferences) : []) : presets()[name]
  const chart = context?.object && ['chart','chartSheet','pivotChart'].includes(context.object.kind)
  const target = (name==='Excel 操作' && context?.object) || (name==='图表' && chart) ? context : null
  const entries = target?.object ? objectTasks(target.object) : []
  return (
    <Sheet title={panelTitle(name)} close={close}>
      <p>{tr('选择任务后可编辑提问，点击发送才会提交。','Choose a task to edit its prompt. Nothing is sent until you press Send.')}</p>
      {formatting && (!preferences ? <p className="vba-note">{tr('操作偏好尚未就绪，请先点击顶部齿轮检查。','Preferences are unavailable. Open Settings to check them.')}</p> : options.length ?
        <h3 className="task-target">{tr('固定并引用 ','Pin and reference ')}{citation(context)}</h3> :
        <p className="vba-note">{tr('请先在 Excel 中选中一个单元格区域或图表，再打开「格式」。若已固定其他对象，请先移除固定引用。','Select a range or chart in Excel and reopen Format. Remove other pinned references first.')}</p>)}
      {target && <>
        <h3 className="task-target">{tr('固定并引用 ','Pin and reference ')}{citation(target)}</h3>
        <div className="tasks">
          {entries.map(([label,mode,prompt]) => (
            <button key={label} type="button" title={prompt} onClick={() => choose(prompt,target)}>
              <span data-mode={mode}>{actionMode(mode)}</span>{label}<ChevronRight size={14}/>
            </button>
          ))}
        </div>
        <h3 className="task-target">{name==='图表' ? tr('查看与创建图表','View and create charts') : tr('工作簿与工作表','Workbook and sheets')}</h3>
      </>}
      <div className="tasks">
        {options.map(([label,mode,prompt]) => (
          <button key={label} type="button" title={prompt} onClick={() => choose(prompt,formatting ? context ?? undefined : undefined)}>
            <span data-mode={mode}>{actionMode(mode)}</span>{label}<ChevronRight size={14}/>
          </button>
        ))}
      </div>
      {name === 'Excel 操作' && <button className="vba-action" type="button" onClick={openVba}>{tr('VBA 宏','VBA macros')}<ChevronRight size={14}/></button>}
      {name === 'VBA 宏' && <p className="vba-note">{tr('模块检查可能向 Claude 发送源码。写入或运行前，请先备份工作簿并确认宏的来源。','Inspecting modules may send source code to Claude. Back up the workbook and verify the source of any macro before writing or running it.')}</p>}
    </Sheet>
  )
}

interface ApprovalProps {
  permission:Permission
  targets?:string
  reply:(allow:boolean,answers?:Record<string,string>,scope?:ApprovalScope)=>Promise<void>
  stop:()=>void
}
// Display only. The host validates the original Chinese question and labels
// byte for byte, including worksheet names. Model-authored questions are kept.
function scopeLabel(value:string) {
  if(value==='取消本轮')return tr(value,'Cancel this turn')
  const count=/^追加 (\d+) 处并继续$/.exec(value)
  if(count)return tr(value,'Add '+count[1]+' targets and continue')
  const target=/^追加 (.+) 并继续$/.exec(value)
  return target?tr(value,'Add '+target[1]+' and continue'):value
}
export function Approval({permission,reply,stop,targets}:ApprovalProps) {
  const {tool,input,questions,remember} = permission
  const {label,scope,impact} = describePermission(permission)
  const batch=tool==='mcp__excel-live__advanced_batch'
  const dashboard=tool==='mcp__excel-live__build_live_dashboard'
  const singleApproval=batch || dashboard || tool==='mcp__excel-live__polish_dashboard'
  const steps=batch ? batchPreview(input) : []
  const [selected,setSelected] = useState<Record<number,string[]>>({})
  const [custom,setCustom] = useState<Record<number,string>>({})
  const [sending,setSending] = useState(false)
  const answers = Object.fromEntries(questions.map((q,i) => [
    q.question, custom[i]?.trim() || selected[i]?.join(', ') || '',
  ]))
  async function decide(allow:boolean,duration:ApprovalScope='once') {
    setSending(true)
    try { await reply(allow, allow && questions.length ? answers : undefined,duration) }
    finally { setSending(false) }
  }
  const clarify=permission.clarify && questions[0]
  if (clarify) return (
    <section className="approval clarification" aria-label={tr('确认修改范围','Confirm edit scope')}>
      <div className="approval-body">
        <strong>{tr('确认本轮修改范围','Confirm edits for this turn')}</strong>
        <p>{tr('写入已暂停。确认后，追加的目标只在本轮生效。','Writes are paused. Confirm to include the added targets in this turn.')}</p>
        {targets && <p className="scope-targets">{tr('已指定的目标\u3000','Current targets · ')}{targets}</p>}
        <p className="scope-question">{tr(clarify.question,clarify.question.replace(/^确认追加修改范围/,'Include these targets? '))}</p>
        {clarify.options.map((option,i)=><button type="button" key={i} className="scope-option"
          disabled={sending} aria-label={scopeLabel(option.label)} onClick={async()=>{
            setSending(true)
            try {await reply(true,{[clarify.question]:option.label})}
            finally {setSending(false)}
          }}>
          <b>{scopeLabel(option.label)}</b>
          {option.description && <small>{option.description}</small>}
        </button>)}
      </div>
      <div className="approval-actions"><button type="button" onClick={stop}>{tr('停止','Stop')}</button></div>
    </section>
  )
  return (
    <section className="approval" aria-label={tr('待确认操作','Pending action')}>
      <div className="approval-body">
        <strong>{questions.length ? tr('请确认以下信息','Confirm these details') : tr('允许'+label+'？','Allow this action? · '+label)}</strong>
        {questions.length ? questions.map((q,i) => (
          <fieldset key={i}>
            <legend>{q.question}</legend>
            {q.options.map(o => (
              <label key={o.label}>
                <input type={q.multiSelect ? 'checkbox' : 'radio'} name={'question-'+i}
                  checked={selected[i]?.includes(o.label) ?? false} onChange={e => {
                    const old = selected[i] || []
                    const values = !q.multiSelect ? [o.label] : e.target.checked
                      ? [...old,o.label] : old.filter(x => x !== o.label)
                    setSelected({...selected,[i]:values})
                    setCustom({...custom,[i]:''})
                  }}/>
                <span>{o.label}<small>{o.description}</small></span>
              </label>
            ))}
            <input type="text" placeholder={tr('或填写自己的回答','Or type your own answer')} value={custom[i] || ''}
              aria-label={q.question} onChange={e => {
                setCustom({...custom,[i]:e.target.value})
                setSelected({...selected,[i]:[]})
              }}/>
          </fieldset>
        )) : (
          <>
            {scope && <div className="approval-scope">{scope}</div>}
            <p>{impact}</p>
            {dashboard && <ol className="batch-review" aria-label={tr('看板控件','Dashboard controls')}>
              {[tr('B3 站点 · 全站','B3 Site · All sites'),tr('E3 品类 · 全部','E3 Category · All'),tr('H3 观察周 · W09','H3 Reporting week · W09'),tr('K3 基期周 · W08','K3 Comparison week · W08'),tr('N3 主指标 · 净成交额','N3 Metric · Net sales'),tr('P3 预警比例 · 10%','P3 Alert threshold · 10%')].map(item=><li key={item}>{item}</li>)}
            </ol>}
            {batch && typeof input.restricted_ps==='string' && <pre>{input.restricted_ps}</pre>}
            {!!steps.length && <ol className="batch-review" aria-label={tr('本批变更清单','Changes in this batch')}>
              {steps.map((s,i)=><li key={i}><b>{i+1} · {s.place}</b> {s.label}<small>{s.effect}</small></li>)}
            </ol>}
            {(tool==='Bash' || tool==='PowerShell') && typeof input.command==='string' && <pre>{input.command}</pre>}
            <details className="approval-raw">
              <summary>{tr('查看工具名与原始参数','Show tool and original arguments')}</summary>
              <div className="tool-name">{tool}</div>
              <pre>{JSON.stringify(input,null,2)}</pre>
            </details>
            {remember && !singleApproval ? <>
              <p>{tr('仅记住同类安全操作，可在「权限」撤销。','Only similar safe actions will be remembered. Revoke access in Permissions.')}</p>
              <div className="approval-remember">
                <button type="button" disabled={sending} onClick={()=>void decide(true,'session')}>{tr('本次会话允许','Allow this session')}</button>
                <button type="button" disabled={sending} onClick={()=>void decide(true,'always')}>{tr('始终允许此类操作','Always allow this action')}</button>
              </div>
            </> : <p>{tr('此操作仅可单次授权。','This action requires one-time approval.')}</p>}
          </>
        )}
      </div>
      <div className="approval-actions">
        <button type="button" onClick={stop}>{tr('停止','Stop')}</button>
        <button type="button" disabled={sending} onClick={() => void decide(false)}>{tr('拒绝','Deny')}</button>
        <button type="button" className="primary" disabled={sending || Object.values(answers).some(x=>!x)}
          onClick={() => void decide(true)}>{questions.length ? tr('提交回答','Submit answers') : singleApproval ? tr('批准本批次','Approve batch') : tr('允许一次','Allow once')}</button>
      </div>
    </section>
  )
}
