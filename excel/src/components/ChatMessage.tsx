import { tr, systemText, useLocale } from '../i18n'
import { memo, useRef, type ReactNode } from 'react'
import { Check, ChevronDown, Copy, LoaderCircle, Quote, Workflow, X } from 'lucide-react'
import Markdown from 'react-markdown'
import gfm from 'remark-gfm'
import { excelBusy } from '../selection'
import type { BatchResult } from '../task-progress'
import { chatNotice, cliConnectionIssue, reviewIssues, displayLabel, displayScope, groupTools, runStatus, type Permission, type Tool, type Turn } from '../chat'

interface Props { retry?:(token:string)=>void; turn:Turn; waiting?:Permission; stopping:boolean; quote:(text:string)=>void; copy:(text:string)=>void }

function CodeBlock({children,copy}:{children:ReactNode;copy:Props['copy']}) {
  const node = useRef<HTMLPreElement>(null)
  return (
    <div className="snippet">
      <button onClick={()=>copy(node.current?.textContent || '')} aria-label={tr('复制代码','Copy code')} title={tr('复制代码','Copy code')}><Copy size={14}/></button>
      <pre ref={node}>{children}</pre>
    </div>
  )
}
function ToolRow({tool:t,paused}:{tool:Tool;paused:boolean}) {
  return <div data-state={t.state}>
    {t.state==='running' && !paused ? <LoaderCircle size={13} className="animate-spin"/> :
      t.state==='done' ? <Check size={13}/> : t.state==='failed' ? <X size={13}/> : '·'}
    <span>{displayLabel(t)} {displayScope(t)}{t.state==='unknown' && tr('（结果未确认）',' (unverified)')}{t.error && <small>{chatNotice(t.error)}</small>}</span>
  </div>
}

function batchDetail(value:string) {
  switch (value) {
    case '上次已完成，未再次执行。':return tr(value,'Already completed. Not run again.')
    case '前一步失败，本步尚未开始。':return tr(value,'A previous step failed. This step has not started.')
    case '已核对 0% 至 100% 的输入范围和当前比例。':return tr(value,'Verified the 0% to 100% input range and current value.')
  }
  const axis=/^(.+) 已核对 (\d+) 个点、(次轴|主轴)及引用，其他系列绑定未变。$/.exec(value)
  if (axis) return tr(value,axis[1]+' · Verified '+axis[2]+' points, the '+(axis[3]==='次轴'?'secondary':'primary')+' axis and references. Other series are unchanged.')
  const warning='。本步可能部分生效，请回读后再重试或回退。'
  if (value.endsWith(warning))return systemText(value.slice(0,-warning.length))+tr(warning,'. This step may have partially succeeded. Verify changes before retrying or rewinding.')
  const english=value
    .replace(/^已核对 (\d+) 项下拉、输入值和验证规则。$/,'Verified $1 dropdown options, the current value and validation rules.')
    .replace(/^已核对打印区域 (.+)，1 页宽 × 1 页高。$/,'Verified print area $1, 1 page wide × 1 page tall.')
    .replace(/^整行高度 (.+) 磅。$/,'Row height · $1 pt')
    .replace(/^整列宽度 (.+) 字符。$/,'Column width · $1 characters')
    .replace(/^填充颜色 (.+)。$/,'Fill color · $1')
    .replace(/^显示格式 (.+)。$/,'Display format · $1')
  return english===value ? systemText(value) : tr(value,english)
}

function BatchReceipt({batch,retry}:{batch:BatchResult;retry?:Props['retry']}) {
  const counts={succeeded:0,failed:0,unexecuted:0}
  for (const step of batch.steps) counts[step.status]++
  const labels={succeeded:tr('完成','Done'),failed:tr('失败','Failed'),unexecuted:tr('未执行','Skipped')}
  return <details className="batch-receipt" data-failed={!batch.ok} open={!batch.ok}>
    <summary>{tr('批次','Batch')} · {labels.succeeded} {counts.succeeded} · {labels.failed} {counts.failed} · {labels.unexecuted} {counts.unexecuted}</summary>
    <ol className="batch-review">
      {batch.steps.map((step,i)=><li key={i} data-step={step.status}>
        <b>{i+1} · {step.target}</b> {step.action} · {labels[step.status]}
        <small>{batchDetail(step.detail)}</small>
      </li>)}
    </ol>
    {!!batch.audit && <details><summary>{tr('本机批次记录','Local batch log')}</summary>{batch.audit}</details>}
    {!batch.ok && !!batch.token && retry && <button onClick={()=>retry(batch.token)}
      title={tr('生成重试草稿，发送并批准后继续','Draft a retry request, then send and approve it')}>{tr('重试未完成项','Retry unfinished steps')}</button>}
  </details>
}

function TurnReview({turn}:{turn:Turn}) {
  const boards=turn.tools.flatMap(t=>t.dashboard?[t.dashboard]:[])
  const issues=reviewIssues(turn.tools)
  const notes=boards.flatMap(d=>d.warnings.map(w=>d.sheet+' · '+w))
  if (!boards.length && !issues.length) return null
  const blocked=issues.some(t=>excelBusy(t.error))
  return <div className="turn-review">
    {boards.map((board,i)=><details key={i} className="board-checks">
      <summary>{board.sheet} · {tr('查看验收结果','Verification results')}</summary>
      {board.checks.map(line=><p key={line}>{line}</p>)}
    </details>)}
    {(!!issues.length || !!notes.length) && <section className="turn-attention" aria-label={tr('待核对项','Items to review')}>
      <strong>{turn.state==='done'?tr('本轮已结束，仍有待核对项','Turn finished with items to review'):tr('请核对未完成的操作','Review unfinished operations')}</strong>
      {blocked && <p>{tr('Excel 忙碌时有操作未完成。退出编辑后请先核对已写入的内容，再重试未完成项。','Excel was busy. Exit edit mode and check what changed before retrying unfinished steps.')}</p>}
      <ul>
        {notes.map((line,i)=><li key={i}>{line}</li>)}
        {issues.map(t=><li key={t.id}>
          {displayLabel(t)} {displayScope(t)} · {t.state==='unknown'?tr('结果未确认','Unverified result'):t.batch?tr('部分步骤未完成，详见批次记录','Some steps did not finish. See the batch log.'):tr('调用失败','Tool failed')}
          {!!t.error && <small>{chatNotice(t.error)}</small>}
        </li>)}
      </ul>
    </section>}
  </div>
}

function TaskReport({turn}:{turn:Turn}) {
  const plans=turn.tools.flatMap(t=>t.plan ? [t.plan]:[])
  const plan=plans.at(-1)
  const pending=turn.tools.some(t=>t.kind==='plan_task' && t.state==='running')
  if (!plan) {
    if (pending) return <div className="plan-result">{tr('正在核实执行模式…','Checking task mode…')}</div>
    if (turn.requested==='auto') return null
    return <div className="plan-result">{turn.requested==='advanced'?tr('已指定高级模式','Advanced mode requested'):tr('已指定标准模式','Standard mode requested')} · {tr('尚未确认执行','Awaiting confirmation')}</div>
  }
  const upgraded=plan.mode==='advanced' && plans.some(p=>p.mode==='standard')
  return <div className="plan-result" data-mode={plan.mode}>
    <b>{upgraded?tr('已升级为','Upgraded to '):''}{plan.mode==='advanced'?tr('高级模式','Advanced mode'):tr('标准模式','Standard mode')}</b>
    {plan.reason}
    {(!!plan.dependencies.length || !!plan.roles.length) && <details>
      <summary>{tr('引用用途与依赖','Reference roles and dependencies')}</summary>
      {!!plan.roles.length && <p>{plan.roles.map((r,i)=>(i+1)+' · '+r).join('　')}</p>}
      <ol>{plan.dependencies.map((step,i)=><li key={i}>{step}</li>)}</ol>
    </details>}
  </div>
}

export const ChatMessage = memo(function ChatMessage({turn,quote,copy,waiting,stopping,retry}:Props) {
  useLocale()
  const answer = [turn.text,turn.partial].filter(Boolean).join('\n\n')
  const connectionIssue=turn.error && cliConnectionIssue(turn.error)
  const body = useRef<HTMLDivElement>(null)
  const active = turn.tools.find(t=>t.state === 'running')
  const failed = reviewIssues(turn.tools).filter(t=>t.state==='failed').length
  const running = turn.state === 'running'
  const paused = !!waiting || stopping
  function followUp() {
    const selection = window.getSelection()
    const excerpt = selection?.anchorNode && selection.focusNode && body.current?.contains(selection.anchorNode)
      && body.current.contains(selection.focusNode) ? selection.toString().trim() : ''
    quote(excerpt || answer)
  }
  return (
    <article className="chat-turn">
      <div className="user-bubble">
        {turn.cited && <div className="user-reference">{turn.cited}</div>}
        {turn.prompt}
      </div>
      <div className="assistant-label"><span className="speech-mark" aria-hidden="true"/>Claude Code</div>
      <TaskReport turn={turn}/>
      {!!turn.tools.length && (
        <details className="progress-detail">
          <summary>
            {running && active && !paused ? <LoaderCircle size={14} className="animate-spin"/> : <Workflow size={14}/>}
            <span>{!paused && active ? displayLabel(active) : tr('分析过程 · '+turn.tools.length+' 次工具调用',turn.tools.length+(turn.tools.length===1?' tool call':' tool calls'))}</span>
            {failed>0 && <small>{failed}{tr(' 次失败',' failed')}</small>}
            <ChevronDown size={14}/>
          </summary>
          {groupTools(turn.tools).map(group=>{
            const first = group[0]!
            return group.length===1 ? <ToolRow key={first.id} tool={first} paused={paused}/> :
              <details key={first.id} className="tool-group">
                <summary><Check size={13}/>{displayLabel(first)} · {group.length}{tr(' 次',' calls')}<ChevronDown size={13}/></summary>
                {group.map(t=><ToolRow key={t.id} tool={t} paused={false}/>)}
              </details>
          })}
        </details>
      )}
      {turn.tools.map((t,i)=>t.batch && <BatchReceipt key={t.id} batch={t.batch}
        retry={turn.tools.slice(i+1).some(next=>next.kind==='advanced_batch') ? undefined : retry}/>)}
      {!!answer && (
        <div ref={body} className="assistant-markdown">
          <Markdown remarkPlugins={[gfm]} skipHtml components={{
            img:()=>null, a:({children})=><span>{children}</span>,
            pre:({children})=><CodeBlock copy={copy}>{children}</CodeBlock>,
            table:({children})=><div className="answer-table"><table>{children}</table></div>,
          }}>{answer}</Markdown>
        </div>
      )}
      {running && <span className="streaming" role="status">{runStatus(turn,waiting,stopping)}{!waiting && <><i/><i/><i/></>}</span>}
      {!running && <TurnReview turn={turn}/>}
      {turn.error && turn.error !== answer && (!connectionIssue || turn.unsent) && <p className="turn-error">{chatNotice(turn.error)}</p>}
      {turn.state==='stopped' && <p className="turn-note">{tr('已停止。已完成的写入不会回滚。','Stopped. Completed writes remain in the workbook.')}</p>}
      {turn.state==='done' && !answer && <p className="turn-note">{tr('本轮已结束，未收到文字答复。','Turn finished without a text reply.')}</p>}
      {!running && answer && (
        <div className="answer-actions">
          <button type="button" onClick={()=>copy(answer)}><Copy size={13}/>{tr('复制回答','Copy reply')}</button>
          <button type="button" onClick={followUp} title={tr('先选择文字可只引用选中内容','Select text to quote just that part')}><Quote size={13}/>{tr('引用追问','Quote and ask')}</button>
        </div>
      )}
    </article>
  )
})
