import { tr, systemText } from '../i18n'
import { lazy, Suspense, useCallback, useEffect, useImperativeHandle, useLayoutEffect, useRef, useState, type Ref } from 'react'
import { ArrowUp, ChartColumn, ChevronRight, FileSearch, MessageSquarePlus, ScanLine, Sparkles, Square, Table2, X } from 'lucide-react'
import { objectKinds, type Binding, type ExcelSelection, type Status } from '../selection'
import type { ExcelPreferences } from '../preferences'
import { objectTasks } from '../object-tasks'
import { objectIcon } from './ObjectPreview'
import { Plus, PencilLine, Paintbrush, Undo2 } from 'lucide-react'
import { useChat } from '../use-chat'
import { useReferences } from '../use-references'
import { SelectionCapsule } from './SelectionCapsule'
import { ReferenceTray, TaskModeControl } from './ReferenceTray'
import { keyOf, matchMention, mentionText, referenceTitle, roleNames, type Pinned, type TaskMode } from '../references'
import { chatNotice, cliConnectionIssue, type RewindResult } from '../chat'
import { RewindDialog } from './RewindDialog'
import { GettingStartedSteps } from './WorkbookImport'
import { Approval, Sheet, Tasks, type Panel } from './ChatPanels'
import { dashboardStatus, workbookKey } from '../dashboard-state'
import './chat.css'

const ChatMessage = lazy(async()=>({default:(await import('./ChatMessage')).ChatMessage}))

export interface ChatHandle {
  attach:(selection:ExcelSelection)=>void
  focus:()=>void
  ask:(text:string)=>void
}
interface Props {
  ref:Ref<ChatHandle>
  editing:boolean
  binding:Binding
  available:boolean
  preferences?:ExcelPreferences
  selection:ExcelSelection | null
  status:Status
  attachSelection:()=>void
  retrySelection?:()=>void
  onReady:(ready:boolean)=>void
  onRunning:(running:boolean)=>void
  onRewound:(result:RewindResult)=>void
  notify:(text:string)=>void
  reset:()=>void
  report?:React.ReactNode
  importing:boolean
  hideReport:()=>void
}

function suggestions() { return [
  { icon:ScanLine,needsRange:true,title:tr('分析这块数据','Analyze this range'),hint:tr('找出趋势和异常值','Trends and outliers'),prompt:tr('请分析我添加的引用，先确认数据范围与指标含义，找出值得关注的趋势和异常值，并列出对应的单元格。只读，不修改数据。','Analyze my references. First confirm the ranges and metric definitions. Identify important trends and outliers with cell references. Do not edit the data.') },
  { icon:FileSearch,needsRange:false,title:tr('检查公式','Check formulas'),hint:tr('定位错误和可能的覆盖','Errors and overwrites'),prompt:tr('请只读诊断当前工作表，检查错误值、循环引用和可能被手填数字覆盖的公式，按单元格说明修复建议。','Inspect this sheet for errors, circular references and formulas that may have been overwritten with numbers. Suggest fixes by cell, without editing.') },
  { icon:Table2,needsRange:false,title:tr('梳理工作簿','Explore workbook'),hint:tr('查看表间关系和关键字段','Links and key fields'),prompt:tr('请梳理当前工作簿，列出工作表、数据规模、关键字段和跨表引用关系。只读，不修改工作簿。','Describe this workbook. List the sheets, data sizes, key fields and cross-sheet references without changing it.') },
] }
export async function submitVerifiedDraft(refs:Pick<ReturnType<typeof useReferences>,'verify'|'setRows'>,
  submit:(references:Pinned[])=>Promise<boolean>) {
  const refreshed=await refs.verify(true)
  if (!refreshed || !await submit(refreshed)) return false
  refs.setRows([])
  return true
}

export function ChatPane({ref,editing,binding,available,preferences,selection,status,attachSelection,retrySelection,onReady,onRunning,onRewound,notify,reset,report,importing,hideReport}:Props) {
  const chat = useChat(binding.bindingId,binding.valid,onReady,notify)
  const input = useRef<HTMLTextAreaElement>(null)
  const list = useRef<HTMLDivElement>(null)
  const atEnd = useRef(true)
  const [text,setText] = useState('')
  const [quote,setQuote] = useState('')
  const [mode,setMode]=useState<TaskMode>('auto')
  const [caret,setCaret]=useState(-1)
  const [point,setPoint]=useState(0)
  const [panel,setPanel] = useState<Panel | null>(null)
  const [panelTarget,setPanelTarget] = useState<ExcelSelection|null>(null)
  const [confirm,setConfirm] = useState(false)
  const [submitting,setSubmitting] = useState(false)
  const [rewinding,setRewinding] = useState(false)
  const [receipt,setReceipt] = useState<RewindResult|null>(null)
  const connectionIssue=chat.reason && cliConnectionIssue(chat.reason)
  const connectedModel=binding.valid && chat.phase==='connected' ? chat.model : ''
  const last = chat.turns.at(-1)
  const running = rewinding || submitting || chat.active || chat.locking || chat.stopping || !!chat.permission
  const dashboard=binding.valid && last && (!importing && !submitting && !rewinding && !receipt)
    ? dashboardStatus(last,selection,editing,!!chat.permission,chat.stopping) : null
  const canRewind = available && !!last && chat.phase!=='starting' && !running && !importing
  useLayoutEffect(()=>{ onRunning(running) },[onRunning,running])
  const refs=useReferences({id:chat.id,binding,selection,editing,pause:!available || running || importing || chat.phase!=='connected',
    authenticate:chat.attach,notify})
  const pinned=refs.rows.length>0
  // Never treat an arbitrary reference, e.g. the first style sample, as the
  // edit target. A unique explicit target may be used by the task shortcuts.
  const targets=refs.rows.filter(row=>row.role==='target')
  const target = !pinned ? selection : targets.length===1 ? targets[0]!.selection :
    refs.rows.length===1 && refs.rows[0]?.role==='auto' ? refs.rows[0].selection : null
  const mention=caret<0 ? null : matchMention(refs.rows,text,caret)
  const highlighted=mention ? Math.min(point,mention.list.length-1) : 0
  function insert(row:Pinned) {
    const node=input.current
    if (!node) return
    const start=mention?.start ?? node.selectionStart, end=mention?.end ?? node.selectionEnd
    const word=mentionText(row)+' '
    setText(text.slice(0,start)+word+text.slice(end))
    setCaret(-1)
    requestAnimationFrame(()=>{node.focus();node.setSelectionRange(start+word.length,start+word.length)})
  }
  const object = target?.object
  const ContextIcon = object ? objectIcon[object.kind] : Sparkles
  const shortcuts = object ? objectTasks(object).slice(0,3).map(([title,mode,prompt],i)=>({
    title, prompt, needsRange:true, icon:i===0?FileSearch:i===1?Paintbrush:PencilLine,
    hint: mode==='只读' ? tr('只读分析','Read only') : tr('原地编辑','Edit in place'),
  })) : suggestions()
  const enabled = available && !importing && chat.phase === 'connected' && !running && !refs.blocked && !!text.trim()
  function openPanel(name:Panel) {
    setPanelTarget(target)
    setPanel(name)
  }
  const focus = useCallback(()=>{ requestAnimationFrame(()=>input.current?.focus()) },[])
  useImperativeHandle(ref,()=>({
    focus, ask: text=>{void choose(text)}, attach: s => { if (!panel && !confirm && !chat.permission && !rewinding && !document.querySelector('dialog[open]')) { if(running) notify(tr('本轮结束后可继续添加引用。','Add references when this turn finishes.')); else { void refs.attach(s); focus() } } },
  }))
  useEffect(()=>{ if (chat.phase === 'connected') focus() },[chat.phase,focus])
  useLayoutEffect(()=>{
    const node = input.current
    if (node) {
      node.style.height = 'auto'
      node.style.height = node.scrollHeight + 'px'
    }
  },[text,chat.permission])
  useLayoutEffect(()=>{
    const node = list.current
    if (node && chat.turns.length && atEnd.current) node.scrollTop = node.scrollHeight
    if (node && report && chat.turns.length) node.querySelector('.import-card')?.scrollIntoView({block:'nearest'})
  },[chat.turns,chat.permission,!!report])
  useEffect(()=>{
    const node = list.current
    if (!node || !chat.turns.length) return
    const observer = new ResizeObserver(()=>{
      if (atEnd.current) node.scrollTop = node.scrollHeight
    })
    observer.observe(node)
    return ()=>observer.disconnect()
  },[chat.turns.length])
  async function choose(prompt:string,context?:ExcelSelection) {
    setPanel(null)
    if (context && !pinned && !await refs.attach(context)) {
      if (chat.phase !== 'connected') notify(tr('请先连接 Claude Code。','Connect to Claude Code first.'))
      return
    }
    setText(prev=>prev.trim() ? prev+'\n'+prompt : prompt)
    focus()
  }
  const cite = useCallback((value:string)=>{ setQuote(value); focus() },[focus])
  const copy = useCallback(async (value:string)=>{
    try {
      await navigator.clipboard.writeText(value)
      notify(tr('已复制','Copied'))
    } catch {
      const node = document.createElement('textarea')
      node.value = value
      node.style.position = 'fixed'
      node.style.left = '-9999px'
      document.body.append(node)
      node.select()
      try { notify(document.execCommand('copy') ? tr('已复制','Copied') : tr('请选中文字后按 Ctrl+C 复制。','Select the text and press Ctrl+C to copy.')) }
      finally { node.remove() }
    }
  },[notify])
  async function send() {
    if (!enabled) return
    atEnd.current = true
    setSubmitting(true)
    const message = (quote ? tr('引用先前回答','Previous reply')+'\n> '+quote.replaceAll('\n','\n> ')+'\n\n' : '')+text.trim()
    if (await submitVerifiedDraft(refs,rows=>chat.submit(message,rows,mode,workbookKey(selection)))) {
      setCaret(-1)
      setReceipt(null)
      setText('')
      setQuote('')
      if(report) hideReport()
    }
    setSubmitting(false)
    focus()
  }
  function retryBatch(token:string) {
    setMode('advanced')
    setCaret(-1)
    void choose(tr('请在同一工作簿核对上次失败的步骤，只重试未完成项。将原批次的工作表和全部步骤原样提交给 advanced_batch，附上 retry_token="'+token+'"，由桥接程序跳过已完成项。若上下文不匹配请停下。',
      'Review the previous failure in this same workbook and retry unfinished steps only. Pass the original sheet and all original steps unchanged to advanced_batch with retry_token="'+token+'". Let the bridge skip completed steps. Stop if the context differs.'))
  }
  function rewound(result:RewindResult) {
    atEnd.current = true
    setRewinding(false)
    setQuote('')
    setText(last?.prompt || '')
    setReceipt(result)
    hideReport()
    if (result.workbookRestored) {
      refs.setRows([])
      setPanelTarget(null)
      setCaret(-1)
    }
    if (!last?.unsent) onRewound(result)
    focus()
  }
  function transition() {
    if (running || importing || !binding.valid) return
    if (chat.turns.length || quote || pinned || text.trim() || binding.copyAccess) setConfirm(true)
    else reset()
  }
  return (
    <section className="chat-pane flex min-h-0 flex-1 flex-col" aria-label={tr('Claude Code 对话','Claude Code chat')}>
      <div className="chat-head">
        <span className="speech-mark" aria-hidden="true"/>
        <h2>Claude Code</h2>
        <span className="chat-phase truncate" title={connectedModel || undefined} role="status">
          <i className={'status-dot '+(!binding.valid?'closed':chat.phase==='connected' ? 'running' : chat.phase)}/>
          {!binding.valid ? tr('连接已暂停','Paused') : chat.phase==='starting' ? tr('连接中','Connecting') : chat.phase==='closed' ? (connectionIssue ? connectionIssue.short : tr('已断开','Disconnected')) : connectedModel || tr('已连接','Connected')}
        </span>
        <button className="tool rewind-button" disabled={!canRewind} onClick={()=>setRewinding(true)}
          title={!last ? tr('还没有可回退的对话','No turn to rewind yet') : running || importing ? tr('请等当前操作结束后再回退','Wait for this action to finish before rewinding') : tr('预览并回退最近一轮对话和 Excel 操作','Preview and rewind the last turn and Excel changes')}>
          <Undo2 size={14}/>{tr('回退上轮','Rewind')}
        </button>
        <button className="tool" aria-label={tr('新对话','New chat')} title={tr('新对话','New chat')} disabled={running || importing || !binding.valid} onClick={transition}><MessageSquarePlus size={16}/></button>
      </div>
      <div className="messages min-h-0 flex-1" ref={list} onScroll={e=>{
        const node=e.currentTarget
        atEnd.current = node.scrollHeight - node.scrollTop - node.clientHeight < 48
      }}>
        {!chat.turns.length && binding.valid && (
          <div className={report?'greeting with-report':'greeting'}>
            <div className="hero"><ContextIcon size={19} strokeWidth={1.8}/></div>
            <h3>{object ? tr('想如何处理这个'+objectKinds[object.kind]+'？','What would you like to do with this '+objectKinds[object.kind]+'?') : tr('想从这张表里了解什么？','What would you like to know about this sheet?')}</h3>
            <GettingStartedSteps bound original={binding.kind==='original'}/>
            <div className="suggestions">
              {shortcuts.map(({icon:Icon,title,hint,prompt,needsRange})=>(
                <button type="button" key={title} disabled={running || importing || needsRange && !pinned && !target} onClick={()=>choose(prompt,needsRange && target || undefined)}>
                  <Icon size={16}/><span>{title}</span><small>{hint}</small><ChevronRight size={14}/>
                </button>
              ))}
            </div>
          </div>
        )}
        <Suspense fallback={<div className="plan-result">{tr('正在加载对话…','Loading chat…')}</div>}>
        {chat.turns.map((turn,i)=><ChatMessage key={i} turn={turn} quote={cite} copy={copy}
          retry={available && turn===last && turn.bindingId===binding.bindingId && !running && !importing && chat.phase==='connected' ? retryBatch : undefined}
          waiting={turn===last ? chat.permission : undefined} stopping={turn===last && chat.stopping}/>)}
        </Suspense>
        {report}
      </div>
      {dashboard && <div className="dashboard-status" data-phase={dashboard.phase} role="status">
        <span aria-hidden="true"/>{dashboard.message}
      </div>}
      {receipt && <div className="rewind-receipt" role="status">
        <div>
          {!receipt.workbookRestored ? tr('已回退上轮，工作簿未更改。','Last turn rewound. The workbook is unchanged.') :
            !binding.valid ? tr('恢复副本未连接。请核对路径后重新连接。','The restored copy is disconnected. Check its location and reconnect.') :
            tr('已固定恢复副本。旧引用和本次会话授权已清除。','Restored copy pinned. Previous references and session permissions cleared.')}
          {receipt.workbookRestored && binding.valid && !available && <p>{tr('正在等待 Excel 选区连接，暂时无法发送。','Waiting for Excel selection tracking before you can send.')}</p>}
          {receipt.workbookRestored && receipt.restoredPath && <details open><summary>{tr('恢复副本路径','Restored copy location')}</summary>{receipt.restoredPath}</details>}
          {receipt.warning && <p className="rewind-warning">{systemText(receipt.warning)}</p>}
          {receipt.backupPath && <details><summary>{tr('自动备份位置','Automatic backup location')}</summary>{receipt.backupPath}</details>}
        </div>
        <button className="tool" aria-label={tr('关闭回退提示','Dismiss rewind notice')} onClick={()=>setReceipt(null)}><X size={14}/></button>
      </div>}
      {binding.valid && chat.reason && <div className="chat-offline"><div>{chatNotice(chat.reason)}{connectionIssue && <details><summary>{tr('诊断详情','Diagnostic details')}</summary>{connectionIssue.detail}</details>}</div><button onClick={transition}>{tr('重新连接','Reconnect')}</button></div>}
      {binding.valid && chat.permission ? <Approval key={chat.permission.requestId} permission={chat.permission}
          targets={last?.targets} reply={chat.reply} stop={chat.stop}/> :
        <div className="composer">
          <TaskModeControl mode={mode} change={setMode} disabled={running || importing || !binding.valid}/>
          {!!quote && <details className="draft-quote">
            <summary>{tr('引用追问 · ','Quote · ')}{quote.slice(0,26)}{quote.length>26 && '…'}</summary>
            <p>{quote}</p><button onClick={()=>setQuote('')}>{tr('移除引文','Remove quote')}</button>
          </details>}
          {binding.valid && <SelectionCapsule key={binding.bindingId} status={status}
            canAttach={available && !!selection && !running && !importing && chat.phase==="connected"}
            attach={attachSelection} retry={retrySelection}/>}
          {binding.valid && pinned && <ReferenceTray refs={refs} selection={selection} disabled={running || importing || !binding.valid} insert={insert}/>}
          <div className="mention-field">
            {mention && <ul role="listbox" className="mention-list" id="mentions" aria-label={tr('提及引用','Mention a reference')}>
              {mention.list.map((r,i)=><li role="option" aria-selected={i===highlighted} key={keyOf(r.selection)} id={'mention-'+i}
                onMouseDown={e=>e.preventDefault()} onMouseEnter={()=>setPoint(i)} onClick={()=>insert(r)}>
                <span className="truncate">{referenceTitle(r)}</span><small>{roleNames[r.role]}</small>
              </li>)}
            </ul>}
            <textarea ref={input} aria-label={tr('提问','Ask Claude')} placeholder={pinned ? tr('输入 @ 指定引用，或直接提问…','Type @ for a reference or ask a question…') : object ? tr('询问或修改'+objectKinds[object.kind]+'…','Ask about or edit this '+objectKinds[object.kind]+'…') : tr('询问数据、公式或报表…','Ask about data, formulas or reports…')} rows={2}
              value={text} readOnly={submitting || !binding.valid} aria-controls={mention?'mentions':undefined} aria-autocomplete="list"
              aria-activedescendant={mention ? 'mention-'+highlighted:undefined}
              onBlur={()=>setCaret(-1)} onChange={e=>{setText(e.target.value);setPoint(0);setCaret(e.target.selectionStart)}}
              onClick={e=>setCaret(e.currentTarget.selectionStart)}
              onKeyDown={e=>{
                if (e.nativeEvent.isComposing || e.keyCode===229) return
                if (mention) {
                  if (e.key==='Escape') {e.preventDefault();setCaret(-1);return}
                  if (e.key==='ArrowDown' || e.key==='ArrowUp') {
                    e.preventDefault()
                    const next=(highlighted+(e.key==='ArrowUp'?-1:1)+mention.list.length)%mention.list.length
                    setPoint(next)
                    document.getElementById('mention-'+next)?.scrollIntoView({block:'nearest'})
                    return
                  }
                  if (e.key==='Tab' || e.key==='Enter' && !e.shiftKey) {
                    e.preventDefault()
                    insert(mention.list[highlighted]!)
                    return
                  }
                  if (['ArrowLeft','ArrowRight','Home','End'].includes(e.key)) setCaret(-1)
                }
                if (e.key==='Enter' && !e.shiftKey) {
                  e.preventDefault()
                  if (!e.repeat) void send()
                }
              }}/>
          </div>
          <div className="compose-actions">
            <button className="excel-actions" disabled={!available || running || importing} type="button" title={tr('Excel 操作与原地编辑','Excel actions and in-place edits')} aria-label={tr('Excel 操作','Excel actions')} onClick={()=>openPanel('Excel 操作')}>
              <Plus size={15}/><span>{tr('操作','Actions')}</span>
            </button>
            <button type="button" disabled={!available || running || importing} onClick={()=>openPanel('数据透视表')} aria-label={tr('数据透视表','PivotTables')}><Table2 size={15}/>{tr('透视表','Pivot')}</button>
            <button type="button" disabled={!available || running || importing} onClick={()=>openPanel('图表')}><ChartColumn size={15}/>{tr('图表','Charts')}</button>
            <button type="button" disabled={!available || running || importing} onClick={()=>openPanel('格式')} title={tr('统一表格或图表样式','Format a table or chart')}><Paintbrush size={15}/>{tr('格式','Format')}</button>
            {chat.active ?
              <button className="send" type="button" title={tr('停止生成','Stop generation')} aria-label={tr('停止生成','Stop generation')} disabled={chat.stopping} onClick={chat.stop}>
                <Square size={12} fill="currentColor"/>
              </button> :
              <button className="send" type="button" title={refs.blocked?.reason || tr('发送 · Enter','Send · Enter')} aria-label={tr('发送','Send')} disabled={!enabled} onClick={send}>
                <ArrowUp size={18} strokeWidth={2.4}/>
              </button>}
          </div>
        </div>
      }
      {binding.valid && panel && <Tasks preferences={preferences} name={panel} context={panelTarget} openVba={()=>setPanel('VBA 宏')} close={()=>setPanel(null)} choose={choose}/>}
      {rewinding && last && <RewindDialog turn={last} hasDraft={!!text.trim() || !!quote}
        preview={chat.previewRewind} apply={chat.rewind} done={rewound} close={()=>setRewinding(false)}/>}
      {binding.valid && confirm && <Sheet title={tr('开始新对话？','Start a new chat?')} close={()=>setConfirm(false)}>
        <p>{tr('清空本次对话、草稿、引用和会话授权。已写入工作簿的内容不会撤销。','This clears the conversation, drafts, references and session permissions. Changes already written to the workbook will remain.')}</p>
        <div className="approval-actions"><button onClick={()=>setConfirm(false)}>{tr('取消','Cancel')}</button>
          <button className="primary" onClick={reset}>{tr('确认继续','Continue')}</button>
        </div>
      </Sheet>}
    </section>
  )
}
