import { locale, tr, systemText } from './i18n'
import { useCallback, useEffect, useRef, useState } from 'react'
import { Channel, invoke, isTauri } from '@tauri-apps/api/core'
import { cliConnectionIssue, newTurn, parsePermission, resultError, updateTurn, type ChatEvent, type Permission, type RewindPreview, type RewindResult, type Turn } from './chat'
import type { ApprovalScope } from './permission-policy'
import { citation, type ExcelSelection } from './selection'
import { citationList, type Pinned, type TaskMode } from './references'

// The old CLI may exit before chat_rewind resolves. Hold both streams until
// the host tells us which session survived, including any early init packets.
function chatStream(receive:(packet:ChatEvent)=>void) {
  let queue:ChatEvent[] | null = []
  let closed = false
  const output = new Channel<ChatEvent>(packet=>{
    if (closed) return
    if (queue) queue.push(packet)
    else receive(packet)
  })
  return {
    output,
    pause:()=>{queue=[]},
    resume:()=>{
      const pending = queue
      queue = null
      for (const packet of pending || []) {
        if (closed) break
        receive(packet)
      }
    },
    close:()=>{closed=true;queue=null},
  }
}

export function useChat(bindingId:string,valid:boolean,onReady:(ready:boolean)=>void, notify:(message:string)=>void) {
  // App remounts the pane on explicit switches. Rewinding a write moves the
  // existing stream to the fork below, so it must not trigger chat_start.
  const [startingBindingId] = useState(bindingId)
  const id = useRef<number | null>(null)
  // The host retains the completed turn journal after a CLI exit. Only the
  // preview and rewind calls may use this id while disconnected.
  const historyId = useRef<number | null>(null)
  const stream = useRef<ReturnType<typeof chatStream> | null>(null)
  const interrupt = useRef(false)
  const sending = useRef(false)
  const [phase,setPhase] = useState<'starting'|'connected'|'closed'>('starting')
  const [model,setModel] = useState('')
  const [reason,setReason] = useState('')
  const [turns,setTurns] = useState<Turn[]>([])
  const [permissions,setPermissions] = useState<Permission[]>([])
  const [stopping,setStopping] = useState(false)
  const [locking,setLocking] = useState(false)
  const active = turns.at(-1)?.state === 'running'

  const update = useCallback((packet:Record<string,unknown>)=>{
    const interrupted = interrupt.current
    setTurns(prev=>{
      const last = prev.at(-1)
      if (!last) return prev
      const turn = updateTurn(last,packet,interrupted)
      return turn === last ? prev : [...prev.slice(0,-1),turn]
    })
  },[])

  const finish = useCallback((message:string)=>{
    stream.current?.close()
    id.current = null
    sending.current = false
    interrupt.current = false
    setPhase('closed')
    setModel('')
    setReason(cliConnectionIssue(message)?.detail || message)
    onReady(false)
    setPermissions([])
    setStopping(false)
    update({type:'result',is_error:true,result:'对话已中断，请先核对工作簿的实际状态。'})
  },[onReady,update])

  const receive = useCallback((packet:ChatEvent)=>{
    if (packet.event === 'exit') {
      finish(packet.message || 'Claude Code 已退出' + (packet.code === null ? '' : ' · '+packet.code))
      return
    }
    const data = packet.data
    const issue=data.type==='result' && (data.is_error===true || typeof data.subtype==='string' && data.subtype!=='success') && cliConnectionIssue(resultError(data))
    if (issue) {
      const session=id.current
      update({...data,result:issue.detail,errors:[],is_error:true})
      finish(issue.detail)
      if (session!==null) void invoke('chat_stop',{id:session}).catch(()=>{})
      return
    }
    if (data.type === 'system' && data.subtype === 'init' && typeof data.model === 'string') setModel(data.model)
    if (data.type === 'control_cancel_request') {
      setPermissions(prev=>prev.filter(p=>p.requestId !== data.request_id))
    }
    const request = parsePermission(data)
    if (request && !interrupt.current) setPermissions(prev=>prev.some(p=>p.requestId===request.requestId) ? prev : [...prev,request])
    update(data)
    if (data.type === 'result') {
      setPermissions([])
      interrupt.current = false
      setStopping(false)
      sending.current = false
    }
  },[finish,update])

  useEffect(()=>{
    let disposed = false
    const first = chatStream(receive)
    stream.current = first
    onReady(false)
    async function start() {
      if (!isTauri()) return finish('请在 Windows 桌面应用中使用 Claude Code。')
      const session = await invoke<number>('chat_start',{bindingId:startingBindingId,output:first.output})
      if (disposed) {
        void invoke('chat_stop',{id:session}).catch(()=>{})
        return
      }
      id.current = session
      historyId.current = session
      setPhase('connected')
      onReady(true)
      first.resume()
    }
    void start().catch(error=>{ if (!disposed) finish(String(error)) })
    return ()=>{
      disposed = true
      stream.current?.close()
      stream.current = null
      if (id.current !== null) void invoke('chat_stop',{id:id.current}).catch(()=>{})
      id.current = null
      historyId.current = null
    }
  },[startingBindingId,onReady,receive,finish])

  useEffect(()=>{
    if (!valid && phase!=='closed') finish('固定工作簿连接已暂停。')
  },[valid,phase,finish])

  const last = turns.at(-1)
  const previewRewind = useCallback(async():Promise<RewindPreview>=>{
    if (!last || last.state==='running' || sending.current) throw new Error(tr('请等本轮结束后再试。','Wait until this turn finishes.'))
    if (last.unsent) return {turnId:null,hasSnapshot:false,operations:[]}
    if (historyId.current===null) throw new Error(tr('没有可用的会话记录。','No session history is available.'))
    return invoke<RewindPreview>('rewind_preview',{id:historyId.current})
  },[last])

  async function rewind(turnId:number|null):Promise<RewindResult> {
    if (!last || active || locking || sending.current || permissions.length) throw new Error(tr('请等本轮结束后再试。','Wait until this turn finishes.'))
    if (turnId===null && last.unsent) {
      setTurns(prev=>prev.slice(0,-1))
      return {id:id.current ?? 0, workbookRestored:false}
    }
    const old = stream.current
    if (!old || historyId.current===null || turnId===null || last.unsent) throw new Error(tr('会话已变更，请重新预览。','The session has changed. Preview again.'))
    const next = chatStream(receive)
    old.pause()
    let result:RewindResult
    try {
      result = await invoke<RewindResult>('chat_rewind',{id:historyId.current,turnId,output:next.output})
    } catch(error) {
      next.close()
      old.resume()
      throw error
    }
    old.close()
    if (stream.current!==old) {
      next.close()
      void invoke('chat_stop',{id:result.id}).catch(()=>{})
      throw new Error(tr('会话已结束。','This session has ended.'))
    }
    stream.current = next
    id.current = result.id
    historyId.current = result.id
    setReason('')
    setPhase('connected')
    onReady(true)
    interrupt.current = false
    sending.current = false
    setModel('')
    setPermissions([])
    setStopping(false)
    setTurns(prev=>prev.slice(0,-1))
    next.resume()
    return result
  }

  const attach = useCallback(async (selection:ExcelSelection)=>{
    if (id.current === null || locking) return false
    const session = id.current
    setLocking(true)
    try {
      await invoke('chat_lock',{ id:session,selection })
      if (session !== id.current) return false
      return true
    } catch(error) {
      notify(systemText(String(error)))
      return false
    } finally { setLocking(false) }
  },[locking,notify])
  async function submit(text:string, references:Pinned[], mode:TaskMode, workbookKey?:string) {
    if (active || locking || sending.current || !text.trim() || id.current === null) return false
    const session = id.current
    sending.current = true
    const targets=references.filter(row=>row.role==='target').map(row=>citation(row.selection)).filter(Boolean).join(tr('、',', '))
    setTurns(prev=>[...prev,{...newTurn(text, references.length ? citationList(references) : undefined,mode),bindingId,workbookKey,targets}])
    try {
      await invoke('chat_send',{id:session,text,selection:null,locked:false,references,mode,english:locale()==='en'})
      return true
    } catch(error) {
      sending.current = false
      if (session === historyId.current) {
        // A rejected send never entered the host history. Rewinding this
        // local error must not undo the last accepted workbook operation.
        setTurns(prev=>prev.map((turn,i)=>i===prev.length-1
          ? {...turn,unsent:true,state:'error',error:'未发送 · '+String(error)} : turn))
      }
      return false
    }
  }
  async function stop() {
    if (!active || interrupt.current || id.current === null) return
    interrupt.current = true
    setStopping(true)
    try {
      await invoke('chat_interrupt',{ id:id.current })
      setPermissions([])
    } catch(error) {
      interrupt.current = false
      setStopping(false)
      notify(systemText(String(error)))
    }
  }
  const permission = permissions[0]
  async function reply(allow:boolean,answers?:Record<string,string>,scope:ApprovalScope='once') {
    if (!valid || !permission || id.current === null) return
    const requestId = permission.requestId
    try {
      await invoke('chat_permission',{id:id.current,requestId,allow,answers,scope:allow && permission.remember ? scope : 'once'})
      setPermissions(prev=>prev.filter(p=>p.requestId!==requestId))
    } catch(error) { notify(systemText(String(error))) }
  }
  return { phase,model,reason,turns,active,stopping,locking,id,attach,
    permission,reply,submit,stop,previewRewind,rewind }
}
