import { useLocale, tr, systemText, locale } from './i18n'
import { lazy, Suspense, useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { invoke, isTauri } from '@tauri-apps/api/core'
import { listen } from '@tauri-apps/api/event'
import { Download, Info, LoaderCircle, TriangleAlert, X } from 'lucide-react'
import { AppInfo } from './components/AppInfo'
import { Toolbar, type Action } from './components/Toolbar'
import { ChatPane, type ChatHandle } from './components/ChatPane'
import { BindingStrip, WorkbookPicker, type CopyPermission } from './components/BindingControls'
import { belongsTo, matchesRetry, observeSelection, observeStatus, restoredCopy, type BindingRetry } from './binding'
import { usePermissionPolicy } from './use-permission-policy'
import type { RewindResult } from './chat'
import { describeMode } from './permission-policy'
import type { ExcelProfile } from './preferences'
import { ImportCard, ImportStatus, Welcome, WelcomeHelp, useWorkbookImport } from './components/WorkbookImport'
import { editingNotice, excelBusy, reference, type ExcelSelection, type Status } from './selection'

const Preferences = lazy(async()=>({default:(await import('./components/Preferences')).Preferences}))
const initial: Status = {
  binding:null,excel:false, watch:false, watchError:null, docked:true, pinned:false, selection:null,dockError:null,
}
const wideLayout = window.matchMedia('(min-width: 760px)')

export default function App() {
  useLocale()
  const [status,setStatus] = useState(initial)
  const [busy,setBusy] = useState(false)
  const [running,setRunning] = useState(false)
  const [choosing,setChoosing] = useState(false)
  const [preferencesOpen,setPreferencesOpen] = useState<'操作'|'权限'|null>(null)
  const permissions = usePermissionPolicy()
  function openPreferences(page:'操作'|'权限') {
    if (!preferencesError) loadPreferences()
    void permissions.refresh()
    setPreferencesOpen(page)
  }
  const [profile,setProfile] = useState<ExcelProfile|null>(null)
  const [preferencesError,setPreferencesError] = useState('')
  const [preferencesLoad,setPreferencesLoad] = useState(0)
  const [exporting,setExporting] = useState(false)
  const [wide,setWide] = useState(wideLayout.matches)
  const [layoutError,setLayoutError] = useState('')
  const [dismissed,setDismissed] = useState('')
  const [ready,setReady] = useState(false)
  const [accessPending,setAccessPending] = useState(false)
  const [accessError,setAccessError] = useState('')
  const [notice, setNotice] = useState('')
  const chat = useRef<ChatHandle>(null)
  const [session,setSession] = useState(0)
  const revision = useRef(0)
  const attach = useRef((_source?:string) => {})
  const timer = useRef<number | undefined>(undefined)
  const binding=status.binding
  const bindingId=binding?.bindingId
  const activeId=useRef(bindingId)
  useLayoutEffect(()=>{activeId.current=bindingId},[bindingId])
  const available=!!binding?.valid && status.excel && status.watch && !status.watchError
  const permissionMode = describeMode(ready && binding?.valid ? permissions.policy : null)
  const ref = available ? reference(status.selection) : null
  const notify = useCallback((text: string) => {
    window.clearTimeout(timer.current)
    setNotice(text)
    timer.current = window.setTimeout(() => setNotice(''), 4500)
  }, [])
  useEffect(()=>{
    if (!isTauri()) return
    let active = true
    void invoke<ExcelProfile>('get_excel_preferences').then(result=>{
      if (active) setProfile(result)
    }).catch(error=>{
      if (!active) return
      setPreferencesError(String(error))
      notify(tr('未能读取 Excel 操作偏好。点击齿轮查看详情或重试。','Could not load Excel preferences. Open settings for details or retry.'))
    })
    return ()=>{active=false}
  },[preferencesLoad,notify])
  function loadPreferences() {
    setPreferencesError('')
    setProfile(null)
    setPreferencesLoad(n=>n+1)
  }
  const refresh = useCallback(async (startup=false) => {
    const requested=revision.current
    const snapshot=await invoke<Status>('get_status')
    if (requested===revision.current) setStatus(prev=>observeStatus(prev,snapshot,startup && !prev.binding?snapshot.binding?.bindingId:undefined))
  },[])
  // Opening and watcher startup happen concurrently. Request a fresh frame
  // after the commit so a selection emitted between IPC replies is not lost.
  useEffect(()=>{
    if (bindingId) void refresh().catch(e=>notify(String(e)))
  },[bindingId,refresh,notify])
  const activate=useCallback(async(id:string,expected?:BindingRetry['candidate'])=>{
    // Never use the active Excel window to infer a new target.
    const snapshot=await invoke<Status>('get_status')
    if (!id || snapshot.binding?.bindingId!==id || (expected && !matchesRetry(snapshot.binding,expected)))
      throw Error(tr('无法核对新工作簿的绑定，请重新连接。','Could not verify the new workbook. Reconnect to continue.'))
    ++revision.current
    setSession(n=>n+1)
    setReady(false)
    setRunning(false)
    setAccessError('')
    setNotice('')
    setStatus(prev=>observeStatus(prev,snapshot,id))
  },[])
  const layoutBlocked = running ? tr('请等本轮结束或停止生成后再切换工作簿或布局。','Wait for this turn to finish or stop it before changing the workbook or layout.') :
    busy || accessPending ? tr('正在更新设置，请稍候。','Updating settings…') : ''
  const importer = useWorkbookImport(notify,layoutBlocked,bindingId,activate)
  function onRewound(result:RewindResult) {
    if (!binding) return
    ++revision.current
    setAccessError('')
    setNotice('')
    if (!result.workbookRestored) {
      // The fork resets session-scoped access even on a read-only turn.
      setStatus(prev=>prev.binding?.bindingId===binding.bindingId
        ? {...prev,binding:{...prev.binding,copyAccess:false}} : prev)
      void refresh().catch(e=>notify(String(e)))
      return
    }
    const copy=restoredCopy(binding,result)
    importer.restoreReport(copy?.report ?? null)
    setLayoutError('')
    setDismissed('')
    setStatus(prev=>{
      if (prev.binding?.bindingId!==binding.bindingId) return prev
      if (copy) return observeStatus(prev,copy.status,copy.report.bindingId)
      // The host changed sessions but the returned identity cannot be verified.
      // Never keep sending against the old workbook or guess another target.
      return {...prev,selection:null,watch:false,excel:false,binding:{...prev.binding,valid:false,
        copyAccess:false,reason:'无法核对恢复副本，请重新连接。'}}
    })
  }
  const switching = busy || !!importer.progress || accessPending
  const showWorkspace = !binding && wide
  const error = layoutError || status.dockError
  const connect=()=>setChoosing(true)
  useEffect(()=>{
    const resize = ()=>setWide(wideLayout.matches)
    wideLayout.addEventListener('change',resize)
    return ()=>wideLayout.removeEventListener('change',resize)
  },[])
  useEffect(()=>{
    setDismissed('')
    setLayoutError('')
  },[status.docked,status.dockError,importer.progress])
  const hideReport = ()=>importer.setShown(false)
  const report = importer.shown && importer.report && (
    <ImportCard data={importer.report} dismiss={hideReport} retry={layoutBlocked ? undefined : importer.retry}
      active={available && !switching && !running}
      ask={text=>{chat.current?.ask(text);hideReport()}}/>
  )
  useLayoutEffect(() => {
    attach.current = (source?:string) => {
      if (document.querySelector('dialog[open]') || (source!==undefined && source!==bindingId)) return
      if (switching) notify(tr('请等工作簿或窗口就绪后再引用选区。','Wait until the workbook and window are ready to add a reference.'))
      else if (!binding?.valid) notify(tr('请先导入或连接工作簿。','Import or connect a workbook first.'))
      else if (status.watchError) notify(excelBusy(status.watchError) ? editingNotice : tr('暂时无法获取选区，请先核对固定工作簿。','Selection unavailable. Check the pinned workbook.'))
      else if (!ref || !belongsTo(status.selection,binding)) notify(tr('请先在固定工作簿中选择可引用的区域。','Select a range in the pinned workbook first.'))
      else if (!ready) notify(tr('Claude Code 尚未就绪。','Claude Code is not ready.'))
      else chat.current?.attach(status.selection)
    }
  }, [ref, ready, notify,binding,bindingId,status.watchError,status.selection,switching])

  useEffect(() => {
    if (!isTauri()) return
    const handlers = [
      listen<Status>('status', event => {
        // A late frame from the previous workbook must not cancel a fresh
        // get_status for the restored watcher when it is still starting.
        if (event.payload.binding?.bindingId===activeId.current) revision.current++
        setStatus(prev=>observeStatus(prev,event.payload))
      }),
      listen<ExcelSelection | null>('selection_changed', event => {
        setStatus(prev=>observeSelection(prev,event.payload))
      }),
      listen<string>('attach_selection', e => {if(e.payload)attach.current(e.payload)}),
    ]
    void Promise.all(handlers).then(()=>refresh(true)).catch(error => notify(tr('连接失败 · ','Connection failed · ') + String(error)))
    function shortcut(e: KeyboardEvent) {
      if (e.altKey && e.code === 'KeyL' && !e.ctrlKey && !e.shiftKey && !e.metaKey && !e.isComposing) {
        e.preventDefault()
        e.stopPropagation()
        if (!e.repeat) attach.current()
      }
    }
    window.addEventListener('keydown', shortcut, true)
    return () => {
      window.removeEventListener('keydown', shortcut, true)
      window.clearTimeout(timer.current)
      for (const unlisten of handlers) void unlisten.then(off => off()).catch(() => {})
    }
  }, [notify, refresh])

  async function act(name: Action, enabled?: boolean) {
    if (switching) return
    const arranging = name==='set_docked' || name==='snap_layout'
    if (layoutBlocked && arranging) return notify(layoutBlocked)
    setBusy(true)
    if (arranging) {
      setDismissed('')
      setLayoutError('')
    }
    try {
      await invoke(name,{...(name==='set_pinned'?{}:{bindingId}),...(enabled===undefined?{}:{enabled})})
      await refresh()
    } catch (error) {
      if (arranging) setLayoutError(String(error))
      else notify(String(error))
    } finally {
      setBusy(false)
      chat.current?.focus()
    }
  }

  const access:CopyPermission={
    binding,enabled:!!binding?.valid && binding.kind==='copy' && binding.copyAccess,
    pending:accessPending,issue:accessError,blocked:running || switching,
    change:async(enabled)=>{
      if (!binding?.valid || binding.kind!=='copy' || running || switching) return
      setAccessPending(true)
      setAccessError('')
      try {
        const snapshot=await invoke<Status>('set_copy_access',{bindingId,enabled})
        if (snapshot.binding?.bindingId!==bindingId || !snapshot.binding?.valid || snapshot.binding.copyAccess!==enabled)
          throw Error(tr('未能核对副本权限，请稍后重试。','Could not verify copy permissions. Try again.'))
        ++revision.current
        setStatus(prev=>observeStatus(prev,snapshot))
      } catch(e) {setAccessError(String(e))}
      finally {setAccessPending(false)}
    },
  }
  function newChat() {
    if (!binding?.valid || running || switching) return
    setReady(false)
    setAccessError('')
    setSession(n=>n+1)
    setStatus(prev=>prev.binding ? {...prev,binding:{...prev.binding,copyAccess:false}} : prev)
  }
  async function exportLogs() {
    setExporting(true)
    try {
      const path = await invoke<string|null>('export_logs',{english:locale()==='en'})
      notify(path ? tr('执行日志已保存到 ','Execution log saved to ')+path : tr('已取消导出日志。','Log export canceled.'))
    } catch (error) {
      notify(tr('导出日志失败。','Could not export the log. ')+String(error))
    } finally {
      setExporting(false)
    }
  }

  const welcome = <Welcome showGuide={!wide} pick={importer.pick} connect={connect} loading={!!importer.progress} blockedReason={layoutBlocked}/>
  const hint = running ? tr('本轮仅操作固定工作簿','Pinned workbook only') : binding ? tr('写入前请备份工作簿','Back up before editing') : tr('等待选择工作簿','Choose a workbook')
  return (
    <main className={showWorkspace ? 'workspace h-full' : 'h-full'}>
      {showWorkspace && <div className="workspace-start">{welcome}</div>}
      <div className="side-pane flex h-full min-h-0 min-w-0 flex-col overflow-hidden">
      <Toolbar status={status} busy={switching || !isTauri()} act={act} connect={connect}
        layoutBlocked={layoutBlocked} preferencesError={!!preferencesError}
        preferences={()=>openPreferences('操作')}
        pick={switching || !isTauri() ? undefined : importer.pick}
        report={importer.report ? ()=>importer.setShown(!importer.shown) : undefined}/>
      <BindingStrip key={'strip-'+bindingId} access={access}/>
      {binding && !binding.valid && <div className="import-status warn binding-paused" role="alert">
        <TriangleAlert size={16}/>
        <span>{systemText(binding.reason || '') || tr('固定工作簿连接失效。请重新选择工作簿。','The pinned workbook is no longer available. Select a workbook again.')}</span>
        <button disabled={running || switching} onClick={connect}>{tr('重新连接','Reconnect')}</button>
      </div>}
      {error && error !== dismissed && (
        <div className="import-status warn dock-error" role="alert">
          <TriangleAlert size={16}/>
          <span><strong>{tr('两个窗口未能贴合','Could not dock the windows')}</strong>{systemText(error)}</span>
          <button className="tool" aria-label={tr('关闭窗口提示','Dismiss window message')} onClick={()=>setDismissed(error)}><X size={15}/></button>
        </div>
      )}
      <ImportStatus state={importer}/>
      {binding ? <ChatPane binding={binding} available={available} editing={excelBusy(status.watchError)} preferences={profile?.preferences}
          key={session} ref={chat} selection={ref ? status.selection : null} status={status}
          attachSelection={()=>attach.current()}
          retrySelection={switching || !isTauri() || running ? undefined : ()=>act("restart_watch")}
          report={report} importing={switching} hideReport={hideReport} onRunning={setRunning}
          onRewound={onRewound}
          onReady={setReady} notify={notify} reset={newChat}/> :
        <div className="unbound">{wide ? <WelcomeHelp/> : welcome}</div>}
      {choosing && <WorkbookPicker close={()=>setChoosing(false)} binding={binding} connect={importer.connect}/>}
      {preferencesOpen && <Suspense fallback={<div className="import-status" role="status">{tr('正在加载设置…','Loading settings…')}</div>}>
        <Preferences profile={profile} running={running || switching} initialTab={preferencesOpen} permissions={permissions}
        access={access} loadError={preferencesError} retry={loadPreferences}
        close={()=>setPreferencesOpen(null)} saved={result=>{
          setProfile(result)
          setPreferencesOpen(null)
          notify(tr('偏好已保存，下次发送时生效。','Preferences saved. They apply to your next message.'))
        }}/>
      </Suspense>}
      <footer className="flex shrink-0 items-center gap-1.5 px-3 chat-foot">
        <button className="permission-mode" aria-label={tr('查看权限与启动诊断','Permissions and startup checks')}
          onClick={()=>openPreferences('权限')} title={systemText(permissions.error || '') || [permissionMode.detail,ready && systemText(permissions.policy?.reason || ''),tr('点击查看权限与启动诊断','View permissions and startup checks')].filter(Boolean).join(' · ')}>
          {permissions.error ? tr('权限读取失败','Permissions unavailable') : permissionMode.label}
        </button>
        <Info size={13}/><span className="truncate" title={layoutBlocked || tr('引用包含选区预览。写入前请备份工作簿，工具写入通常无法用 Ctrl+Z 撤销。','References include a selection preview. Back up your workbook first. Ctrl+Z may not undo tool edits.')}>{hint}</span>
        <button className="export-logs" disabled={exporting || !isTauri()} onClick={exportLogs}
          title={tr('将执行日志另存为文件','Save a copy of the execution log')} aria-label={tr('导出日志','Export log')}>
          {exporting ? <LoaderCircle className="animate-spin" size={13}/> : <Download size={13}/>}{tr('导出日志','Export log')}
        </button>
      </footer>
      <AppInfo/>
      {notice && (
        <div className="notice flex items-center gap-3" role="alert">
          <span className="min-w-0 flex-1 break-words">{systemText(notice)}</span>
          <button onClick={() => setNotice('')} aria-label={tr('关闭提示','Dismiss message')}><X size={15} /></button>
        </div>
      )}
      </div>
    </main>
  )
}
