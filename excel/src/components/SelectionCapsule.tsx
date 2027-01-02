import { tr, systemText } from '../i18n'
import { useState } from 'react'
import { ChevronDown, ChevronUp, RefreshCw, ScanLine } from 'lucide-react'
import { editingNotice, excelBusy, chartPart, columnLabel, objectKinds, previewOrigin, reference, type ExcelSelection, type Status } from '../selection'
import { objectIcon, ObjectPreview } from './ObjectPreview'

interface Props {
  status: Status
  canAttach: boolean
  retry?: () => void
  attach: () => void
}

export function Preview({ selection, id='selection-preview' }: { selection: ExcelSelection; id?:string }) {
  const origin = previewOrigin(selection.address)
  const rows = selection.preview.slice(0, 3)
  const width = Math.min(4, Math.max(0, ...rows.map(row => row.length)))
  if (!width || !origin) return null
  const columns = Array.from({ length: width }, (_, i) => i)
  return (
    <div id={id} className="preview overflow-hidden rounded-md">
      <table className="w-full table-fixed border-collapse" aria-label={tr('选区左上角预览','Preview of the top left of the selection')}>
        <thead>
          <tr>
            <th aria-label={tr('行号','Row number')} style={{ width: Math.max(28, 10 + String(origin.row + rows.length - 1).length * 7) }} />
            {columns.map(i => <th key={i} scope="col">{columnLabel(origin.col + i)}</th>)}
          </tr>
        </thead>
        <tbody>
          {rows.map((row, j) => (
            <tr key={j}>
              <th scope="row">{origin.row + j}</th>
              {columns.map(i => {
                const text = String(row[i] ?? '')
                return <td key={i} className="truncate" title={text}>{text}</td>
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  )
}

export function SelectionCapsule({ status, canAttach, attach, retry }: Props) {
  const [expanded, setExpanded] = useState(false)
  const s = status.watchError ? null : status.selection
  const ref = reference(s)
  const object = ref && s?.object || null
  const Icon = object ? objectIcon[object.kind] : ScanLine
  const available = !!object || !!s?.preview?.[0]?.length && !!previewOrigin(s.address)
  const hint = !status.watch ? tr('请重新连接 Excel 监听器','Reconnect the Excel watcher')
    : !status.excel ? tr('请打开 Excel 工作簿','Open an Excel workbook')
    : s && !ref ? tr('无法引用此名称或地址','Cannot reference this name or address') : tr('请在 Excel 中选择单元格或对象','Select cells or an object in Excel')
  return (
    <section className="selection" aria-label={tr('当前选区','Current selection')}>
      {status.watchError ? (
        <div className="watch-message flex items-center gap-2 rounded-lg px-2.5 py-2 text-xs" role="status">
          <span className="line-clamp-2 min-w-0 flex-1 break-words select-text" title={systemText(status.watchError)}>
            {systemText(excelBusy(status.watchError) ? editingNotice : status.watchError)}
          </span>
          <button type="button" disabled={!retry} onClick={retry} aria-label={tr('重新连接 Excel','Reconnect to Excel')}
            className="flex shrink-0 items-center gap-1 font-semibold"><RefreshCw size={14} />{tr('重试','Retry')}</button>
        </div>
      ) : (
        <button type="button" className="capsule flex w-full items-center gap-2"
          title={ref ? (canAttach ? tr('添加引用 '+ref+'，可连续追加','Add '+ref+' to references. You can add more.') : tr('等待 Claude Code 启动','Waiting for Claude Code')) : hint}
          aria-label={ref ? tr('添加引用','Add reference') : hint} aria-keyshortcuts="Alt+L"
          disabled={!canAttach || !ref} onClick={attach} data-empty={!ref}>
          <Icon size={17} className="shrink-0" />
          <span className="truncate text-left text-[13px] font-semibold">{ref ?? hint}</span>
          {ref && s && (
            <span className="dimensions shrink-0 text-xs tabular-nums">
              {s.areas?.length ? s.areas.length+tr(' 处区域',' areas') : object ? chartPart(object) || s.address || objectKinds[object.kind] : (/[;,]/.test(s.address) ? tr('首区 ','First area ') : '')+s.rows+' × '+s.cols}
            </span>
          )}
          <span className="ml-auto flex shrink-0 items-center gap-1">
            <span className="add-reference">{tr('添加引用','Add')}</span><kbd>Alt+L</kbd>
          </span>
        </button>
      )}
      <div className="flex min-h-6 items-center justify-between text-xs">
        <button className="flex items-center gap-1" type="button" disabled={!available}
          aria-expanded={available && expanded} aria-controls="selection-preview"
          onClick={() => setExpanded(prev => !prev)}>
          {object ? objectKinds[object.kind] + tr('预览',' preview') : tr('选区预览','Selection preview')}{expanded ? <ChevronUp size={13} /> : <ChevronDown size={13} />}
        </button>
        <span className="explicit-hint">{tr('仅发送主动添加的引用','Only added references are sent')}</span>
      </div>
      {s && expanded && available && (object ? <ObjectPreview object={object} selection={s}/> : <Preview selection={s} />)}
    </section>
  )
}
