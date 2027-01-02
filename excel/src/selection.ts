import { tr } from './i18n'
export const objectKinds = {
  get chart(){return tr('图表','Chart')},
  get pivotChart(){return tr('透视图','PivotChart')},
  get pivotTable(){return tr('数据透视表','PivotTable')},
  get table(){return tr('结构化表','Table')},
  get shape(){return tr('形状','Shape')},
  get slicer(){return tr('切片器','Slicer')},
  get chartSheet(){return tr('图表工作表','Chart sheet')},
} as const

export interface ExcelObject {
  kind: keyof typeof objectKinds
  name: string
  title?: string
  range?: string
  chartType?: number
  series?: { name:string; points?:number; formula?:string; index?:number }[]
  seriesCount?: number
  pivotName?: string
  rowFields?: string[]
  columnFields?: string[]
  dataFields?: string[]
  pageFields?: string[]
  source?: string
  part?: string
  seriesIndex?: number
  pointIndex?: number
  shapeType?: number
  selectedItems?: string[]
  [key:string]: unknown
}

export interface ExcelSelection {
  event?: 'selection_changed'
  bindingId?:string
  targetHwnd?: string
  workbookId?: string
  sheetId?: string
  areas?: ExcelSelection[]
  workbook: string
  sheet: string
  address: string
  rows: number
  cols: number
  preview: (string | number | boolean | null)[][]
  object?: ExcelObject | null
}

export interface Candidate {
  targetHwnd:string
  excelPid:number
  name:string
  path:string
}

export interface Binding extends Candidate {
  bindingId:string
  workbookId:string
  kind:'copy'|'original'
  valid:boolean
  copyAccess:boolean
  reason?:string
}

export interface Status {
  binding:Binding|null
  excel: boolean
  watch: boolean
  watchError: string | null
  docked: boolean
  pinned: boolean
  dockError: string | null
  selection: ExcelSelection | null
}

// A reference carries the target only. Metadata, cell values and control
// characters must never be interpreted as keystrokes.
export function reference(selection: ExcelSelection | null): string | null {
  if (!selection?.sheet?.trim()) return null
  const o = selection.object
  if (o && (!Object.hasOwn(objectKinds,o.kind) || !o.name?.trim())) return null
  const target = o ? o.kind+'['+o.name.replaceAll(']',']]')+']' : selection.address
  if (!target?.trim() || /[\p{Cc}\p{Zl}\p{Zp}]/u.test(selection.sheet + target)) return null
  const name = /[\s'!]/u.test(selection.sheet)
    ? "'" + selection.sheet.replaceAll("'", "''") + "'"
    : selection.sheet
  return '@' + name + '!' + target
}

export function chartPart(o: ExcelObject) {
  const parts = []
  if (o.seriesIndex) parts.push(tr('系列 ','Series ')+o.seriesIndex)
  else if (o.part==='series') parts.push(tr('系列待核实','Unverified series'))
  if (o.pointIndex) parts.push(tr('点 ','Point ')+o.pointIndex)
  else if (o.part==='point') parts.push(tr('数据点待核实','Unverified point'))
  return parts.join(' · ')
}

export function citation(s: ExcelSelection | null) {
  const ref = reference(s)
  const part = s?.object && (chartPart(s.object) || s.address)
  return ref && part ? ref+' · '+part : ref
}

export function previewOrigin(address: string) {
  // The bridge samples the first area. Excel can shorten whole columns
  // (B:D) and whole rows (3:5) rather than reporting both corner cells.
  const first = address.split(/[:,;]/, 1)[0]!.replaceAll('$', '')
  if (/^\d+$/.test(first)) return { col: 1, row: Number(first) }
  const match = /^([A-Z]+)(\d+)?$/i.exec(first)
  if (!match) return null
  const col = Array.from(match[1]!.toUpperCase())
    .reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0)
  return { col, row: Number(match[2] ?? 1) }
}

export function columnLabel(col: number) {
  let result = ''
  while (col > 0) {
    col--
    result = String.fromCharCode(65 + col % 26) + result
    col = Math.floor(col / 26)
  }
  return result
}

export function excelBusy(message:string|null|undefined) {
  return !!message && /(?:RPC_E_CALL_REJECTED|RPC_E_SERVERCALL_RETRYLATER|0x800(?:10001|1010a|ac472)|正在编辑|编辑模式|Excel 暂时繁忙)/i.test(message)
}
export const editingNotice='Excel 正在编辑或忙碌。结束编辑后自动恢复，引用和草稿已保留。'
