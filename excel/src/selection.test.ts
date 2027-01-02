import { describe, expect, it } from 'vitest'
import { citation, columnLabel, objectKinds, previewOrigin, reference, type ExcelObject } from './selection'
import { applySample, defaultPreferences, numberPattern } from './preferences'
import { formatTasks, objectTasks } from './object-tasks'

const selection = {
  workbook: '客户.xlsx', sheet: '销售明细', address: 'B2:E15',
  rows: 14, cols: 4, preview: [['不应注入终端']],
}

describe('Excel references', () => {
  it('prefers objects over cells, even when address is empty', () => {
    for (const kind of Object.keys(objectKinds) as ExcelObject['kind'][]) {
      const object = {kind,name:'A]B'}
      expect(reference({...selection, object})).toBe('@销售明细!'+kind+'[A]]B]')
      expect(reference({...selection, sheet:"O\'Brien", address:'',object})).toBe("@'O''Brien'!"+kind+'[A]]B]')
    }
  })
  it('keeps chart point metadata outside the terminal reference', () => {
    const s = {...selection, object:{kind:'chart' as const,name:'趋势',seriesIndex:2,pointIndex:5}}
    expect(reference(s)).toBe('@销售明细!chart[趋势]')
    expect(citation(s)).toBe('@销售明细!chart[趋势] · 系列 2 · 点 5')
    for (const name of [' ', 'a\x1b[200~', 'a\rb']) expect(reference({...s,object:{...s.object,name}})).toBeNull()
  })
  it('distinguishes a cell inside a pivot and incomplete chart point hits', () => {
    const s = {...selection, object:{kind:'pivotTable' as const,name:'按月汇总'}}
    expect(citation(s)).toBe('@销售明细!pivotTable[按月汇总] · B2:E15')
    const point = {kind:'pivotChart' as const,name:'透视图',part:'point',seriesIndex:4}
    expect(citation({...selection,object:point})).toContain('数据点待核实')
    expect(objectTasks(point)[2]?.[0]).toBe('突出选中数据点')
  })
  it('preserves the original object and asks for confirmation only when needed', () => {
    for(const kind of Object.keys(objectKinds) as ExcelObject['kind'][]) {
      const tasks = objectTasks({kind,name:'测试'})
      expect(tasks[0]?.[1]).toBe('只读')
      for(const [,mode,prompt] of tasks) if(mode==='写入') {
        expect(prompt).toContain('可能丢失数据')
        expect(prompt).not.toContain('等我明确确认后再原地修改')
        expect(prompt).toContain('不要删除、重建或新增替代对象')
      }
    }
  })
  it('only cites coordinates, quoted for names with spaces or apostrophes', () => {
    expect(reference(selection)).toBe('@销售明细!B2:E15')
    expect(reference({ ...selection, sheet: "John's Q3" })).toBe("@'John''s Q3'!B2:E15")
    expect(reference(null)).toBeNull()
  })
  it('does not turn a sheet or address into terminal commands', () => {
    expect(reference({ ...selection, sheet: 'a\r\nb' })).toBeNull()
    expect(reference({ ...selection, address: 'A1\x1b[200~' })).toBeNull()
  })
  it('uses actual worksheet coordinates in preview headers', () => {
    expect(previewOrigin('$AZ$100:$BB$210')).toEqual({ col: 52, row: 100 })
    expect(columnLabel(53)).toBe('BA')
    expect(columnLabel(16384)).toBe('XFD')
  })
  it('handles whole rows, whole columns and multi-area previews', () => {
    expect(previewOrigin('$AA:$AZ')).toEqual({ col: 27, row: 1 })
    expect(previewOrigin('3:5')).toEqual({ col: 1, row: 3 })
    expect(previewOrigin('C3,D4')).toEqual({ col: 3, row: 3 })
  })
})

describe('Format task scope', () => {
  it('requires an anchor and avoids applying cell styles to other objects', () => {
    expect(formatTasks(null)).toEqual([])
    expect(formatTasks({...selection, address:''})).toEqual([])
    expect(formatTasks({...selection, object:{kind:'shape',name:'文本框'}})).toEqual([])
    const tasks = formatTasks(selection)
    expect(tasks.map(([label])=>label)).toEqual(['检查格式差异','统一表格样式','统一数字与日期','条件格式高亮','整理对齐与间距'])
    expect(tasks[2]?.[2]).toContain('yyyy-mm-dd')
    for (const [,mode,prompt] of tasks) if(mode==='写入') {
      expect(prompt).not.toContain('等我确认后再原地修改')
      expect(prompt).toContain('原地修改')
      expect(prompt).toContain('保留数据、公式')
    }
  })
  it('adopts only selected sample fields and keeps independent number settings',()=>{
    const stale={...defaultPreferences,headerColor:'#FDFDFD',bodyFont:'Arial',notes:'保留说明'}
    expect(applySample(stale,{percentDecimals:0,dateFormat:'yyyy-mm'})).toEqual({...stale,percentDecimals:0,dateFormat:'yyyy-mm'})
    const sample=applySample(stale,{headerBold:false,netColor:'#111111'})
    expect(sample).toEqual({...defaultPreferences,style:'custom',notes:'保留说明',headerBold:false,netColor:'#111111'})
    expect(applySample(sample,{bodyFont:'Verdana'})).toEqual({...sample,bodyFont:'Verdana'})
    expect(applySample({...sample,style:'preserve'},{amountDecimals:0}).style).toBe('preserve')
  })
  it('uses selected number precision including zero, dates and autofit',()=>{
    expect(numberPattern(2,2)).toContain('0.00%')
    expect(numberPattern(0,4)).toContain('#,##0，计数用 #,##0，按小数存储的比例用 0.0000%')
    const tasks=formatTasks(selection,{...defaultPreferences,autofit:true,amountDecimals:3,percentDecimals:0,dateFormat:'yyyy/mm/dd'})
    expect(tasks[1]?.[2]).toContain('自动调整列宽和行高')
    expect(tasks[2]?.[2]).toContain('#,##0.000')
    expect(tasks[2]?.[2]).toContain('比例用 0%')
    expect(tasks[2]?.[2]).toContain('yyyy/mm/dd')
  })
  it('keeps existing colors and type when preserve is selected',()=>{
    const p={...defaultPreferences,style:'preserve' as const,dateFormat:'preserve' as const,bodyFont:'Comic Sans'}
    const tasks=[...formatTasks(selection,p),...formatTasks({...selection,object:{kind:'chart',name:'销售额'}},p)]
    const prompts=tasks.map(([, ,text])=>text).join(' ')
    expect(prompts).not.toMatch(/#[0-9a-f]{6}|Comic Sans|yyyy-mm-dd/i)
    expect(prompts).toContain('保留现有日期格式')
    expect(prompts).toContain('保留所有系列的现有配色')
  })
  it('uses adopted table and chart styles without including unrelated notes',()=>{
    const p={...defaultPreferences,style:'custom' as const,headerColor:'#802020',headerTextColor:'#FAFAE0',
      headerSize:16,headerBold:false,headerFont:'微软雅黑',bodyFont:'Arial',bodySize:12,
      primaryColor:'#224466',refundColor:'#AABBCC',netColor:'#FA1010',notes:'自定义说明'}
    const title=formatTasks(selection,p)[1]?.[2]
    for(const key of ['#802020','#FAFAE0','16 磅','不加粗','微软雅黑','Arial','12 磅']) expect(title).toContain(key)
    expect(title).not.toContain('自定义说明')
    const chart=formatTasks({...selection,object:{kind:'chart',name:'趋势'}},p)[1]?.[2]
    for (const color of ['#224466','#AABBCC','#FA1010']) expect(chart).toContain(color)
  })
  it('limits chart style changes to the referenced chart', () => {
    for (const kind of ['chart','chartSheet','pivotChart'] as const) {
      const tasks = formatTasks({...selection, address:'', object:{kind,name:'趋势图'}})
      expect(tasks.map(([label])=>label)).toEqual(['检查图表格式','统一图表样式'])
      expect(tasks[1]?.[2]).toContain('不重建图表')
    }
  })
})
