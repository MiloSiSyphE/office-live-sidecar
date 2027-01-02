import { describe, it, expect } from 'vitest'
import { chatNotice, cliConnectionIssue, newTurn, operationHistory, reviewIssues, parsePermission, toolLabel, updateTurn } from './chat'
import { setLocale } from './i18n'
const delta = (text:string) => ({ type:'stream_event', event:{ type:'content_block_delta', delta:{ type:'text_delta', text } } })
const done = { type:'result', subtype:'success', result:'第一行' }

describe('Claude stream-json', () => {
  it('orders overlapping COM calls by start and preserves scopes and missing results',()=>{
    const read = {seq:1,tool:'read_range',mutating:false,phase:'started' as const,sheet:'明细',range:'A1'}
    const write = {seq:2,tool:'write_range',mutating:true,phase:'started' as const,sheet:'汇总',range:'C2:C5'}
    const history = operationHistory([
      {...write,seq:3,callSeq:2,phase:'failed',range:undefined},
      {...read,seq:4,callSeq:1,phase:'succeeded'},
      write,read,{...write,seq:5,callSeq:5},
    ])
    expect(history.map(row=>[row.seq,row.phase,row.range])).toEqual([
      [1,'succeeded','A1'],[2,'failed','C2:C5'],[5,'started','C2:C5'],
    ])
    expect(toolLabel('write_range')).toBe('写入单元格')
    expect(toolLabel('mcp__excel-live__write_range')).toBe('写入单元格')
    expect(toolLabel('other_tool')).toBe('other_tool')
  })
  it('deduplicates deltas, assistant and final result without exposing private blocks', () => {
    let t = updateTurn(newTurn('问题'),delta('第一'))
    expect(t.partial).toBe('第一')
    t = updateTurn(t,delta('行'))
    t = updateTurn(t,{ type:'assistant',message:{ content:[{type:'thinking',thinking:'不可见'},{type:'text',text:'第一行'}] } })
    expect(updateTurn(t,done)).toMatchObject({text:'第一行',partial:'',state:'done'})
    expect(JSON.stringify(t)).not.toContain('不可见')
  })
  it('merges tool lifecycle by id and never infers success without a tool result', () => {
    const tool = {type:'tool_use', id:'1',name:'mcp__excel-live__read_range'}
    let t = updateTurn(newTurn('问题'),{type:'stream_event',event:{type:'content_block_start',content_block:tool}})
    t = updateTurn(t,{type:'assistant',message:{content:[{...tool,input:{sheet:'明细',range:'A1'}},{...tool,id:'2'}]}})
    expect(t.tools).toHaveLength(2)
    expect(t.tools[0]?.scope).toBe('明细!A1')
    t = updateTurn(t,{type:'user',message:{content:[{type:'tool_result',tool_use_id:'1',is_error:true,content:'忙'}]}})
    expect(updateTurn(t,done).tools.map(x=>x.state)).toEqual(['failed','unknown'])
  })
  it('handles interrupt, failure and stale events', () => {
    const t = updateTurn(newTurn('问题'),delta('已分析'))
    const stopped = updateTurn(t,{type:'result',is_error:true},true)
    expect(stopped).toMatchObject({state:'stopped',text:'已分析'})
    expect(updateTurn(stopped,done)).toBe(stopped)
    expect(updateTurn(t,{type:'result',errors:['登录失效'],subtype:'error_during_execution'}).error).toBe('登录失效')
  })
  it('only interprets AskUserQuestion as a questionnaire', () => {
    const request = {subtype:'can_use_tool',tool_name:'AskUserQuestion',input:{questions:[{question:'要按月吗？'}]}}
    const packet = {type:'control_request',request_id:'q',request}
    expect(parsePermission(packet)?.questions).toHaveLength(1)
    expect(parsePermission({...packet,request:{...request,tool_name:'Write'}})?.questions).toHaveLength(0)
    expect(parsePermission({type:'control_response'})).toBeNull()
  })
})


describe('report verification',()=>{
  const name='mcp__excel-live__verify_report'
  const input={sheet:'汇总',chart_name:'趋势',range:'A2:E13',expected_series:['净成交额']}
  const header='Expected one matching value-column header for 净成交额, found 0.'
  function verify(t:ReturnType<typeof newTurn>,id:string,args:object,result:unknown,isError=false) {
    t=updateTurn(t,{type:'assistant',message:{content:[{type:'tool_use',name,id,input:args}]}})
    return updateTurn(t,{type:'user',message:{content:[{type:'tool_result',tool_use_id:id,is_error:isError,
      content:[{type:'text',text:typeof result==='string'?result:JSON.stringify(result)}]}]}})
  }
  it('hides a corrected argument failure from final review and retains the trace',()=>{
    let t=verify(newTurn('复核净成交额'),'1',input,header,true)
    t=verify(t,'2',{...input,range:'A1:E13'},{ok:true,chartVerified:true})
    expect(t.tools.map(tool=>tool.state)).toEqual(['failed','done'])
    expect(reviewIssues(t.tools)).toEqual([])
  })
  it('clears structured header errors after a corrected range but retains independent findings',()=>{
    const approved={ok:true,chartVerified:true}
    let t=verify(newTurn('核对'),'header',input,{ok:false,errors:[header]})
    t=verify(t,'mixed',input,{ok:false,errors:[header,'D13 broken formula reference']})
    t=verify(t,'other-series',{...input,range:'A1:E13',expected_series:['销售额']},approved)
    expect(reviewIssues(t.tools).map(tool=>tool.id)).toEqual(['header','mixed'])
    t=verify(t,'fixed',{...input,range:'A1:E13'},approved)
    expect(reviewIssues(t.tools).map(tool=>tool.id)).toEqual(['mixed'])
  })
  it('keeps findings for other charts, unchecked series, formulas, and explicit failures',()=>{
    let t=verify(newTurn('核对'),'1',{...input,formula_columns:['净成交额']},{ok:false,errors:[header]})
    t=verify(t,'2',{...input,chart_name:'其他图'},{ok:true,chartVerified:true})
    t=verify(t,'3',input,{ok:true,chartVerified:false})
    expect(reviewIssues(t.tools).map(tool=>tool.id)).toEqual(['1'])
    expect(chatNotice(t.tools[0]!.error!)).toContain('找不到列名「净成交额」')
    expect(chatNotice('在数据区域的表头中找到了 2 个「金额」，需要恰好一个。')).toContain('出现了 2 次')
  })
  const wrongChart='Expected one drawing named 旧趋势, found 0. Check list_charts and assign a unique name.'
  const wrongTarget={...input,chart_name:'旧趋势',formula_columns:['净成交额']}
  const corrected={...wrongTarget,chart_name:'趋势'}
  const verified={ok:true,chartVerified:true}
  it('clears a failed chart lookup after a verified chart-name correction on the same report',()=>{
    const t=verify(newTurn('核对'),'lookup',wrongTarget,wrongChart,true)
    const retry=verify(t,'retry',{...corrected,range:'$a$2:$e$13',chart_sheet:'汇总'},verified)
    expect(reviewIssues(retry.tools)).toEqual([])
    expect(retry.tools[0]).toMatchObject({state:'failed',error:wrongChart})
  })
  it('keeps long chart-name diagnostics bounded and localizable',()=>{
    const longName='旧趋势'.repeat(110)
    const t=verify(newTurn('核对'),'lookup',{...wrongTarget,chart_name:longName},wrongChart.replace('旧趋势',longName),true)
    const error=t.tools[0]!.error!
    expect(error.length).toBeLessThanOrEqual(300)
    expect(chatNotice(error)).toMatch(/^未找到名为「旧趋势.+…」的图表/)
    expect(reviewIssues(verify(t,'retry',corrected,verified).tools)).toEqual([])
  })
  it('clears a structured lookup failure but keeps mixed findings',()=>{
    let t=verify(newTurn('核对'),'lookup',wrongTarget,{ok:false,errors:[wrongChart]})
    t=verify(t,'mixed',wrongTarget,{ok:false,errors:[wrongChart,'D13 broken formula reference']})
    t=verify(t,'retry',corrected,verified)
    expect(reviewIssues(t.tools).map(tool=>tool.id)).toEqual(['mixed'])
  })
  it.each([
    ['another report sheet',{sheet:'明细',chart_sheet:'汇总'},verified],
    ['a sheet with a distinct spaced name',{sheet:' 汇总',chart_sheet:'汇总'},verified],
    ['another report range',{range:'A1:E13'},verified],
    ['another chart sheet',{chart_sheet:'图集'},verified],
    ['another series',{expected_series:['销售额']},verified],
    ['fewer formula columns',{formula_columns:[]},verified],
    ['no chart name',{chart_name:undefined},verified],
    ['an unchecked chart',{},{ok:true,chartVerified:false}],
    ['a failed retry',{},{ok:false,chartVerified:true,errors:['D13 broken formula reference']}],
  ] as const)('keeps the lookup failure after %s',(_scenario,args,result)=>{
    const t=verify(newTurn('核对'),'lookup',wrongTarget,wrongChart,true)
    const retry=verify(t,'retry',{...corrected,...args},result)
    expect(reviewIssues(retry.tools).map(tool=>tool.id)).toContain('lookup')
  })
  it('explains missing and duplicate chart matches in the current language',()=>{
    const duplicate=wrongChart.replace('found 0','found 2')
    expect(chatNotice(wrongChart)).toBe('未找到名为「旧趋势」的图表（找到 0 个）。请核对图表名称。')
    expect(chatNotice(duplicate)).toContain('找到 2 个名为「旧趋势」的绘图对象')
    setLocale('en')
    try {
      expect(chatNotice(wrongChart)).toBe('No chart named “旧趋势” was found. Check the chart name.')
      expect(chatNotice(duplicate)).toContain('Found 2 drawing objects named “旧趋势”')
    } finally { setLocale('zh-CN') }
  })
  it.each([
    ['Expected 2 chart series, found 1.','实际有 1 个','The chart has 1 series'],
    ['Series 1 has an unexpected point count. Check filters or hidden rows.','数据点数量不符','Check filters or hidden rows'],
    ['Series 2 does not match the expected header, categories and source column E.','E 列的预期不符','values from column E'],
    ['D2:D13 contains blank or hard-coded cells. Expected formulas in every row.','D2:D13 中有空白','Some cells in D2:D13 are blank'],
    ['D13 broken formula reference','D13 的公式引用已失效','formula in D13 contains a broken reference'],
    ['Supply headers and data rows for formula_columns.','表头和至少一行数据','Include the header and at least one data row'],
    ['Excel calculation is pending. Recheck after calculation finishes.','请等计算完成','Recheck after calculation finishes'],
  ])('localizes report diagnostics for %s',(message,zh,en)=>{
    expect(chatNotice(message)).toContain(zh)
    setLocale('en')
    try { expect(chatNotice(message)).toContain(en) }
    finally { setLocale('zh-CN') }
  })
  it('only keeps the safe part of CLI diagnostics',()=>{
    const issue=cliConnectionIssue('Not logged in · Please run /login, secret=opaque')
    expect(issue?.message).toContain('重新连接')
    expect(issue?.detail).toBe('Not logged in · Please run /login')
    expect(cliConnectionIssue('未找到本机 Claude Code')?.message).toContain('claude --version')
  })
})
