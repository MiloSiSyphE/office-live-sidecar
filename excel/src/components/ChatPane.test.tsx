import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it, vi } from 'vitest'
import type { Pinned } from '../references'
import type { Binding, ExcelSelection, Status } from '../selection'
import { ChatPane, submitVerifiedDraft } from './ChatPane'

const binding:Binding={bindingId:'a'.repeat(32),workbookId:'b'.repeat(64),name:'Fixture.xlsx',
  path:'Fixture.xlsx',targetHwnd:'91',excelPid:123,kind:'copy',valid:true,copyAccess:false}
const selection:ExcelSelection={bindingId:binding.bindingId,workbookId:binding.workbookId,targetHwnd:binding.targetHwnd,
  workbook:binding.name,sheet:'Fixture',address:'A1',rows:1,cols:1,preview:[['Header']]}
const status:Status={binding,selection,excel:true,watch:true,watchError:null,docked:false,pinned:false,dockError:null}
const references:Pinned[]=[{selection,role:'source',alias:''}]
const noop=()=>{}

describe('chat composer references',()=>{
  it('renders the current selection in the bottom composer before the input',()=>{
    const html=renderToStaticMarkup(<ChatPane ref={null} editing={false} binding={binding} available selection={selection}
      status={status} attachSelection={noop} onReady={noop} onRunning={noop} onRewound={noop} notify={noop}
      reset={noop} importing={false} hideReport={noop}/>)
    expect(html).toMatch(/class="composer".*class="selection".*class="mention-field"><textarea/)
  })

  it('clears references after the verified snapshot is accepted',async()=>{
    const refs={verify:vi.fn().mockResolvedValue(references),setRows:vi.fn()}
    const submit=vi.fn(async (snapshot:Pinned[])=>{
      expect(snapshot).toBe(references)
      expect(refs.setRows).not.toHaveBeenCalled()
      return true
    })
    await expect(submitVerifiedDraft(refs,submit)).resolves.toBe(true)
    expect(refs.verify).toHaveBeenCalledWith(true)
    expect(refs.setRows).toHaveBeenCalledExactlyOnceWith([])
  })

  it('keeps references when verification blocks or the send fails',async()=>{
    const refs={verify:vi.fn().mockResolvedValueOnce(null).mockResolvedValueOnce(references),setRows:vi.fn()}
    const submit=vi.fn().mockResolvedValue(false)
    await expect(submitVerifiedDraft(refs,submit)).resolves.toBe(false)
    expect(submit).not.toHaveBeenCalled()
    await expect(submitVerifiedDraft(refs,submit)).resolves.toBe(false)
    expect(submit).toHaveBeenCalledExactlyOnceWith(references)
    expect(refs.setRows).not.toHaveBeenCalled()
  })
})
