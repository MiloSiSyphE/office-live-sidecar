// Optional UI smoke. Run npm run build first. Uses stock Windows Edge or
// CHROMIUM_PATH. Only this test supplies a simulated Tauri IPC transport.
import assert from 'node:assert/strict'
import { access, readFile } from 'node:fs/promises'
import { join } from 'node:path'
import { chromium } from 'playwright-core'

const dist = process.env.UI_DIST_DIR || 'dist'
await access(join(dist,'index.html'))
const { app } = JSON.parse(await readFile('src-tauri/tauri.conf.json', 'utf8'))
const browser = await chromium.launch(process.env.CHROMIUM_PATH
  ? { executablePath: process.env.CHROMIUM_PATH }
  : { channel: 'msedge' })

try {
  const page = await browser.newPage({ viewport: { width: 420, height: 760 } })
  const errors = []
  page.setDefaultTimeout(9000)
  const screenshot = async name => {
    if (process.env.UI_SCREEN_DIR) await page.screenshot({ animations:'disabled',path:join(process.env.UI_SCREEN_DIR,name+'.png') })
  }
  page.on('pageerror', error => errors.push(error.message))
  // No localhost server and no external requests.
  await page.route('**/*', route => {
    const url = new URL(route.request().url())
    if (url.host !== 'sidecar.test') return route.abort()
    if (url.pathname === '/') return route.fulfill({
      path: join(dist,'index.html'), headers: { 'Content-Security-Policy': app.security.csp },
    })
    if (/^\/assets\/[\w.-]+$/.test(url.pathname)) return route.fulfill({ path: join(dist,url.pathname) })
    return route.abort()
  })
  await page.addInitScript(() => {
    const callbacks = [], events = {}
    window.isTauri = true
    window.calls = []
    Object.defineProperty(navigator,'clipboard',{value:{ writeText:async text=>{window.copied=text} }})
    window.emitTest = (name, payload) => callbacks[events[name]]({ event: name, payload })
    window.state = {
      excel: true, watch: true, watchError: null, docked: true, pinned: false,
      dockError:null,
      binding:{name:'季度销售分析.xlsx',path:'C:\\Lab\\季度销售分析.xlsx',excelPid:111,targetHwnd:'91',workbookId:'1'.repeat(64),
        bindingId:'a'.repeat(32),kind:'original',valid:true,copyAccess:false},
      selection: {
        event: 'selection_changed', bindingId:'a'.repeat(32),targetHwnd:'91', workbookId:'1'.repeat(64),sheetId:'Sheet1',workbook: '季度销售分析.xlsx', sheet: '销售明细',
        address: 'B2:E15', rows: 14, cols: 4, preview: [['大区','品类','订单数','销售额'],['华东','电子产品','128','38,400'],['华南','家居用品','95','22,800']],
      },
    }
    window.unbound=true
    window.candidates=[
      {name:'季度销售分析.xlsx',path:'C:\\Lab\\季度销售分析.xlsx',excelPid:111,targetHwnd:'91'},
      {name:'季度销售分析.xlsx',path:'C:\\Lab2\\季度销售分析.xlsx',excelPid:222,targetHwnd:'92'},
      {name:'直播.xlsx',path:'C:\\Lab\\直播.xlsx',excelPid:111,targetHwnd:'101'},
    ]
    const failAnchor=(candidate,retryId)=>{
      window.retryTicket={candidate,retryId,message:'Excel 已打开，但固定失败。注册工作簿身份失败（register · 0x80070057）。'}
      throw structuredClone(window.retryTicket)
    }
    window.policy = {autoMode:true,regularExcel:true,always:[],session:[],effectiveMode:'unknown',model:'',cliVersion:'2.1.358',reason:''}
    window.prefs = {
      placement:'smart',formulas:'dynamic',references:'confirmed',style:'slate',
      headerColor:'#22324B',headerTextColor:'#FFFFFF',headerFont:'',headerSize:11,headerBold:true,bodyFont:'',bodySize:10,
      primaryColor:'#365ACB',refundColor:'#D97936',netColor:'#293550',
      amountDecimals:2,percentDecimals:2,dateFormat:'yyyy-mm-dd',autofit:false,notes:'',
    }
    window.__TAURI_INTERNALS__ = {
      metadata:{currentWindow:{label:'main'},currentWebview:{label:'main'}},
      transformCallback: cb => callbacks.push(cb) - 1,
      unregisterCallback: id => delete callbacks[id],
      invoke: async (cmd, args = {}) => {
        const { output, ...rest } = args
        calls.push([cmd, rest])
        // Relay only the ticket. Production owns the failed Excel instance.
        // Here we continue the mock's successful reply without a new import.
        let resuming=false
        if (cmd==='dismiss_binding_retry') {
          if (args.retryId===window.retryTicket?.retryId) window.retryTicket=null
          return
        }
        if (cmd==='retry_workbook_binding') {
          if (!window.retryTicket || args.retryId!==window.retryTicket.retryId) throw '工作簿重试已失效。'
          if (window.expiredRetry) throw '工作簿窗口已关闭。请重新选择。'
          const {candidate}=window.retryTicket
          window.retryTicket=null
          if (window.repeatFailure) failAnchor(candidate,'ticket-two')
          resuming=true
          cmd=candidate.kind==='copy'?'import_excel':'connect_workbook'
          args={candidate}
        }
        switch (cmd) {
          case 'plugin:event|listen': events[args.event] = args.handler; return args.handler
          case 'get_status': return unbound ? {...state,binding:null,selection:null,watch:false,excel:false} : structuredClone(state)
          case 'list_workbooks': return structuredClone(candidates)
          case 'connect_workbook': {
            if (window.rejectConnect) throw '候选工作簿已经变化，请刷新后重新选择。'
            const {candidate}=args
            if (window.failOriginal && !resuming) failAnchor({...candidate,kind:'original'},'original-ticket')
            const bindingId=unbound ? 'a'.repeat(32) : 'd'.repeat(32)
            window.unbound=false
            state.binding={...candidate,bindingId,workbookId:'1'.repeat(64),kind:'original',copyAccess:false,valid:true}
            state.excel=true
            state.watch=true
            state.selection={...state.selection,workbook:candidate.name,workbookId:state.binding.workbookId,bindingId,targetHwnd:candidate.targetHwnd}
            emitTest('status',structuredClone(state))
            return {bindingId,...candidate,sheets:1,formulas:12,tables:3,pivots:0,charts:0,issues:0,partial:false,findings:[]}
          }
          case 'set_copy_access':
            if (window.rejectAccess) throw '此授权仅限当前副本。'
            if(args.bindingId!==state.binding.bindingId || state.binding.kind!=='copy') throw '绑定错误'
            state.binding.copyAccess=args.enabled
            emitTest('status',structuredClone(state))
            return structuredClone(state)
          case 'get_permission_policy': return structuredClone(policy)
          case 'save_permission_policy':
            if (window.rejectPolicy) throw '权限文件只读。'
            Object.assign(policy,args)
            emitTest('permission_status',structuredClone(policy))
            return structuredClone(policy)
          case 'check_references':return args.selections.map(item=>window.fakeBusy
            ? {state:'busy',reason:'0x800AC472'}
            : window.missingObject && item.object?.name===window.missingObject ? {state:'invalid',reason:'图表已删除或重命名。'} : {state:'valid',reason:'',selection:{
              ...item,...(window.livePreviews?.[item.address] ? {preview:window.livePreviews[item.address]} : {}),
              ...(window.fakeMismatch ? {bindingId:'x'.repeat(32)} : {})}})
          case 'chat_permission':
            if (args.allow && ['session','always'].includes(args.scope)) {
              policy[args.scope].push(args.requestId==='r4'?'read_range':'format_range')
              emitTest('permission_status',structuredClone(policy))
            }
            break
          case 'get_excel_preferences':
          case 'preview_excel_preferences':
          case 'save_excel_preferences': {
            if (cmd==='get_excel_preferences' && window.prefBroken) throw '偏好文件已损坏。'
            if (cmd==='save_excel_preferences') {
              if (window.prefDeny) throw '写入被拒绝。'
              window.prefs = structuredClone(args.preferences)
            }
            const p=args.preferences ?? window.prefs
            return {preferences:structuredClone(p), path:'C:\\Users\\Milo\\AppData\\Local\\com.milosisyphe.excellive\\Excel_Preferences.md',
              markdown:'# Excel 操作偏好\n\n- 结果位置　'+(p.placement==='in_place'?'优先在目标表原位处理。':'新报表用新工作表。')+
                '\n- 显示格式　金额 '+p.amountDecimals+' 位小数，百分比 '+p.percentDecimals+' 位小数。\n\n## 补充偏好\n\n'+p.notes}
          }
          case 'sample_excel_style':
            if (!window.sample) throw '请选择含有表头的区域或图表。'
            return structuredClone(window.sample)
          case 'last_import': return window.lastReport ?? null
          case 'retry_diagnosis':
            if (window.rejectDiagnosis) throw '原工作副本已关闭。'
            return structuredClone(window.completeReport)
          case 'import_excel': {
            if(window.importSample) {
              const count=window.importSample==='hidden' ? [2,1] : [0,0]
              const name=window.importSample==='hidden' ? 'HiddenRegression.xlsx':'CBT_Live_Raw.xlsx'
              const bindingId=window.importSample==='hidden' ? 'c1dfb75789504646b11e0128d5e39833':'fe5f880ce6e748209f7f133cee2db32b'
              const path='C:\\Workspace\\'+name
              if(window.failCopy && !resuming) failAnchor({name,path,kind:'copy',targetHwnd:'120334',excelPid:13484},'ticket-one')
              window.unbound=false
              state.binding={...state.binding,bindingId,name,path,kind:'copy',targetHwnd:'120334',excelPid:13484,
                workbookId:'5'.repeat(64),copyAccess:false}
              state.selection={...state.selection,bindingId,targetHwnd:state.binding.targetHwnd,workbook:name,workbookId:state.binding.workbookId,
                sheet:'Raw',sheetId:'Sheet1',address:'A1:L145',rows:145,cols:12,
                preview:[['场次ID','开播日期','周次','卖家ID'],['LS0001','46301','W01','S01'],['LS0002','46304','W01','S01']]}
              emitTest('status',structuredClone(state))
              // v0.7.0 report.jsonl: findings provides only one sample per
              // kind, while visibility.hiddenSpans includes both 5 and 9.
              const visibility=['rows','columns'].map((axis,i)=>({sheet:'Raw',axis,address:i?'A:L':'1:145',unknown:[],
                hiddenSpans:count[i]?(i?['C:C']:['5:5','9:9']):[],hiddenCount:count[i],knownHidden:count[i],errors:[],probes:i?12:145}))
              const findings=count[0] ? [{sheet:'Raw',address:'5:5',kind:'hidden_rows'},{sheet:'Raw',address:'C:C',kind:'hidden_columns'}]:[]
              window.completeReport={bindingId,name,path,visibility,sheets:1,formulas:0,tables:0,pivots:0,charts:0,issues:count[0]+count[1],partial:false,findings}
              return structuredClone(completeReport)
            }
            if(args.path===null) return null
            emitTest('import_progress','已复制工作簿，正在检查公式…')
            await new Promise(resolve=>{window.finishImport=resolve})
            state.dockError=null
            state.binding={...state.binding,bindingId:'b'.repeat(32),kind:'copy',targetHwnd:'91',excelPid:138,path:'C:\\Workspace\\'+state.selection.workbook}
            state.selection={...state.selection,bindingId:state.binding.bindingId}
            emitTest('status',structuredClone(state))
            window.completeReport={bindingId:state.binding.bindingId,name:state.selection.workbook,path:'C:\\Workspace\\'+state.selection.workbook,targetHwnd:'91',
              sheets:7,formulas:1285,tables:4,pivots:2,charts:3,issues:2,partial:false,findings:[
                {sheet:'销售明细',address:'E19',kind:'cell_error'},
                {sheet:'季度汇总',address:'G7',kind:'possible_hardcoded_override'},
              ]}
            const visible=[
              {sheet:'Raw',axis:'rows',address:'1:145',hiddenCount:0,knownHidden:0,unknown:[],probes:1,errors:[]},
              {sheet:'Raw',axis:'columns',address:'A:L',hiddenCount:0,knownHidden:0,unknown:[],probes:1,errors:[]},
            ]
            window.completeReport.visibility=visible
            return {...window.completeReport,partial:true,visibility:visible.map(v=>({...v,hiddenCount:null,unknown:[v.address],
              probes:5,errors:[{address:v.address,method:'Hidden',rows:145,cols:12,code:'0x800A03EC'}]})),failures:[
              ...['隐藏行','隐藏列'].map(item=>({sheet:'Raw',item,reason:'无法读取（0x800A03EC）',code:'0x800A03EC'})),
              {sheet:'销售明细',item:'外部链接',reason:'Excel 暂时繁忙',code:'0x80010001'},
            ]}
          }
          case 'export_logs':
            if(window.logFail) throw '无法写入该位置。'
            return window.logPath ?? null
          case 'set_pinned': state.pinned = args.enabled; break
          case 'set_docked': case 'snap_layout':
            if (window.dockReject) throw 'Excel 正在编辑单元格。'
            state.docked = cmd==='snap_layout' || args.enabled
            state.dockError = null
            break
          case 'chat_stop':
            if (state.binding.copyAccess) {
              state.binding.copyAccess=false
              emitTest('status',structuredClone(state))
            }
            break
          case 'chat_start': {
            if (args.bindingId!==state.binding.bindingId) throw '当前会话绑定错误'
            if (window.missingCli) throw '未找到本机 Claude Code; path=private'
            let index = 0
            window.sendChat = message => callbacks[output.id]({message,index:index++})
            window.chatTest = data => sendChat({event:'data',data})
            return 12
          }
          case 'chat_send':
            if(window.rejectSend) throw '发送被拒绝'
            break
          case 'rewind_preview':
            if(window.previewError) throw '缺少写入前快照。'
            return structuredClone(window.preview)
          case 'chat_rewind': {
            let index = 0
            const next = message => callbacks[output.id]({message,index:index++})
            next({event:'data',data:{type:'system',subtype:'init',model:'新会话 '+(args.id+1)}})
            if (window.rejectRewind) throw '工作簿已切换。'
            window.priorChat = window.sendChat
            priorChat({event:'exit',code:0})
            window.sendChat = next
            state.binding.copyAccess=false
            if (preview.hasSnapshot) {
              // Same filename, different owner. The host may emit the new
              // binding before the RPC reply and the watcher may start later.
              state.binding={name:state.binding.name,path:'C:\\Lab\\recovered-123\\'+state.binding.name,
                targetHwnd:'191',excelPid:486,bindingId:'e'.repeat(32),workbookId:'7'.repeat(64),
                kind:'copy',copyAccess:false,valid:true}
              state.selection=null
              state.watch=false
              window.lastReport={...state.binding,event:'anchored',sheets:3,formulas:20,
                tables:1,pivots:0,charts:0,issues:0,partial:false,findings:[]}
              window.completeReport=structuredClone(lastReport)
              emitTest('status',structuredClone(state))
              return {id:args.id+1,workbookRestored:true,restoredPath:lastReport.path,
                backupPath:'C:\\Lab\\before.xlsx',status:structuredClone(state),report:structuredClone(lastReport)}
            }
            emitTest('status',structuredClone(state))
            return {id:args.id+1,workbookRestored:false}
          }
          case 'chat_interrupt': chatTest({ type:'result', is_error:true }); break

        }
      },
    }
  })
  await page.goto('https://sidecar.test')
  const button = name => page.getByRole('button', { name, exact: true })
  const showSelectionPreview = async () => {
    const toggle = page.locator('.composer .selection button[aria-controls=selection-preview]')
    if (await toggle.getAttribute('aria-expanded')==='false') await toggle.click()
  }
  const input = page.getByRole('textbox',{name:'提问'})
  const chat = data=>page.evaluate(value=>chatTest(value),data)
  const calls = name=>page.evaluate(n=>window.calls.filter(([cmd])=>cmd===n).map(([,args])=>args),name)
  // The contact stays outside the scroll area, including while a workbook is pinned.
  const checkContact = async () => {
    const stamp=page.locator('.side-pane > .app-info')
    assert.equal(await page.title(),'Excel CC Sidecar')
    assert.equal(app.windows[0].title,'Excel CC Sidecar')
    assert.equal(await page.locator('meta[name="author"]').count(),0)
    assert.equal(await stamp.locator('.app-contact').textContent(),await page.locator('html').getAttribute('lang')==='en' ? 'Contact: Milo Zhuang' : 'Contact：Milo Zhuang')
    assert.equal(await page.locator('.app-info').count(),1)
    assert(await stamp.evaluate(el=>{
      const name=el.querySelector('strong').getBoundingClientRect()
      const bar=el.getBoundingClientRect()
      const buttons=document.querySelector('.chat-foot').getBoundingClientRect()
      return el.scrollWidth<=el.clientWidth+1 && bar.top>=buttons.bottom-1 &&
        Math.abs(bar.bottom-innerHeight)<=1 && name.right<=innerWidth && innerWidth-name.right<20 &&
        name.left>el.querySelector('.app-version').getBoundingClientRect().right && name.height>0 &&
        el.contains(document.elementFromPoint(name.x+name.width/2,name.y+name.height/2))
    }), 'Contact must stay visible in the lower right, clear of the controls')
  }
  await button('选择 Excel 文件').waitFor()
  const chineseGuide=page.getByRole('list',{name:'三步上手'})
  const englishGuide=page.getByRole('list',{name:'Get started in three steps'})
  assert.equal(await chineseGuide.locator('li').count(),3)
  assert.match(await chineseGuide.innerText(),/添加引用.*Alt\+L/)
  await checkContact()
  for (const width of [280,320,420]) {
    await page.setViewportSize({width,height:300})
    await checkContact()
  }
  await page.setViewportSize({width:420,height:760})
  assert.equal(await page.locator('html').getAttribute('lang'),'zh-CN')
  await button('Switch to English').click()
  await checkContact()
  await button('Choose an Excel file').waitFor()
  await page.reload()
  await button('Choose an Excel file').waitFor()
  assert.equal(await englishGuide.locator('li').count(),3)
  assert.match(await englishGuide.innerText(),/Add reference.*Alt\+L/)
  assert.equal(await page.locator('html').getAttribute('lang'),'en')
  await screenshot('welcome-en')
  await button('Connect to an open workbook').click()
  assert.equal(await page.getByText('季度销售分析.xlsx',{exact:true}).first().innerText(),'季度销售分析.xlsx')
  await button('Cancel').click()
  await page.evaluate(()=>{window.importSample='hidden';window.failCopy=true})
  await button('Choose an Excel file').click()
  await button('Retry existing copy').waitFor()
  await page.getByText('Excel opened, but pinning failed',{exact:true}).waitFor()
  assert.deepEqual(await calls('import_excel'),[{path:null,english:true}])
  await page.getByText('View path and error').click()
  await page.getByText(/Workbook registration failed .register · 0x80070057/).waitFor()
  await screenshot('binding-retry-en')
  await button('Retry existing copy').click()
  await page.getByText('Raw · Hidden rows 2 · Hidden columns 1').waitFor()
  assert.equal(await englishGuide.locator('li').count(),3)
  assert.match(await englishGuide.innerText(),/imported working copy.*Rewind/)
  const englishInput=page.getByRole('textbox',{name:'Ask Claude'})
  await page.getByRole('button',{name:/Explore workbook/}).click()
  assert.match(await englishInput.inputValue(),/Describe this workbook/)
  assert.equal((await calls('chat_send')).length,0)
  await englishInput.fill('')
  await page.getByText('Raw!9:9').waitFor()
  await showSelectionPreview()
  await page.getByText('场次ID',{exact:true}).waitFor()
  await button('Add reference').waitFor()
  await button('Recheck').click()
  await screenshot('hidden-report-en')
  await button('Manage copy permissions').click()
  await page.getByRole('checkbox',{name:'Allow Excel edits on this copy for this chat'}).check()
  await button('Done').click()
  await button('Manage copy permissions').filter({hasText:'Allowed for chat'}).waitFor()
  await button('Review flagged items').click()
  assert((await page.locator('.composer textarea').inputValue()).includes('Read only.'))
  await page.locator('.composer textarea').fill('Keep this draft · 原始草稿')
  await page.evaluate(()=>emitTest('selection_changed',{...state.selection,sheet:'隐藏行',address:'',preview:[],
    object:{kind:'chart',name:'图表',title:'每周净额',chartType:4,seriesIndex:1,pointIndex:9,series:[{name:'净成交额',points:12}]}}))
  await page.getByText('@隐藏行!chart[图表]',{exact:true}).waitFor()
  await page.getByText('Series 1 · Point 9',{exact:true}).waitFor()
  await page.getByText('净成交额 · 12 points',{exact:true}).waitFor()
  await page.getByText('Line · 1 series',{exact:true}).waitFor()
  await screenshot('chart-preview-en')
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  await button('Excel preferences').click()
  const localeDialog=page.getByRole('dialog')
  assert.equal(await localeDialog.locator('.app-contact').textContent(),'Contact: Milo Zhuang')
  await localeDialog.getByRole('textbox',{name:'Additional preferences'}).fill('English and 中文')
  await localeDialog.getByRole('button',{name:'切换为中文'}).click()
  assert.equal(await localeDialog.getByRole('textbox',{name:'补充偏好'}).inputValue(),'English and 中文')
  await localeDialog.getByRole('button',{name:'Switch to English'}).click()
  assert.equal(await localeDialog.getByRole('textbox',{name:'Additional preferences'}).inputValue(),'English and 中文')
  await screenshot('preferences-en')
  await localeDialog.getByRole('button',{name:'Cancel',exact:true}).click()
  for (const width of [280,320,360,420,460]) {
    await page.setViewportSize({width,height:760})
    await checkContact()
    for(const selector of ['.toolbar','.binding-strip','.selection','.chat-foot']) {
      assert(await page.locator(selector).evaluate(el=>el.scrollWidth<=el.clientWidth+1),selector+' overflow at '+width)
    }
    if(width===320) await screenshot('narrow-en')
  }
  await page.setViewportSize({width:420,height:760})
  const starts=(await calls('chat_start')).length
  await button('切换为中文').click()
  await button('管理副本权限').filter({hasText:'本次已放行'}).waitFor()
  assert.equal(await input.inputValue(),'Keep this draft · 原始草稿')
  assert.equal((await calls('chat_start')).length,starts)
  await page.reload()
  await button('选择 Excel 文件').waitFor()
  assert.equal((await calls('chat_start')).length,0)
  assert.equal(await input.count(),0)
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  assert.equal(await page.locator('.capsule').count(),0)
  await screenshot('import-welcome')
  await button('选择 Excel 文件').click()
  assert.deepEqual((await calls('import_excel'))[0],{path:null,english:false})
  await page.setViewportSize({width:1280,height:760})
  const wideGuide=page.locator('.unbound > .welcome-guide')
  await wideGuide.waitFor()
  const pickRect = await page.locator('.workspace-start').getByRole('button',{name:'选择 Excel 文件'}).boundingBox()
  const helpRect = await wideGuide.getByText('选中数据，再提问').boundingBox()
  assert(pickRect.x+pickRect.width < helpRect.x)
  await checkContact()
  await screenshot('workspace-start')
  await page.setViewportSize({width:420,height:760})
  await button('连接已打开的工作簿').click()
  await page.getByRole('radio').first().waitFor()
  assert.equal(await page.getByRole('radio').count(),3)
  assert(await button('连接原件').isDisabled())
  await screenshot('pick-workbook')
  await button('刷新').click()
  await page.getByRole('radio').first().check()
  await page.evaluate(()=>{window.failOriginal=true})
  await button('连接原件').click()
  await button('重试固定所选原件').waitFor()
  assert.equal((await calls('chat_start')).length,0)
  assert.equal(await page.locator('.binding-summary').count(),0)
  await button('重试固定所选原件').click()
  assert.deepEqual((await calls('retry_workbook_binding')).at(-1),{retryId:'original-ticket'})
  await page.evaluate(()=>{window.failOriginal=false})
  await button('收起诊断').click()
  await button('查看固定工作簿').click()
  await page.getByText('C:\\Lab\\季度销售分析.xlsx',{exact:true}).waitFor()
  const copyConsent=page.getByRole('checkbox',{name:'本次会话放行此副本的 Excel 操作'})
  assert(await copyConsent.isDisabled())
  await button('完成').click()
  assert.equal(await page.getByRole('switch').count(),0)
  assert.equal(await button('切换到终端').count(),0)
  await page.getByText('已连接').waitFor()
  assert(await button('回退上轮').isDisabled())
  await showSelectionPreview()
  await page.getByText('华东').waitFor()
  await checkContact()
  await screenshot('pinned-zh')
  await button('暂停贴合').waitFor()
  await button('重新贴合').waitFor()
  const gear=button('Excel 操作偏好')
  const prefsDialog=page.getByRole('dialog',{name:'Excel 操作偏好'})
  const control=name=>prefsDialog.getByRole('button',{name,exact:true})
  const setting=name=>prefsDialog.getByRole(
    /^(结果位置|计算方式|引用规则|样式方案|金额精度|百分比精度|日期格式|表头字号|正文字号)$/.test(name)?'combobox':
      /^(采用|自动调整|表头加粗)/.test(name)?'checkbox':'textbox',{name,exact:true})
  const preferenceLayout = async()=>assert(await prefsDialog.evaluate(el=>
    el.scrollWidth<=el.clientWidth+1 && el.getBoundingClientRect().bottom<=innerHeight &&
    Array.from(el.querySelectorAll('.pref-page,.pref-root nav,.pref-end')).every(node=>node.scrollWidth<=node.clientWidth+1)))
  const modeButton = button('查看权限与启动诊断')
  assert.equal(await modeButton.innerText(),'模式待确认')
  await modeButton.click()
  await prefsDialog.locator('.app-contact').waitFor()
  assert.equal(await prefsDialog.locator('.app-contact').textContent(),'Contact：Milo Zhuang')
  const autoSwitch = prefsDialog.getByRole('checkbox',{name:'启动时请求 Auto Mode'})
  const regularSwitch = prefsDialog.getByRole('checkbox',{name:'自动允许常规 Excel 操作'})
  assert(await autoSwitch.isChecked())
  assert(await regularSwitch.isChecked())
  await page.evaluate(()=>{
    Object.assign(policy,{effectiveMode:'default',model:'example-model',reason:'当前模型不支持 Auto Mode。'})
    emitTest('permission_status',structuredClone(policy))
  })
  await prefsDialog.getByText('当前模型不支持 Auto Mode。').waitFor()
  assert.equal(await modeButton.innerText(),'默认模式')
  await screenshot('policy-default')
  await page.evaluate(()=>{window.rejectPolicy=true})
  await autoSwitch.click()
  await prefsDialog.getByText(/权限文件只读/).waitFor()
  assert(await autoSwitch.isChecked())
  await page.evaluate(()=>{window.rejectPolicy=false})
  await regularSwitch.uncheck()
  assert.equal((await calls('save_permission_policy')).at(-1).regularExcel,false)
  await control('关闭设置').click()
  await page.evaluate(()=>{
    Object.assign(policy,{effectiveMode:'auto',model:'example-model',reason:''})
    emitTest('permission_status',structuredClone(policy))
  })
  await modeButton.filter({hasText:'Auto'}).waitFor()
  const defaults = await page.evaluate(()=>window.prefs)
  await gear.click()
  await control('操作').waitFor()
  await preferenceLayout()
  await screenshot('preferences')
  await control('Markdown').click()
  await prefsDialog.getByText(/Excel_Preferences\.md/).waitFor()
  await prefsDialog.locator('pre').filter({hasText:'新报表用新工作表'}).waitFor()
  await control('操作').click()
  await setting('结果位置').selectOption('in_place')
  await setting('计算方式').selectOption('values')
  await setting('引用规则').selectOption('ask')
  await setting('补充偏好').fill('x'.repeat(2001))
  assert(await control('保存').isDisabled())
  await setting('补充偏好').fill('- 请在标题注明币种。')
  await control('格式').click()
  await setting('样式方案').selectOption('custom')
  await setting('表头底色').fill('#bad')
  assert(await control('保存').isDisabled())
  await setting('表头底色').fill('#112233')
  await setting('金额精度').selectOption('1')
  await setting('百分比精度').selectOption('0')
  await setting('日期格式').selectOption('yyyy-mm')
  await setting('自动调整列宽和行高').check()
  await setting('表头字体').fill('含|符号')
  assert(await control('保存').isDisabled())
  await setting('表头字体').fill('微软雅黑')
  await control('提取样式').click()
  const sampleStyle=control('从当前工作簿提取样式')
  await sampleStyle.click()
  await prefsDialog.getByText('请选择含有表头的区域或图表。').waitFor()
  await page.evaluate(()=>{window.sample={ok:true,kind:'range',rows:24,cols:7,sampled:168,
    suggested:{headerColor:'#263858',headerTextColor:'#FCF7EB',headerFont:'宋体',headerSize:14,headerBold:false,
      bodyFont:'Arial',bodySize:12,amountDecimals:3,percentDecimals:2,dateFormat:'yyyy/mm/dd'},warnings:['部分单元格样式不一致。']}})
  await sampleStyle.click()
  await setting('采用表头字体').uncheck()
  await setting('采用百分比精度').uncheck()
  await preferenceLayout()
  await screenshot('preferences-sample')
  await control('应用到草稿').click()
  assert.equal(await setting('表头字体').inputValue(),'微软雅黑')
  assert.equal(await setting('表头底色').inputValue(),'#263858')
  assert.equal(await setting('表头加粗').isChecked(),false)
  assert.equal(await setting('金额精度').inputValue(),'3')
  assert.equal(await setting('百分比精度').inputValue(),'0')
  assert.equal((await calls('save_excel_preferences')).length,0)
  await preferenceLayout()
  await screenshot('preferences-style')
  await control('提取样式').click()
  await page.evaluate(()=>{window.sample={ok:true,kind:'chart',rows:1,cols:2,sampled:2,
    suggested:{primaryColor:'#103C8C',refundColor:'#CF671C'},warnings:[]}})
  await sampleStyle.click()
  await setting('采用退款').uncheck()
  await setting('采用主指标').uncheck()
  assert(await control('应用到草稿').isDisabled())
  await setting('采用主指标').check()
  await screenshot('preferences-chart')
  await control('应用到草稿').click()
  assert.equal(await setting('主指标颜色').inputValue(),'#103C8C')
  assert.equal(await setting('退款颜色').inputValue(),defaults.refundColor)
  await control('Markdown').click()
  await prefsDialog.locator('pre').filter({hasText:'请在标题注明币种'}).waitFor()
  assert.equal((await calls('preview_excel_preferences')).at(-1).preferences.placement,'in_place')
  assert.deepEqual(await page.evaluate(()=>prefs),defaults)
  await screenshot('preferences-md')
  await page.evaluate(()=>{window.prefDeny=true})
  await control('保存').click()
  await prefsDialog.getByText(/写入被拒绝/).waitFor()
  assert.deepEqual(await page.evaluate(()=>prefs),defaults)
  await page.evaluate(()=>{window.prefDeny=false})
  await control('保存').click()
  await prefsDialog.waitFor({state:'hidden'})
  assert.equal((await calls('chat_send')).length,0)
  const saved = await page.evaluate(()=>prefs)
  assert.equal(saved.headerSize,14)
  assert.equal(saved.primaryColor,'#103C8C')
  assert.equal(saved.placement,'in_place')
  await button('关闭提示').click()
  await button('格式').click()
  await page.getByText('统一表格样式').click()
  assert.match(await input.inputValue(),/#263858.*微软雅黑.*14 磅.*不加粗.*Arial.*自动调整列宽和行高/)
  await input.fill('')
  await button('移除固定引用').click()
  await button('格式').click()
  await page.getByText('统一数字与日期').click()
  assert.match(await input.inputValue(),/#,##0\.000.*比例用 0%.*yyyy\/mm\/dd/)
  await input.fill('')
  await button('移除固定引用').click()
  await gear.click()
  await control('恢复默认').click()
  await control('取消').click()
  assert.deepEqual(await page.evaluate(()=>prefs),saved)
  await page.evaluate(()=>{window.prefBroken=true})
  await gear.click()
  await prefsDialog.getByText(/偏好文件已损坏/).waitFor()
  assert.equal(await control('保存').count(),0)
  await page.evaluate(()=>{window.prefBroken=false})
  await control('重试').click()
  await control('恢复默认').click()
  await control('保存').click()
  await prefsDialog.waitFor({state:'hidden'})
  assert.deepEqual(await page.evaluate(()=>prefs),defaults)
  await button('关闭提示').click()
  await button('导出日志').click()
  await page.getByText('已取消导出日志。').waitFor()
  await page.evaluate(()=>{window.logFail=true})
  await button('导出日志').click()
  await page.getByText('导出日志失败。无法写入该位置。').waitFor()
  await page.evaluate(()=>{window.logFail=false;window.logPath='C:\\Lab\\执行日志.jsonl'})
  await button('导出日志').click()
  await page.getByText('执行日志已保存到 C:\\Lab\\执行日志.jsonl').waitFor()
  assert.equal((await calls('export_logs')).length,3)
  await button('关闭提示').click()
  await input.fill('切换前保留草稿')
  await page.keyboard.press('Alt+l')
  await button('移除固定引用').waitFor()
  await button('连接工作簿').click()
  await page.getByRole('radio').nth(1).check()
  await button('取消').click()
  assert.equal(await input.inputValue(),'切换前保留草稿')
  await button('连接工作簿').click()
  await page.getByRole('radio').nth(1).check()
  await page.evaluate(()=>{window.rejectConnect=true})
  await button('连接原件').click()
  await page.getByText('候选工作簿已经变化，请刷新后重新选择。').waitFor()
  await button('取消').click()
  await page.evaluate(()=>{window.rejectConnect=false; window.oldChat=window.sendChat; window.oldState=structuredClone(state)})
  assert.equal(await input.inputValue(),'切换前保留草稿')
  assert(await button('移除固定引用').isEnabled())
  const drag = type=>page.evaluate(type=>emitTest('tauri://drag-'+type,{paths:['C:\\Lab\\source.xlsx'],position:{x:10,y:30}}),type)
  await drag('enter')
  await page.getByText('松开以导入工作簿副本').waitFor()
  await screenshot('import-drop')
  await drag('drop')
  await page.getByText('已复制工作簿，正在检查公式…').waitFor()
  assert(await button('导入工作簿').isDisabled())
  assert.equal((await calls('import_excel'))[1].path,'C:\\Lab\\source.xlsx')
  await page.setViewportSize({width:420,height:760})
  await page.evaluate(()=>finishImport())
  await page.getByText('已完成部分诊断').waitFor()
  assert.equal(await input.inputValue(),'')
  assert.equal(await page.locator('.reference-list').count(),0)
  await page.evaluate(()=>{
    emitTest('status',oldState)
    emitTest('attach_selection',oldState.binding.bindingId)
    emitTest('selection_changed',oldState.selection)
    oldChat({event:'data',data:{type:'control_request',request_id:'late',request:{tool_name:'Write',subtype:'can_use_tool'}}})
  })
  assert.equal(await page.locator('.approval').count(),0)
  assert.equal(await page.locator('.reference-list').count(),0)
  assert.equal(await page.locator('.binding-summary').count(),1)
  await page.locator('.book-type').filter({hasText:'副本'}).waitFor()
  await button('管理副本权限').click()
  await page.evaluate(()=>{window.rejectAccess=true})
  await copyConsent.click()
  await page.getByText('此授权仅限当前副本。').waitFor()
  assert(!await copyConsent.isChecked())
  await page.evaluate(()=>{window.rejectAccess=false})
  await copyConsent.check()
  assert.deepEqual((await calls('set_copy_access')).at(-1),{bindingId:'b'.repeat(32),enabled:true})
  await screenshot('copy-access-test')
  await button('完成').click()
  await button('管理副本权限').filter({hasText:'本次已放行'}).waitFor()
  await modeButton.click()
  await copyConsent.uncheck()
  await control('关闭设置').click()
  await page.getByText('销售明细 · 外部链接').waitFor()
  await page.getByText('Excel 暂时繁忙（0x80010001）').waitFor()
  await page.getByText('2 项未完成，统计仅覆盖已检查范围').waitFor()
  await page.getByText('Raw · 隐藏行 未知 · 隐藏列 未知').waitFor()
  const visibility=page.locator('.diagnostic-failures .visibility-sheet')
  await visibility.getByText('技术详情').click()
  assert.equal((await visibility.innerText()).match(/0x800A03EC/g).length,1)
  assert((await visibility.innerText()).includes('A:L'))
  await visibility.getByText('技术详情').click()
  await screenshot('diagnosis-failure')
  await page.evaluate(()=>{window.rejectDiagnosis=true})
  await button('重新诊断').click()
  await page.getByText(/重新诊断失败。原工作副本已关闭/).waitFor()
  await button('关闭导入错误').click()
  await page.evaluate(()=>{window.rejectDiagnosis=false})
  await button('重新诊断').click()
  await page.getByText('工作簿诊断完成').waitFor()
  assert.equal((await calls('retry_diagnosis')).length,2)
  assert.equal((await calls('import_excel')).length,2)
  await page.getByText('公式可能被覆盖').waitFor()
  await button('重新贴合').waitFor()
  for (const name of ['导入工作簿','暂停贴合','重新贴合','窗口置顶','导出日志']) assert(await button(name).isEnabled(),name)
  await page.getByText('Raw · 隐藏行 0 · 隐藏列 0').waitFor()
  await screenshot('import-report')
  await button('暂停贴合').click()
  await button('贴合').waitFor()
  await button('贴合').click()
  await button('暂停贴合').waitFor()
  assert.deepEqual(await calls('set_docked'),[false,true].map(enabled=>({bindingId:'b'.repeat(32),enabled})))
  await page.evaluate(()=>{state.dockError='无法调整工作簿窗口。';emitTest('status',state)})
  await page.getByText('无法调整工作簿窗口。').waitFor()
  await screenshot('dock-error')
  await button('关闭窗口提示').click()
  await page.evaluate(()=>emitTest('status',state))
  assert.equal(await page.locator('.dock-error').count(),0)
  await page.evaluate(()=>{window.dockReject=true})
  await button('重新贴合').click()
  await page.getByText('Excel 正在编辑单元格。').waitFor()
  await page.evaluate(()=>{window.dockReject=false})
  await button('重新贴合').click()
  await page.locator('.dock-error').waitFor({state:'hidden'})
  assert.deepEqual(await calls('snap_layout'),Array(2).fill({bindingId:'b'.repeat(32)}))
  await page.evaluate(()=>emitTest('selection_changed',{...state.selection,targetHwnd:'99'}))
  assert(await button('分析待检查项').isEnabled())
  assert(await button('重新诊断').isEnabled())
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  await button('分析待检查项').click()
  assert.match(await input.inputValue(),/E19/)
  assert.equal((await calls('chat_send')).length,0)
  await input.fill('')
  await button('查看导入诊断').click()
  await button('收起诊断').click()
  await button('导入工作簿').click()
  assert.equal((await calls('import_excel'))[2].path,null)
  assert.deepEqual((await calls('chat_start')).map(c=>c.bindingId),['a'.repeat(32),'b'.repeat(32)])
  await screenshot('chat-home')
  assert.equal(await chineseGuide.locator('li').count(),3)
  assert.match(await chineseGuide.innerText(),/工作副本.*回退上轮/)
  await page.getByRole('button',{name:/梳理工作簿/}).click()
  assert.match(await input.inputValue(),/请梳理当前工作簿/)
  await input.fill('')
  for (const width of [360,400,440]) {
    await page.setViewportSize({width,height:605})
    assert(await page.locator('.compose-actions').evaluate(el=>{
      const buttons=[...el.querySelectorAll('button')].map(b=>b.getBoundingClientRect())
      return el.scrollWidth<=el.clientWidth+1 && buttons.every(b=>Math.abs(b.y+b.height/2-buttons[0].y-buttons[0].height/2)<=1 && b.right<=innerWidth)
    }), 'Composer actions must fit on one row at '+width)
    await checkContact()
  }
  await page.setViewportSize({width:420,height:760})
  assert.equal(await page.locator('.compose-actions').getByRole('button',{name:'VBA 宏'}).count(),0)
  await button('Excel 操作').click()
  await page.getByRole('dialog').getByRole('button',{name:'VBA 宏',exact:true}).click()
  await page.getByText('运行指定宏').waitFor()
  await screenshot('chat-vba')
  for (const [mode,title] of [['只读','检查权限并列出模块'],['只读','查看模块源码'],['写入','创建标准模块'],['写入','更新已有模块'],['运行','运行指定宏']]) {
    assert((await page.getByText(title).innerText()).includes(mode))
  }
  await page.getByText('运行指定宏').click()
  assert.match(await input.inputValue(),/运行它/)
  await input.fill('')
  await button('图表').click()
  await page.getByText('原生透视图').click()
  assert.match(await input.inputValue(),/PivotChart/)
  await input.fill('')
  await button('数据透视表').click()
  await page.getByText('新建数据透视表').click()
  assert.match(await input.inputValue(),/透视表/)
  assert.equal((await calls('chat_send')).length,0)
  await page.locator('.capsule').click()
  await button('移除固定引用').click()
  await page.keyboard.press('Alt+l')
  await page.locator('.draft-reference').filter({hasText:'@销售明细!B2:E15'}).waitFor()
  assert(await page.locator('.composer > .selection + .ref-area + .mention-field').count())
  await input.fill('这份明细里有哪些字段？')
  await page.evaluate(()=>emitTest('selection_changed',{...state.selection,targetHwnd:'92',workbook:'另一份.xlsx'}))
  assert(await button('发送').isEnabled())
  assert.equal(await page.getByText(/另一份.xlsx/).count(),0)
  assert.equal((await calls('chat_send')).length,0)
  await page.evaluate(()=>emitTest('selection_changed',{...state.selection,address:'D7',rows:1,cols:1,preview:[['95']]}))
  await page.getByText('@销售明细!D7',{exact:true}).waitFor()
  await input.press('Enter')
  await button('停止生成').waitFor()
  await page.getByText('本轮仅操作固定工作簿').waitFor()
  for(const name of ['暂停贴合','重新贴合','导入工作簿','格式','新对话','连接工作簿']) {
    assert(await button(name).isDisabled(),name)
  }
  assert(await button('导出日志').isEnabled())
  await drag('enter')
  await page.locator('.drop-overlay').filter({hasText:'请等本轮结束'}).waitFor()
  await drag('drop')
  await page.locator('.notice').filter({hasText:'请等本轮结束'}).waitFor()
  assert.equal((await calls('import_excel')).length,3)
  await button('关闭提示').click()
  assert.equal((await calls('chat_lock')).length,5) // Two format drafts and three explicit references.
  assert.equal((await calls('chat_send'))[0].locked,false)
  assert.equal((await calls('chat_send'))[0].selection,null)
  assert.equal((await calls('chat_send'))[0].mode,'auto')
  assert.equal((await calls('chat_send'))[0].references[0].selection.address,'B2:E15')
  assert.equal((await calls('chat_send'))[0].references[0].selection.targetHwnd,'91')
  assert(await page.locator('.composer > .selection + .mention-field').count())
  assert.equal(await page.locator('.reference-list li').count(),0)
  await page.getByText('正在思考').waitFor()
  await chat({type:'assistant',message:{content:[{type:'tool_use',id:'tool1',name:'mcp__excel-live__read_range',input:{sheet:'销售明细',range:'B2:E15'}}]}})
  await page.getByText('正在执行').waitFor()
  await chat({type:'control_request',request_id:'r1',request:{sidecarScope:'remember',subtype:'can_use_tool',tool_name:'mcp__excel-live__read_range',input:{sheet:'销售明细',range:'B2:E15'}}})
  await button('允许一次').waitFor()
  await page.getByText('等待授权').waitFor()
  await page.getByText('允许读取单元格？').waitFor()
  await page.getByText('销售明细!B2:E15',{exact:true}).waitFor()
  assert(!await page.locator('.approval pre').isVisible())
  await page.getByText('查看工具名与原始参数').click()
  assert(await page.locator('.approval pre').isVisible())
  await page.getByText('查看工具名与原始参数').click()
  assert(await button('本次会话允许').isEnabled())
  assert(await button('始终允许此类操作').isEnabled())
  await page.setViewportSize({width:280,height:560})
  assert(await page.locator('.approval').evaluate(el=>el.scrollWidth<=el.clientWidth+1))
  const approvalFits = ()=>page.locator('.approval').evaluate(el=>{
    const rect=el.getBoundingClientRect()
    const actions=el.querySelector('.approval-actions').getBoundingClientRect()
    return actions.top>=rect.top && actions.right<=rect.right && actions.bottom<=rect.bottom && actions.bottom<=innerHeight
  })
  assert(await approvalFits())
  await screenshot('permission-narrow')
  await page.getByText('查看工具名与原始参数').click()
  assert(await approvalFits())
  await page.getByText('查看工具名与原始参数').click()
  await page.setViewportSize({width:420,height:760})
  assert(await button('回退上轮').isDisabled())
  assert(await button('停止').isEnabled())
  assert(await button('导出日志').isEnabled())
  assert(await button('暂停贴合').isDisabled())
  await screenshot('chat-permission')
  await button('允许一次').click()
  assert.equal((await calls('chat_permission'))[0].requestId,'r1')
  assert.equal((await calls('chat_permission'))[0].allow,true)
  assert.equal((await calls('chat_permission'))[0].scope,'once')
  await page.getByText('正在执行').waitFor()
  await chat({type:'user',message:{content:[{type:'tool_result',tool_use_id:'tool1',content:'private values'}]}})
  await chat({type:'stream_event',event:{type:'content_block_delta',delta:{type:'text_delta',text:'明细共包含'}}})
  await page.getByText('明细共包含',{exact:true}).waitFor()
  await page.getByText('正在生成回答').waitFor()
  const answer = '明细共包含 **4 个字段**，其中 2 个维度、2 个指标。\n\n| 类型 | 字段 |\n| --- | --- |\n| 维度 | 大区、品类 |\n| 指标 | 订单数、销售额 |'
  await chat({type:'assistant',message:{content:[{type:'text',text:answer}]}})
  await chat({type:'result',subtype:'success',result:answer})
  await button('复制回答').waitFor()
  assert(await button('暂停贴合').isEnabled())
  assert(await button('导入工作簿').isEnabled())
  await button('暂停贴合').click()
  await button('贴合').waitFor()
  await page.locator('.progress-detail summary').click()
  await page.getByText('读取单元格 销售明细!B2:E15').waitFor()
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  await page.locator('.answer-table').waitFor()
  assert.equal(await page.getByText('private values').count(),0)
  await screenshot('chat-answer')
  await button('复制回答').click()
  assert.equal(await page.evaluate(()=>window.copied),answer)
  await button('引用追问').click()
  // An accepted turn leaves the next draft empty.
  assert.equal(await page.locator('.reference-list li').count(),0)
  await input.fill('接下来按月吗？')
  await button('发送').click()
  await button('停止生成').waitFor()
  assert(await button('贴合').isDisabled())
  await gear.click()
  await control('保存').waitFor()
  assert(await control('保存').isDisabled())
  await control('提取样式').click()
  assert(await sampleStyle.isDisabled())
  await control('取消').click()
  assert.equal((await calls('chat_send'))[1].locked,false)
  assert.equal((await calls('chat_send'))[1].selection,null)
  assert.match((await calls('chat_send'))[1].text,/引用先前回答/)
  await chat({type:'control_request',request_id:'r2',request:{subtype:'can_use_tool',tool_name:'AskUserQuestion',input:{questions:[{question:'如何分组？',options:[{label:'按月'}]}]}}})
  await page.getByText('等待你回答').waitFor()
  await page.getByText('按月',{exact:true}).click()
  await button('提交回答').click()
  assert.deepEqual((await calls('chat_permission'))[1].answers,{'如何分组？':'按月'})
  await chat({type:'control_request',request_id:'r3',request:{subtype:'can_use_tool',tool_name:'Write',input:{}}})
  await button('拒绝').click()
  assert.equal((await calls('chat_permission'))[2].allow,false)
  const requestTool=(id,tool,input,sidecarScope)=>chat({type:'control_request',request_id:id,request:{
    subtype:'can_use_tool',tool_name:'mcp__excel-live__'+tool,input,sidecarScope}})
  await requestTool('r4','read_range',{sheet:'销售明细',range:'B2:E15'},'remember')
  await button('本次会话允许').click()
  assert.equal((await calls('chat_permission')).at(-1).scope,'session')
  await requestTool('r5','format_range',{sheet:'销售明细',range:'B2:E15'},'remember')
  await button('始终允许此类操作').click()
  assert.equal((await calls('chat_permission')).at(-1).scope,'always')
  await requestTool('r6','vba_run_macro',{macro_name:'模块1.汇总'},'once')
  await page.getByText('允许执行 VBA 宏？').waitFor()
  assert.equal(await button('本次会话允许').count(),0)
  assert.equal(await button('始终允许此类操作').count(),0)
  await screenshot('permission-vba')
  await button('拒绝').click()
  assert.equal((await calls('chat_permission')).at(-1).scope,'once')
  await button('停止生成').click()
  await page.getByText('已停止。已完成的写入不会回滚。').waitFor()
  await modeButton.click()
  await prefsDialog.getByText('实际模式 · Auto Mode 已生效').waitFor()
  assert(!await regularSwitch.isChecked())
  await screenshot('permissions')
  await control('撤销本次会话允许读取单元格').click()
  assert.deepEqual((await calls('save_permission_policy')).at(-1).session,[])
  await control('撤销始终允许设置格式').click()
  assert.deepEqual((await calls('save_permission_policy')).at(-1).always,[])
  await control('恢复默认权限').click()
  assert(await regularSwitch.isChecked())
  await control('关闭设置').click()
  assert(await button('贴合').isEnabled())
  await button('重新贴合').click()
  await button('暂停贴合').waitFor()
  await button('新对话').click()
  await button('确认继续').click()
  await page.getByText('想从这张表里了解什么？').waitFor()
  assert.equal((await calls('chat_stop')).length,2)
  await page.setViewportSize({width:280,height:560})
  await screenshot('chat-narrow')
  for (const width of [280,320,350,380,400,410,420,450,460,540]) {
    await page.setViewportSize({width,height:680})
    const layout = await page.evaluate(() => {
      const rect = selector=>document.querySelector(selector).getBoundingClientRect()
      return [rect('.compose-actions .send').right <= innerWidth,
        Math.abs(rect('.compose-actions .send').y - rect('.excel-actions').y) <= 3,
        rect('.toolbar button[aria-label="重新贴合"]').right <= innerWidth &&
        rect('.toolbar .preferences-open').right <= innerWidth,
        rect('.binding-summary strong').width > 35]
    })
    assert.deepEqual(layout,[true,true,true,true],'width '+width)
    if (width===320) await screenshot('docked-narrow')
    await gear.click()
    await control('操作').waitFor()
    await preferenceLayout()
    if (width===320) await screenshot('preferences-narrow')
    await control('权限').click()
    await preferenceLayout()
    if (width===280) await screenshot('permissions-narrow')
    await control('格式').click()
    await setting('样式方案').selectOption('custom')
    await preferenceLayout()
    if (width===280) await screenshot('preferences-style-narrow')
    await control('提取样式').click()
    await sampleStyle.click()
    await control('应用到草稿').waitFor()
    await preferenceLayout()
    await control('Markdown').click()
    await prefsDialog.locator('pre').waitFor()
    await preferenceLayout()
    await control('取消').click()
  }
  await page.setViewportSize({width:420,height:760})
  await button('格式').click()
  await page.getByText('检查格式差异').waitFor()
  await screenshot('format-range')
  await page.getByText('统一表格样式').click()
  await page.locator('.draft-reference').filter({hasText:'@销售明细!B2:E15'}).waitFor()
  assert.match(await input.inputValue(),/22324B/)
  assert.equal((await calls('chat_send')).length,2)
  await input.fill('')
  await button('移除固定引用').click()
  await button('图表').click()
  await page.getByText('圆环图').click()
  assert.match(await input.inputValue(),/一个非负数值系列/)
  assert.match(await input.inputValue(),/series_names.*单指标只传一个系列.*verify_report.*expected_series/)
  await input.fill('')
  assert(await page.evaluate(()=>document.querySelector('.composer').scrollWidth <= innerWidth))
  await page.setViewportSize({width:420,height:760})
  const selectObject = async object => {
    await page.evaluate(value=>emitTest('selection_changed',{
      ...state.selection, address:'', preview:[], rows:0,cols:0,object:value,
    }),object)
    await page.locator('.capsule').filter({hasText:'!'+object.kind+'['+object.name+']'}).waitFor()
  }
  const chartObject = {kind:'chart', name:'季度趋势', title:'销售额与目标', chartType:4,
    series:[{name:'本年销售额',points:12},{name:'目标销售额',points:12}],seriesIndex:1,pointIndex:5}
  const pivot = {kind:'pivotTable', name:'透视表1',range:'G2:M20',rowFields:['大区','品类'],columnFields:['季度'],dataFields:['销售额求和']}
  for(const [kind,action] of [['table','调整表格样式'],['shape','修改文字'],['slicer','更改筛选项'],
    ['pivotChart','调整图表样式'],['chartSheet','调整数据系列']]){
    await selectObject({kind,name:'对象一'})
    await page.getByText(action,{exact:true}).waitFor()
  }
  await selectObject(pivot)
  await showSelectionPreview()
  await page.getByText('大区、品类').waitFor()
  await screenshot('object-pivot')
  await button('Excel 操作').click()
  await page.getByRole('dialog').getByText('调整行列字段').waitFor()
  await screenshot('object-actions')
  await button('关闭').click()
  await selectObject(chartObject)
  await page.getByText('追溯选中数据点').waitFor()
  await screenshot('object-chart')
  await button('格式').click()
  await page.getByText('检查图表格式').waitFor()
  await screenshot('format-chart')
  await page.getByText('统一图表样式').click()
  await page.locator('.draft-reference').filter({hasText:'@销售明细!chart[季度趋势]'}).waitFor()
  assert.match(await input.inputValue(),/保留数据源/)
  assert.equal((await calls('chat_send')).length,2)
  await input.fill('')
  await button('移除固定引用').click()
  await page.setViewportSize({width:280,height:560})
  await screenshot('object-narrow')
  assert(await page.evaluate(()=>document.querySelector('.compose-actions .send').getBoundingClientRect().right<=innerWidth))
  await page.setViewportSize({width:420,height:760})
  await page.getByText('突出选中数据点').click()
  await page.locator('.draft-reference').filter({hasText:'@销售明细!chart[季度趋势]'}).waitFor()
  assert.equal((await calls('chat_send')).length,2)
  assert.match(await input.inputValue(),/原地修改/)
  await screenshot('object-edit')
  await button('发送').click()
  await chat({type:'result',subtype:'success',result:'准备为 5 月的销售额添加数据标签，是否继续？'})
  await selectObject(pivot)
  await input.fill('请先确认这个点的源单元格。')
  await screenshot('object-locked')
  await button('发送').click()
  const objectSends=(await calls('chat_send')).slice(2)
  assert.deepEqual(objectSends[0].references[0].selection.object,chartObject)
  assert.deepEqual(objectSends[1].references,[])
  assert(objectSends.every(send=>!send.locked && send.selection===null))
  assert.equal((await calls('chat_send')).length,4)
  await chat({type:'result',subtype:'success',result:'来源为 D6。'})
  await button('添加引用').click()
  await button('移除固定引用').waitFor()
  await input.fill('检查当前透视表')
  await button('发送').click()
  assert.equal((await calls('chat_send'))[4].locked,false)
  assert.deepEqual((await calls('chat_send'))[4].references[0].selection.object,pivot)
  await chat({type:'result',subtype:'success',result:'已检查。'})
  assert.equal(await page.locator('.reference-list li').count(),0)
  // A real write follows a read-only turn. Lock an object to check that the
  // restored copy does not inherit the stale workbook reference.
  await page.locator('.capsule').click()
  await button('移除固定引用').waitFor()
  await input.fill('把汇总写入复盘表')
  await button('发送').click()
  await chat({type:'result',subtype:'success',result:'已写入复盘表。'})
  await page.getByText('已写入复盘表。').waitFor()
  await button('添加引用').click()
  await button('查看导入诊断').click()
  await page.getByText('工作簿诊断完成').waitFor()
  await page.evaluate(()=>{
    const read={tool:'read_range',sheet:'销售明细',range:'A1:D11',mutating:false}
    const write={tool:'write_range',sheet:'复盘',range:'A1:C6',mutating:true}
    window.preview={turnId:44,workbook:'季度销售分析.xlsx',hasSnapshot:true,operations:[
      {...read,seq:1,phase:'started'}, {...read,seq:2,callSeq:1,phase:'succeeded'},
      {...write,seq:3,phase:'started'}, {...write,seq:4,callSeq:3,phase:'succeeded'},
    ]}
  })
  await button('回退上轮').click()
  await page.getByText('复盘!A1:C6').waitFor()
  assert.equal(await page.locator('.rewind-ops li').count(),2)
  await screenshot('rewind-write')
  await page.getByRole('checkbox',{name:/仅看写入/}).check()
  assert.equal(await page.locator('.rewind-ops li').count(),1)
  await button('取消').click()
  assert.equal((await calls('chat_rewind')).length,0)
  await page.evaluate(()=>{window.rejectRewind=true})
  await button('回退上轮').click()
  await button('回退并固定副本').click()
  await page.getByText('工作簿已切换。').waitFor()
  await button('取消').click()
  assert.equal(await page.locator('.chat-turn').count(),4)
  assert.equal(await page.getByText('新会话 13').count(),0)
  assert(await button('移除固定引用').isVisible())
  // When the host offers only a conversation rewind, the target stays fixed.
  await page.evaluate(()=>{window.rejectRewind=false;window.preview.hasSnapshot=false})
  await button('回退上轮').click()
  await button('确认回退').click()
  await page.getByText('新会话 13').waitFor()
  assert.equal(await input.inputValue(),'把汇总写入复盘表')
  assert.equal(await page.locator('.chat-turn').count(),3)
  assert.equal(await page.locator('.import-card').count(),0)
  assert.equal(await page.locator('.reference-list li').count(),1)
  await button('移除固定引用').click()
  assert.deepEqual((await calls('chat_rewind')).at(-1),{id:12,turnId:44})
  await page.evaluate(()=>{window.previewError=true})
  await button('回退上轮').click()
  await page.getByText('缺少写入前快照。').waitFor()
  assert(await button('确认回退').isDisabled())
  await button('取消').click()
  await page.evaluate(()=>{
    window.previewError=false
    window.preview={turnId:43,hasSnapshot:false,operations:[{tool:'describe_pivot',seq:1,phase:'succeeded',mutating:false}]}
  })
  await button('回退上轮').click()
  await page.getByText('仅回退最近一轮对话，工作簿保持不变。').waitFor()
  await screenshot('rewind-read')
  await button('确认回退').click()
  await page.getByText('新会话 14').waitFor()
  assert.deepEqual((await calls('chat_rewind')).at(-1),{id:13,turnId:43})
  assert.equal(await input.inputValue(),'检查当前透视表')
  assert.equal(await page.locator('.chat-turn').count(),2)
  await input.fill('请改为检查数据源')
  await button('发送').click()
  await page.evaluate(()=>{
    priorChat({event:'data',data:{type:'result',result:'旧回答'}})
    priorChat({event:'exit',code:1})
  })
  assert.equal((await calls('chat_send')).at(-1).id,14)
  await chat({type:'result',subtype:'success',result:'回退后重新回答成功。'})
  await page.getByText('回退后重新回答成功。').waitFor()
  assert.equal(await page.getByText('旧回答').count(),0)
  await button('添加引用').click()
  await page.evaluate(()=>{window.rejectSend=true})
  await input.fill('这条消息没有进入后端')
  await button('发送').click()
  await page.getByText('未发送 · 发送被拒绝').waitFor()
  assert.equal(await page.locator('.reference-list li').count(),1)
  const previews = (await calls('rewind_preview')).length
  assert.equal(previews,5)
  await button('回退上轮').click()
  await page.getByText(/只移除本地失败记录/).waitFor()
  await button('确认回退').click()
  await page.getByRole('dialog').waitFor({state:'hidden'})
  assert.equal((await calls('rewind_preview')).length,previews)
  assert.equal((await calls('chat_rewind')).length,3)
  assert.equal(await page.locator('.chat-turn').count(),3)
  assert.equal(await input.inputValue(),'这条消息没有进入后端')
  await page.evaluate(()=>{
    window.rejectSend=false
    window.preview={turnId:45,hasSnapshot:false,operations:[{tool:'export_sheet_pdf',risk:'external',seq:1,phase:'succeeded',mutating:false}]}
    sendChat({event:'exit',code:1})
  })
  await page.getByText('已断开').waitFor()
  assert.equal(await modeButton.innerText(),'模式待确认')
  await button('回退上轮').click()
  await page.locator('.rewind-ops small').filter({hasText:'导出'}).waitFor()
  await button('确认回退').click()
  await page.getByText('新会话 15').waitFor()
  assert.deepEqual((await calls('chat_rewind')).at(-1),{id:14,turnId:45})
  assert.equal(await page.locator('.chat-offline').count(),0)
  assert(await button('发送').isEnabled())
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  await button('新对话').click()
  await button('确认继续').click()
  await page.getByText('想从这张表里了解什么？').waitFor()
  // Simulated authorized lifecycle: only the host can decide whether to
  // emit a permission event. The WebView must not prompt on its own.
  const initialReplies = (await calls('chat_permission')).length
  await input.fill('生成完整周报，并画一张仅含净成交额的折线图。')
  await button('发送').click()
  const missingChart='Expected one drawing named 旧趋势, found 0. Check list_charts and assign a unique name.'
  const reportTarget={sheet:'周报',range:'A1:E13',chart_name:'趋势',expected_series:['净成交额']}
  const wrongChartTarget={...reportTarget,chart_name:'旧趋势'}
  const reportSequence = [
    ['read_range',{sheet:'明细',range:'A1:E100'}],
    ['read_range',{sheet:'明细',range:'A101:E145'}],
    ['manage_sheet',{action:'create',sheet_name:'周报'}],
    ['batch_write',{sheet:'周报',blocks:[{start_cell:'A1'},{start_cell:'A2'}]}],
    ['batch_format',{sheet:'周报',formats:[{range:'A1:E1'},{range:'B2:E13'}]}],
    ['create_chart',{source_sheet:'周报',source_range:'A1:E13',dest_sheet:'周报',dest_range:'G1:O15',series_names:['净成交额']}],
    ['verify_report',{...reportTarget,range:'A2:E13'},JSON.stringify({ok:false,errors:['Expected one matching value-column header for 净成交额, found 0.']})],
    ['verify_report',wrongChartTarget,[{type:'text',text:missingChart}],true],
    ['verify_report',reportTarget,JSON.stringify({ok:true,chartVerified:true})],
  ]
  const completeReportTool=async(id,name,args,content='ok',isError=false)=>{
    await chat({type:'assistant',message:{content:[{type:'tool_use',id,name:'mcp__excel-live__'+name,input:args}]}})
    await page.getByText('正在执行').waitFor()
    assert.equal(await page.locator('.approval').count(),0)
    await chat({type:'user',message:{content:[{type:'tool_result',tool_use_id:id,content,is_error:isError}]}})
  }
  for(const [index,args] of reportSequence.entries()) await completeReportTool('weekly-'+index,...args)
  await chat({type:'result',subtype:'success',result:'周报和图表已完成。'})
  await page.getByText('周报和图表已完成。').waitFor()
  assert.equal((await calls('chat_permission')).length,initialReplies)
  assert.equal(await page.locator('.turn-review').count(),0)
  const reportTurn=page.locator('.chat-turn').last()
  assert.equal(await reportTurn.locator('.progress-detail summary small').count(),0)
  await page.getByText('分析过程 · 9 次工具调用').click()
  await page.getByText(/找不到列名「净成交额」/).waitFor()
  await reportTurn.locator('.progress-detail [data-state="failed"]').getByText(/未找到名为「旧趋势」的图表/).waitFor()
  await page.getByText('批量设置格式 周报 · 2 个区域').waitFor()
  await page.getByText('创建图表 周报!A1:E13 → 周报!G1:O15 · 净成交额').waitFor()
  await screenshot('weekly-report')
  await page.getByText('读取单元格 · 2 次').click()
  await page.getByText('读取单元格 明细!A101:E145').waitFor()
  await input.fill('核对旧趋势图。')
  await button('发送').click()
  await completeReportTool('chart-unresolved','verify_report',wrongChartTarget,[{type:'text',text:missingChart}],true)
  await chat({type:'result',subtype:'success',result:'请确认这张图表。'})
  const unresolved=page.locator('.chat-turn').last()
  const chartReview=unresolved.getByRole('region',{name:'待核对项'})
  await chartReview.getByText('未找到名为「旧趋势」的图表（找到 0 个）。请核对图表名称。').waitFor()
  assert.match(await unresolved.locator('.progress-detail summary small').innerText(),/1 次失败/)
  assert.doesNotMatch(await unresolved.textContent(),/Expected one drawing named/)
  await button('新对话').click()
  await button('确认继续').click()
  await page.getByText('想从这张表里了解什么？').waitFor()
  // A multi-area watcher event is authenticated once, with the original
  // parent. Individual native snapshots and object identities survive edits.
  const multi = await page.evaluate(()=>{const a={...state.selection,sheet:'周报',sheetId:'Sheet7',address:'I2:I13',rows:12,cols:1}
    return {...a,address:'I2:I13,K2:K13',areas:[a,{...a,address:'K2:K13'}]}})
  const selectShot=async snap=>{
    await page.evaluate(data=>emitTest('selection_changed',{...state.selection,...data}),snap)
    await page.locator('.capsule').filter({hasText:'@'+snap.sheet+'!'}).waitFor()
  }
  await selectShot(multi)
  const pins=page.locator('.reference-list li')
  const nLocks=(await calls('chat_lock')).length
  await button('添加引用').click()
  await pins.nth(1).waitFor()
  await page.keyboard.press('Alt+l')
  assert.equal((await calls('chat_lock')).length,nLocks+1)
  assert.deepEqual((await calls('chat_lock')).at(-1).selection,multi)
  await button('预览与设置@周报!I2:I13').click()
  await page.locator('.reference-editor input').fill('基准周')
  await button('保存引用').click()
  await page.locator('.reference-role').first().selectOption('source')
  await button('定位@基准周 · @周报!I2:I13').click()
  assert.deepEqual((await calls('locate_reference')).at(-1).selection,multi.areas[0])
  const pinChart=(name,id)=>({sheet:'图集',sheetId:'Sheet9',address:'',preview:[],rows:0,cols:0,object:{kind:'chart',name,id}})
  await selectShot(pinChart('LiveMix','chart-1'))
  await page.keyboard.press('Alt+l')
  await pins.nth(2).waitFor()
  await pins.nth(2).locator('select').selectOption('style')
  await selectShot(pinChart('DashPayRefund','chart-2'))
  await button('添加引用').click()
  await pins.nth(3).waitFor()
  await pins.nth(3).locator('select').selectOption('target')
  await button('排序').click()
  await button('上移@图集!chart[LiveMix]').click()
  await button('完成').click()
  assert.match(await pins.nth(1).innerText(),/LiveMix/)
  await input.fill('对比@')
  await page.locator('.mention-list li').filter({hasText:'基准周'}).click()
  assert.equal(await input.inputValue(),'对比@基准周 ')
  await input.fill('参考@')
  await page.locator('.mention-list li').filter({hasText:'LiveMix'}).click()
  assert.equal(await input.inputValue(),'参考@图集!chart[LiveMix] ')
  await input.fill('参考 @图集!chart[LiveMix] 的样式，只改目标图。')
  await screenshot('references-mixed')
  await page.setViewportSize({width:280,height:560})
  await checkContact()
  await screenshot('references-narrow')
  assert(await page.evaluate(()=>['.reference-list','.composer'].every(q=>{
    const el=document.querySelector(q);return el.scrollWidth<=el.clientWidth+1 && el.getBoundingClientRect().bottom<=innerHeight
  })))
  await page.setViewportSize({width:420,height:760})
  const stored=await input.inputValue()
  for(const error of ['RPC_E_CALL_REJECTED','0x800AC472']){
    await page.evaluate(watchError=>emitTest('status',{...state,watchError,selection:null}),error)
    await page.locator('.watch-message').filter({hasText:'结束编辑后自动恢复'}).waitFor()
    assert.equal(await pins.count(),4)
    assert.equal(await input.inputValue(),stored)
    assert(await button('发送').isDisabled())
    await page.evaluate(()=>emitTest('selection_changed',state.selection))
    await button('添加引用').waitFor()
  }
  await page.evaluate(()=>emitTest('selection_changed',{...state.selection,targetHwnd:'800',workbookId:'3'.repeat(64)}))
  assert(await button('发送').isEnabled())
  assert.equal(await pins.count(),4)
  await page.evaluate(()=>{window.missingObject='DashPayRefund';emitTest('selection_changed',state.selection)})
  await page.getByText('图表已删除或重命名。').waitFor()
  await button('重新绑定').click()
  await page.locator('.pin-rebind button').first().click()
  await selectShot(pinChart('新版','chart-3'))
  await button('确认绑定当前选区').click()
  await pins.nth(3).filter({hasText:'新版'}).waitFor()
  assert.equal(await pins.nth(3).locator('select').inputValue(),'target')
  const nSends=(await calls('chat_send')).length
  await page.evaluate(()=>{window.fakeBusy=true})
  await button('发送').click()
  await page.getByText('暂时无法核实引用',{exact:false}).waitFor()
  assert.equal((await calls('chat_send')).length,nSends)
  assert.equal(await input.inputValue(),stored)
  await page.evaluate(()=>{window.fakeBusy=false})
  await page.locator('.pin-warning').waitFor({state:'detached'})
  await button('标准').click()
  await button('自动').click()
  await button('发送').click()
  await button('停止生成').waitFor()
  const req=(await calls('chat_send')).at(-1)
  assert.equal(req.mode,'auto')
  assert.equal(req.selection,null)
  assert.deepEqual(req.references.map(row=>row.role),['source','style','auto','target'])
  assert.equal(req.references[0].alias,'基准周')
  assert.equal(req.references[3].selection.object.id,'chart-3')
  const toolBegin=(id,tool,input)=>chat({type:'assistant',message:{content:[{type:'tool_use',id,name:'mcp__excel-live__'+tool,input}]}})
  const toolEnd=(id,data)=>chat({type:'user',message:{content:[{type:'tool_result',tool_use_id:id,is_error:data.ok===false,content:[{type:'text',text:JSON.stringify(data)}]}]}})
  for(const [idx,mode,reason] of [[1,'standard','先核实引用。'],[2,'advanced','需联动检查两个图表。']]){
    const plan={mode,reason,roles:['source','style','source','target'],dependencies:['核对目标图']}
    await toolBegin('plan'+idx,'plan_task',plan)
    await toolEnd('plan'+idx,plan)
    await page.locator('.plan-result').filter({hasText:reason}).waitFor()
  }
  await page.getByText('已升级为高级模式').waitFor()
  const steps=[
    {action:'list',range:'B3',items:['全站','UK'],expected:'全站',value:'UK'},
    {action:'ratio',range:'P3',value:0.10},
    {action:'row_height',range:'A4:P4',value:26},
  ]
  const batch={sheet:'直播看板',steps}
  await toolBegin('batch','advanced_batch',batch)
  await requestTool('r-batch','advanced_batch',batch,'once')
  await page.getByText('当前值须为「全站」 → 写入「UK」',{exact:false}).waitFor()
  assert.equal(await page.locator('.approval').count(),1)
  assert.equal(await button('始终允许此类操作').count(),0)
  await screenshot('approval-batch')
  await button('批准本批次').click()
  const retryToken='c'.repeat(32)
  await toolEnd('batch',{ok:false,retry_token:retryToken,audit_path:'test.json',steps:steps.map((s,i)=>({
    index:i+1,action:s.action,target:s.range,status:['succeeded','failed','unexecuted'][i],detail:['已更新','单元格被保护','等待重试'][i]
  }))})
  await chat({type:'result',subtype:'success',result:'第二步失败，最后一步未执行。'})
  await page.getByText('批次 · 完成 1 · 失败 1 · 未执行 1').waitFor()
  await screenshot('batch-partial')
  await button('重试未完成项').click()
  assert((await input.inputValue()).includes(retryToken))
  assert.equal((await calls('chat_send')).length,nSends+1)
  assert.equal(await button('高级').getAttribute('aria-pressed'),'true')
  assert.equal(await pins.count(),0)
  // Reproduce the tutorial's exact dashboard targets, in one chat, without
  // claiming a Windows / COM run. Each shot below is a mock watcher event.
  await input.fill('')
  await page.evaluate(()=>{window.missingObject=null;emitTest('selection_changed',state.selection)})
  await button('新对话').click()
  await button('确认继续').click()
  await page.getByText('想从这张表里了解什么？').waitFor()
  await page.setViewportSize({width:420,height:900})
  await page.evaluate(()=>{window.importSample='hidden';window.failCopy=true})
  await input.fill('保留旧对话草稿')
  const retryCopy=button('重试固定已有副本')
  const priorStarts=(await calls('chat_start')).length
  await button('导入工作簿').click()
  await retryCopy.waitFor()
  await button('关闭固定提示').click()
  assert.deepEqual((await calls('dismiss_binding_retry')).at(-1),{retryId:'ticket-one'})
  await page.evaluate(()=>{window.expiredRetry=true})
  await button('导入工作簿').click()
  await retryCopy.click()
  await page.getByText('工作簿窗口已关闭。请重新选择。').waitFor()
  assert.equal(await retryCopy.count(),0)
  assert.equal(await input.inputValue(),'保留旧对话草稿')
  await button('关闭导入错误').click()
  await page.evaluate(()=>{window.expiredRetry=false;window.repeatFailure=true})
  const beforeImport=(await calls('import_excel')).length
  await button('导入工作簿').click()
  await page.getByText('Excel 已打开，但固定失败',{exact:true}).waitFor()
  await page.getByText('查看路径和失败原因').click()
  await page.getByText('Excel 进程 13484 · 窗口 120334').waitFor()
  await page.getByText(/注册工作簿身份失败（register · 0x80070057/).waitFor()
  assert.equal((await calls('chat_start')).length,priorStarts)
  assert.equal(await input.inputValue(),'保留旧对话草稿')
  await screenshot('binding-retry')
  await retryCopy.click()
  await retryCopy.waitFor()
  assert.equal(await input.inputValue(),'保留旧对话草稿')
  await page.evaluate(()=>{window.repeatFailure=false;window.failCopy=false})
  await retryCopy.click()
  await page.getByText('Raw · 隐藏行 2 · 隐藏列 1').waitFor()
  assert.deepEqual((await calls('retry_workbook_binding')).slice(-2),[{retryId:'ticket-one'},{retryId:'ticket-two'}])
  assert.equal((await calls('import_excel')).length,beforeImport+1)
  assert.equal(await page.locator('.book-type').innerText(),'副本')
  assert.equal(await input.inputValue(),'')
  assert.deepEqual(await page.locator('.finding span:first-child').allTextContents(),['Raw!5:5','Raw!9:9','Raw!C:C'])
  await button('重新诊断').click()
  await page.getByText('Raw · 隐藏行 2 · 隐藏列 1').waitFor()
  await page.getByText(/已隐藏行\s+5:5、9:9/).waitFor()
  await page.getByText(/已隐藏列\s+C:C/).waitFor()
  await screenshot('hidden-report')
  await button('分析待检查项').click()
  assert((await input.inputValue()).includes('"hiddenSpans":["5:5","9:9"]'))
  await input.fill('')
  await button('查看导入诊断').click()
  await page.evaluate(()=>{
    const row=completeReport.visibility[0]
    row.hiddenCount=null
    row.unknown=['50:60']
    row.hiddenSpans=Array.from({length:12},(_,i)=>String(i*2+1)+':'+String(i*2+1))
    row.knownHidden=row.hiddenSpans.length
  })
  await button('重新诊断').click()
  await page.getByText(/未核实行\s+50:60/).waitFor()
  await page.getByText(/已隐藏行.*23:23/).waitFor()
  await page.evaluate(()=>{
    completeReport.visibility.forEach(row=>{row.hiddenCount=0;row.knownHidden=0;row.hiddenSpans=[];row.unknown=[]})
    completeReport.issues=0
    completeReport.findings=[]
  })
  await button('重新诊断').click()
  await page.getByText('Raw · 隐藏行 0 · 隐藏列 0').waitFor()
  await page.evaluate(()=>{window.importSample='raw'})
  await button('导入工作簿').click()
  await page.locator('.binding-summary strong').filter({hasText:'CBT_Live_Raw.xlsx'}).waitFor()
  assert.equal(await page.locator('.binding-summary').count(),1)
  await button('收起诊断').click()
  await screenshot('practice')
  await gear.click()
  await control('操作').waitFor()
  await screenshot('prefs')
  await control('提取样式').click()
  await page.evaluate(()=>{window.sample={ok:true,kind:'range',rows:145,cols:12,sampled:120,
    suggested:{headerColor:'#233B50',headerTextColor:'#FFFFFF',headerBold:true,amountDecimals:2,dateFormat:'yyyy-mm-dd'},warnings:[]}})
  await sampleStyle.click()
  await control('应用到草稿').waitFor()
  await screenshot('sample')
  await control('取消').click()
  await button('管理副本权限').click()
  await copyConsent.check()
  await screenshot('copy-access')
  await button('完成').click()
  await button('新对话').click()
  await button('确认继续').click()
  await button('管理副本权限').filter({hasText:'副本权限'}).waitFor()
  await button('高级').click()
  await input.fill('用 Raw 的全部明细做一页直播经营看板，保留原表。新建「直播看板」和「联动计算」，让站点、品类、观察周、基期周和主指标可选，退款率预警线可调。展示两张联动图、卖家排名和站点品类矩阵。统一样式，横向单页打印，完成后核对公式、图表和四项差额。')
  await page.locator('.compose-actions .send:enabled').waitFor()
  await screenshot('dashboard-send')
  const cleanBook=await page.evaluate(()=>({workbook:state.binding.name,workbookId:state.binding.workbookId}))
  const addPin=async(index,data,role)=>{
    await selectShot({...cleanBook,...data})
    await button('添加引用').click()
    await pins.nth(index).locator('select').selectOption(role)
  }
  await addPin(0,{sheet:'Raw',sheetId:'Sheet1',address:'A1:L145',rows:145,cols:12,
    preview:[['场次ID','开播日期','周次','卖家ID'],['LS0001','46301','W01','S01'],['LS0002','46304','W01','S01']]},'source')
  assert.equal(await button('高级').getAttribute('aria-pressed'),'true')
  await button('发送').click()
  await button('停止生成').waitFor()
  const dashboardPlan={mode:'advanced',reason:'需要跨表联动、创建两张图并核验筛选结果。',roles:['source'],
    dependencies:['核对 Raw 明细','建立联动计算','生成看板和六个控件','美化与核验']}
  await toolBegin('dashboard-plan','plan_task',dashboardPlan)
  await toolEnd('dashboard-plan',dashboardPlan)
  const buildArgs={sheet:'直播看板',source_sheet:'Raw',calc_sheet:'联动计算'}
  await toolBegin('build','build_live_dashboard',buildArgs)
  await requestTool('r-build','build_live_dashboard',buildArgs,'once')
  await page.getByText('允许新建联动看板？').waitFor()
  assert.equal(await page.locator('.approval .batch-review li').count(),6)
  assert.equal(await button('本次会话允许').count(),0)
  await screenshot('dashboard-card')
  await button('批准本批次').click()
  const stage=page.locator('.dashboard-status')
  await stage.filter({hasText:'正在处理看板'}).waitFor()
  const receipt={ok:true,status:'complete',workbook:cleanBook.workbook,sheet:'直播看板',sourceUnchanged:true,
    controls:Array(6).fill({}),charts:[{},{}],warnings:[],balances:{N26:0,N27:0,N28:0,N29:0},
    amountFormats:{A6:'#,##0',E6:'#,##0'},valuesAndFormulasPreserved:true,checkedFormulas:{board:72,helper:131},
    printSetup:{verified:true,zoom:false,fitToPagesWide:1,fitToPagesTall:1,orientation:2,centerHorizontally:true},
    view:{zoom:60,fitsWidth:true},contrast:{verified:true,samples:[{},{}]}}
  await toolEnd('build',receipt)
  await stage.filter({hasText:'正在收尾'}).waitFor()
  await screenshot('dashboard-finishing')
  assert.equal(await page.getByText(/可以开始筛选/).count(),0)
  await chat({type:'result',subtype:'success',result:'已创建直播看板和联动计算。W09 净成交额为 22,748.31 USD。'})
  await page.getByText('已创建直播看板和联动计算。',{exact:false}).waitFor()
  await stage.filter({hasText:'可以开始筛选'}).waitFor()
  await page.getByText('直播看板 · 查看验收结果').click()
  await page.getByText('打印 · 横向，宽 1 页 × 高 1 页，水平居中').waitFor()
  await page.locator('.turn-review').last().scrollIntoViewIfNeeded()
  await screenshot('dashboard-ready')
  await page.evaluate(()=>emitTest('status',{...state,watchError:'0x800AC472'}))
  await stage.filter({hasText:'请先退出 Excel 编辑状态'}).waitFor()
  await selectShot({...cleanBook,sheet:'直播看板',sheetId:'Sheet3'})
  await stage.filter({hasText:'可以开始筛选'}).waitFor()
  await addPin(0,{sheet:'Raw',sheetId:'Sheet1',address:'A1:L145',rows:145,cols:12,
    preview:[['场次ID','开播日期','周次','卖家ID']]},'source')
  await addPin(1,{sheet:'周报',sheetId:'Sheet2',address:'I1:K13',rows:13,cols:3,
    preview:[['周次','支付额','退款金额率']]},'source')
  await addPin(2,pinChart('LiveMix','123'),'style')
  await addPin(3,{...pinChart('DashPayRefund','124'),sheet:'直播看板',sheetId:'Sheet3'},'target')
  await input.fill('核对前两处数据，沿用 LiveMix 风格，只修正看板图的退款率次轴。')
  await screenshot('dashboard-references')
  await selectShot({...cleanBook,sheet:'站点',sheetId:'Sheet4',address:'A1',cols:1,rows:1,preview:[['站点']]})
  await button('发送').click()
  await button('停止生成').waitFor()
  const mixedArgs=(await calls('chat_send')).at(-1)
  assert.deepEqual(mixedArgs.references.map(r=>r.selection.sheet),['Raw','周报','图集','直播看板'])
  assert.deepEqual(mixedArgs.references.map(r=>r.role),['source','source','style','target'])
  assert.equal(mixedArgs.selection,null)
  assert.equal(await stage.count(),0)
  await chat({type:'result',subtype:'success',result:'已核对引用。'})
  await page.getByText('已核对引用。').waitFor()
  await input.fill('按上次布局做一张新看板。')
  await button('发送').click()
  await button('停止生成').waitFor()
  await toolBegin('build2','build_live_dashboard',buildArgs)
  await toolEnd('build2',{...receipt,status:'partial',warnings:['打印机暂不可用。']})
  await toolBegin('format2','batch_format',{sheet:'联动计算',formats:[{range:'A1:A12'}]})
  await chat({type:'user',message:{content:[{type:'tool_result',tool_use_id:'format2',is_error:true,content:'Excel 正在编辑 0x800AC472'}]}})
  await chat({type:'result',subtype:'success',result:'本轮完成。'})
  await stage.filter({hasText:'仍有待核对项'}).waitFor()
  const review=page.locator('.turn-attention').last()
  assert.match(await review.innerText(), /打印机暂不可用/)
  assert.match(await review.innerText(), /0x800AC472/)
  assert.equal(await page.getByText(/可以开始筛选/).count(),0)
  await screenshot('dashboard-partial')
  await page.evaluate(()=>emitTest('selection_changed',state.selection))
  await button('新对话').click()
  await button('确认继续').click()
  await page.getByText('想从这张表里了解什么？').waitFor()
  await selectShot({sheet:'周报',sheetId:'Sheet2',address:'A1:G13',rows:13,cols:7,
    preview:[['周次','支付额','退款额','净成交额'],['W01','26763.26','1789.45','24973.81'],['W02','25965.76','972.67','24993.09']]})
  await button('格式').click()
  await page.getByText('检查格式差异').waitFor()
  await screenshot('format')
  await button('关闭').click()
  await selectShot({...pinChart('LiveTrend','126'),object:{kind:'chart',name:'LiveTrend',id:'126',chartType:4,
    seriesCount:3,series:['支付额','退款额','净成交额'].map(name=>({name,points:12}))}})
  await button('格式').click()
  await page.getByText('检查图表格式').waitFor()
  await screenshot('chart')
  await button('关闭').click()
  const currentBook=await page.evaluate(()=>state.binding)
  const controlCell=(address,value)=>({sheet:'直播看板',sheetId:'Sheet3',address,rows:1,cols:1,preview:[[value]]})
  await selectShot(controlCell('N3','支付单量'))
  await page.evaluate(()=>emitTest('attach_selection',state.binding.bindingId))
  await pins.first().waitFor()
  await page.evaluate(()=>{window.livePreviews={N3:[['净成交额']]}})
  await selectShot(controlCell('N3','净成交额'))
  await button('刷新全部引用预览').click()
  await page.getByText('已变化',{exact:true}).waitFor()
  await page.locator('.ref-label').first().click()
  await page.locator('.snapshot-diff').filter({hasText:'支付单量 → 净成交额'}).waitFor()
  await screenshot('preview-diff')
  await button('保存引用').click()
  await input.fill('回读 N3 的当前值。')
  const sentBefore=(await calls('chat_send')).length
  await page.evaluate(()=>{window.fakeMismatch=true})
  await button('发送').click()
  await page.getByText(/刷新结果与固定引用不一致/).waitFor()
  assert.equal((await calls('chat_send')).length,sentBefore)
  assert.equal(await input.inputValue(),'回读 N3 的当前值。')
  assert.equal(await pins.count(),1)
  await page.evaluate(()=>{window.fakeMismatch=false})
  await button('复查').click()
  await page.locator('.pin-warning').waitFor({state:'detached'})
  await button('发送').click()
  await button('停止生成').waitFor()
  const latest=(await calls('chat_send')).at(-1)
  assert.equal(latest.references[0].selection.preview[0][0],'净成交额')
  assert.equal(latest.references[0].selection.bindingId,currentBook.bindingId)
  await chat({type:'result',subtype:'success',result:'N3 显示净成交额。'})
  await page.evaluate(data=>{state.selection={...state.selection,...data}},controlCell('B3','UK'))
  await addPin(0,controlCell('B3','UK'),'target')
  await button('管理副本权限').click()
  await copyConsent.check()
  await button('完成').click()
  await input.fill('同时恢复站点为全站、品类为全部。')
  await button('发送').click()
  await button('停止生成').waitFor()
  const question='确认追加修改范围直播看板!E3'
  const label='追加 E3 并继续'
  const answers=[{label,description:'本轮同时恢复 B3 和 E3。'},{label:'取消本轮',description:'保留两个输入格的原值。'}]
  const plan={mode:'standard',reason:'只需按原验证规则恢复两个筛选值。',roles:['target'],write_targets:['直播看板!B3','直播看板!E3']}
  await toolBegin('scope-plan','plan_task',plan)
  await toolEnd('scope-plan',{status:'needs_scope',expectedQuestion:question,expectedLabel:label,missingTargets:['直播看板!E3'],plan})
  await chat({type:'control_request',request_id:'scope-1',request:{subtype:'can_use_tool',tool_name:'AskUserQuestion',
    sidecarScope:'clarify',input:{questions:[{question,multiSelect:false,options:answers}]}}})
  await page.getByText('等待确认修改范围').waitFor()
  assert(await button('连接工作簿').isDisabled())
  assert.equal(await button('允许一次').count(),0)
  assert.equal(await button('提交回答').count(),0)
  await page.evaluate(()=>{
    emitTest('status',oldState)
    emitTest('selection_changed',{...oldState.selection,bindingId:state.binding.bindingId})
    emitTest('attach_selection',oldState.binding.bindingId)
  })
  assert.equal(await page.locator('.binding-summary strong').innerText(),'CBT_Live_Raw.xlsx')
  assert.match(await page.locator('.scope-targets').innerText(),/@直播看板!B3/)
  assert.equal(await page.locator('.reference-list li').count(),0)
  await screenshot('scope')
  await button(label).click()
  const approval=(await calls('chat_permission')).at(-1)
  assert.equal(approval.scope,'once')
  assert.deepEqual(approval.answers,{[question]:label})
  await toolBegin('filter','set_dashboard_filters',{sheet:'直播看板',B3:'全站',E3:'全部'})
  await toolEnd('filter',{ok:true})
  await chat({type:'result',subtype:'success',result:'站点、品类已恢复。'})
  await button('回退上轮').waitFor()
  await page.evaluate(()=>{window.preview={turnId:47,workbook:state.binding.name,hasSnapshot:true,
    operations:[{seq:1,phase:'succeeded',tool:'set_dashboard_filters',sheet:'直播看板',range:'B3,E3',mutating:true}]}})
  const beforeRewind=await page.evaluate(()=>structuredClone(state))
  assert(beforeRewind.binding.copyAccess)
  const startsBeforeRestore=(await calls('chat_start')).length
  const stopsBeforeRestore=(await calls('chat_stop')).length
  await button('回退上轮').click()
  await button('回退并固定副本').click()
  await page.locator('.rewind-receipt').filter({hasText:'已固定恢复副本'}).waitFor()
  await page.getByText('恢复副本路径').waitFor()
  await page.locator('.chat-phase').filter({hasText:'新会话 13'}).waitFor()
  const restoredPath='C:\\Lab\\recovered-123\\CBT_Live_Raw.xlsx'
  assert.equal(await button('查看固定工作簿').getAttribute('title'),restoredPath)
  assert.equal(await page.locator('.book-type').innerText(),'副本')
  assert.equal(await input.inputValue(),'同时恢复站点为全站、品类为全部。')
  assert.equal(await page.locator('.chat-turn').count(),1)
  await page.getByText('N3 显示净成交额。').waitFor()
  assert.equal(await pins.count(),0)
  assert.equal(await button('管理副本权限').getAttribute('data-active'),'false')
  // The new document is pinned, but no sends or stale reference attachments
  // are permitted until its own watcher is ready.
  assert(await button('发送').isDisabled())
  assert.equal(await button('添加引用').count(),0)
  await page.evaluate(old=>{
    state.watch=true
    state.selection={...old.selection,bindingId:state.binding.bindingId,targetHwnd:state.binding.targetHwnd,
      workbookId:state.binding.workbookId,address:'E3',preview:[['腕表']]}
    emitTest('status',structuredClone(state))
    emitTest('status',old)
    emitTest('selection_changed',old.selection)
    emitTest('attach_selection',old.binding.bindingId)
    priorChat({event:'exit',code:1})
  },beforeRewind)
  await page.locator('.capsule').filter({hasText:'@直播看板!E3'}).waitFor()
  assert.equal(await button('查看固定工作簿').getAttribute('title'),restoredPath)
  assert.equal(await pins.count(),0)
  assert(await button('发送').isEnabled())
  assert(await button('回退上轮').isEnabled())
  assert.equal((await calls('chat_start')).length,startsBeforeRestore)
  assert.equal((await calls('chat_stop')).length,stopsBeforeRestore)
  await screenshot('restored-pinned')
  await button('查看导入诊断').click()
  await page.locator('.import-card').getByTitle(restoredPath).waitFor()
  await button('收起诊断').click()
  await button('添加引用').click()
  await pins.first().waitFor()
  await input.fill('只读检查恢复副本的 E3。')
  await button('发送').click()
  await button('停止生成').waitFor()
  const followUp=(await calls('chat_send')).at(-1)
  assert.equal(followUp.id,13)
  assert.deepEqual(followUp.references.map(r=>[r.selection.bindingId,r.selection.workbookId,r.selection.address]),
    [['e'.repeat(32),'7'.repeat(64),'E3']])
  await chat({type:'result',subtype:'success',result:'恢复副本中的品类为腕表。'})
  await page.getByText('恢复副本中的品类为腕表。').waitFor()
  // A user-initiated switch must still discard the previous chat.
  await button('连接工作簿').click()
  await page.getByRole('radio').nth(1).check()
  await button('连接原件').click()
  await button('收起诊断').click()
  assert.equal((await calls('connect_workbook')).at(-1).candidate.excelPid,222)
  assert.equal(await page.locator('.book-type').innerText(),'原件')
  assert.equal(await page.locator('.reference-list li').count(),0)
  assert.equal(await page.locator('.chat-turn').count(),0)
  assert.equal(await input.inputValue(),'')
  assert(await button('回退上轮').isDisabled())
  await input.fill('只读检查')
  await button('发送').click()
  await button('停止生成').waitFor()
  await requestTool('old-waiting','write_range',{sheet:'Raw',range:'A5'},'once')
  await button('允许一次').waitFor()
  await page.evaluate(()=>{window.revived=structuredClone(state)
    emitTest('status',{...state,binding:{...state.binding,valid:false,reason:'工作簿已关闭。'},watch:false,excel:false,selection:null})})
  await page.getByText('已暂停',{exact:true}).waitFor()
  await page.evaluate(()=>emitTest('status',revived))
  assert.equal(await button('允许一次').count(),0)
  assert.equal(await page.locator('.chat-turn').count(),1)
  assert(await button('发送').isDisabled())
  await button('重新连接').waitFor()
  assert(await button('导出日志').isEnabled())
  await page.reload()
  await page.evaluate(()=>{window.missingCli=true;window.importSample='hidden'})
  await button('选择 Excel 文件').click()
  await page.locator('.chat-offline').getByText(/claude --version/).waitFor()
  assert(!await page.locator('.chat-offline').textContent().then(text=>text.includes('path=private')))
  await page.evaluate(()=>{window.missingCli=false})
  await page.locator('.chat-offline').getByRole('button',{name:'重新连接'}).click()
  await page.locator('.chat-phase').filter({hasText:'已连接'}).waitFor()
  await chat({type:'system',subtype:'init',model:'offline-model-test'})
  await page.locator('.chat-phase').filter({hasText:'offline-model-test'}).waitFor()
  await input.fill('检查连接状态')
  await button('发送').click()
  await chat({type:'result',subtype:'error_during_execution',is_error:true,errors:['Not logged in · Please run /login, secret=opaque']})
  await page.locator('.chat-phase').filter({hasText:'需要登录'}).waitFor()
  assert.equal(await page.locator('.chat-phase').getAttribute('title'),null)
  const diagnostic=page.locator('.chat-offline details')
  assert.equal(await diagnostic.getAttribute('open'),null)
  assert(!await page.locator('body').textContent().then(text=>text.includes('secret=opaque')))
  await button('Switch to English').click()
  await page.locator('.chat-offline').getByText(/Run claude in a terminal/).waitFor()
  await diagnostic.locator('summary').click()
  assert.equal(await diagnostic.textContent(),'Diagnostic detailsNot logged in · Please run /login')
  await button('Reconnect').click()
  await button('Continue').click()
  await page.locator('.chat-phase').filter({hasText:/^Connected$/}).waitFor()
  assert.deepEqual(errors, [])
  console.log('UI smoke OK · zh/en switch, contact, pin retry, anchored workbook, session and copy access, dashboard, permissions, diagnosis, aliases, references and rewind (mock IPC)')
} finally {
  await browser.close()
}
