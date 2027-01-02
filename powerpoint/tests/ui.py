"""Conversation acceptance tests with the local Tauri boundary substituted."""
import os,sys,threading,http.server,functools,pathlib,re
from playwright.sync_api import sync_playwright
root=pathlib.Path(__file__).resolve().parents[1]
class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*args):pass
http=http.server.ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Quiet,directory=str(root)))
threading.Thread(target=http.serve_forever,daemon=True).start()
fixture="""
window.events={};window.ops=[];window.pickerCalls=[];window.pickerLanguage=[];window.manyPaths=[];window.hold=false;window.llm=true;window.styleName='周报基准';
window.styles={active:null,items:[]};window.snap=()=>JSON.parse(JSON.stringify(styles));
window.prepare={canUpload:true,reason:null,notice:['完成后可用「回退上轮」撤销。'],estimate:{seconds:45,tokens:12000}};
window.resolution=null;
window.info={version:'2.1.0',claude:true,tools:59,bound:false,profile:{},history:[],permission:{mode:'controlled',copyAllow:false,fullTools:false}};
window.decideFail=false;window.decideReply=null;
window.slide={name:'经营分析-Live-abcd12.pptx',total:2,slideId:257,slideIndex:2,shapes:[4,6,8,10].map((id,i)=>({id,kind:'文本',name:'数字 '+(i+1)}))};
window.__TAURI__={event:{listen:async(k,f)=>events[k]=f},core:{invoke:async(name,{op,args,title,mode,kind,english})=>{
 if(name==='dock'){window.dockMode=mode;events.bridge({payload:{event:'docking',data:mode==='pause'?'paused':'docked'}});return true;}
 if(name==='picker'){pickerLanguage.push(english);return kind==='xlsx'?'W27.xlsx':kind==='image'?'figure.png':kind==='template'?'Brand.potx':kind==='save_zip'?'trace.zip':'example.pptx';}
 if(name==='picker_many'){pickerCalls.push(kind);pickerLanguage.push(english);return manyPaths;}
 ops.push({op,args});
 switch(op){
 case 'inspect_workbook':return {name:'W27.xlsx',sheets:['周趋势','渠道'],areas:[{name:'TrendBlock',sheet:'周趋势',range:'A1:C6'}]};
 case 'read_workbook':return {name:'W27.xlsx',path:args.path,sheet:args.sheet,range:'A1:C2',columns:[1,2,3],headers:['周','金额','比例'],rows:[['周','金额','比例'],['W27',13205.4,0.2361]],preview:[['周','金额','比例'],['W27','13,205.40','23.61%']],rowCount:2,columnCount:3,formulas:1};
 case 'status':return info;
 case 'excel_open':events.bridge({payload:{event:'excel_state',data:{state:'editing',slideId:257,sourceId:4,chartIds:[]}}});return {opened:true};
 case 'excel_edit_finish':return {state:window.editorOpen?'editing':'pending',slideId:257,sourceId:4,chartIds:[6]};
 case 'open_documents':return [{key:'fixed-window-A',name:'同名.pptx',path:'C:/One/同名.pptx',window:1},{key:'fixed-window-B',name:'同名.pptx',path:'C:/Two/同名.pptx',window:2}];
 case 'connect_document':
   info={...info,profile:{...info.profile,templateName:null},bindingId:'original',original:true,bound:true,path:'C:/Two/同名.pptx',undo:0};
   return {status:info,selection:slide,overview:{slides:[{count:2},{count:9}]}};
 case 'tools':return [{name:'layout_preview'},{name:'data_insert'}];
 case 'selection_read':return slide;
 case 'selection_refs':return {current:slide,targets:window.multi||[slide]};
 case 'preferences':info.profile={...info.profile,...args.profile};info.prefs=args.text;return info;
 case 'template_choose':info.profile.templateName=args.path;return {};
 case 'new':if(window.fail){window.fail=false;info.pending='Pending.pptx';throw Error('模拟绑定失败');}
 case 'open':case 'rewind':case 'attach':case 'reconnect':
   if(['new','open','attach'].includes(op)||info.pending)info.profile={...info.profile,templateName:null};
   info.pending=null;info.bindingId='work';info.original=false;info.bindingLost=false;info.bound=true;info.path=slide.name;info.history=[];info.undo=0;
   return {status:info,selection:slide,overview:{slides:window.overviewSlides||[{count:2},{count:9}]}};
 case 'chat':
   if(window.hold)await new Promise(r=>window.release=r);
   if(window.authFailure)throw Error('Not logged in · Please run /login, secret=opaque');
   const custom=args.prompt.includes('替代文字');
   const tools=custom?['powershell_com','slide_read']:args.rows?['data_insert','chart_read']:args.allow?['layout_preview','layout_align','slide_read']:['layout_preview'];
   for(const op of tools)events.bridge({payload:{event:'progress',data:{op,script:op==='powershell_com'?"$refs[4].Shapes[0].AlternativeText = '季度订单量'":null}}});
   if(window.refuse){window.refuse=false;throw Error('模拟失败');}
   info.undo=1;return {tools,answer:custom?'已将第 2 页副标题的替代文字设为「季度订单量」，可见文字和位置保持原样。':args.rows?'已创建图表。':args.allow?'已对齐 4 个数字，月份标签保持原位。':'以第一个数字为准，另外三个向下 6.05 pt、向上 6.70 pt、向下 8.96 pt。没有移动对象。'};
 case 'style_list':return snap();
 case 'style_absorb':{const id='s'+(styles.items.length+1);styles.items.push({id,name:styleName,version:1,versions:[1],llmSynthesized:llm,createdUtc:'2027-01-01T00:00:00Z'});
   return {id,name:styleName,version:1,llmSynthesized:llm,note:llm?'':'本机 Claude Code 未登录',lowConfidence:['标题字号只有 2 页样本']};}
 case 'style_activate':styles.active=args.id;return snap();
 case 'style_rename':styles.items.find(x=>x.id===args.id).name=args.name;return snap();
 case 'style_delete':styles.items=styles.items.filter(x=>x.id!==args.id);if(styles.active===args.id)styles.active=null;return snap();
 case 'style_rollback':styles.items.find(x=>x.id===args.id).version=args.version;return snap();
 case 'style_apply_fast':info.undo=1;return {moved:7,profile:styles.items.find(x=>x.id===styles.active)?.name||null,message:'已微调 7 个对象。'};
 case 'optical_prepare':return prepare;
 case 'optical_run':return new Promise(r=>window.finishOptical=r);
 case 'optical_cancel':return {cancelled:true};
 case 'optical_resolve_plan':
   if(args.action==='apply'){window.canvasWrites=(window.canvasWrites||0)+1;info.undo++;return {message:'已应用到画布'};}
   return {message:'已放弃预览方案'};
 case 'tweak_confirm':{const it=styles.items.find(x=>x.id===styles.active);it.versions.push(it.version+1);it.version++;return {profile:it.name,version:it.version};}
 case 'tweak_dismiss':return {};
 case 'permission_decide':if(window.decideFail)throw Error('主机拒绝了这项决定');return window.decideReply||{ok:true};
 case 'permission_revoke':info.permission={...info.permission,copyAllow:false};return info.permission;
 case 'permission_full_tools':if(args.enable&&args.confirm!=='ENABLE-FULL-TOOLS')throw Error('确认词不符');info.permission={...info.permission,fullTools:args.enable};return info.permission;
 case 'overload_resolve':return resolution||{action:args.option,message:'',followUpPrompt:null};
 default:return {};
 }
}}};
"""
with sync_playwright() as p:
 b=p.chromium.launch(executable_path=os.environ.get('CHROMIUM','/usr/bin/chromium'),args=['--no-sandbox'])
 page=b.new_page(viewport={'width':438,'height':785},device_scale_factor=1.5)
 page.set_default_timeout(3500);errors=[]
 page.on('pageerror',lambda e:errors.append(str(e)))
 page.add_init_script(script=fixture)
 url='http://127.0.0.1:'+str(http.server_port)
 page.goto(url+'/src/')
 def shot(name):
    if len(sys.argv)>1:
        page.mouse.move(0,0)
        page.evaluate("document.getElementById('notice').hidden=true")
        page.screenshot(path=sys.argv[1]+'/'+name+'.png')
 def click(action):page.locator('[data-do="'+action+'"]:visible').first.click()
 def last(op):
    page.wait_for_function("ops.some(x=>x.op==='"+op+"')")
    return page.evaluate("ops.filter(x=>x.op==='"+op+"').at(-1).args")
 def send(prompt):
    page.locator('#ask').fill(prompt);page.locator('#ask').press('Enter')
 def accept():page.locator('#confirm button[value=yes]').click()
 def choose(m):page.locator('#allow label:has(input[value='+m+'])').click()
 def wait():page.wait_for_function("!document.querySelector('#ask').disabled")
 assert page.locator('nav').count()==0 and page.locator('#ask').is_visible()
 contact=page.locator('footer #contact')
 assert contact.is_visible() and contact.inner_text()=='Contact：Milo Zhuang'
 assert page.locator('#file').inner_text()=='PowerPoint Live'
 shot('home')
 click('files');click('logs');assert last('logs')['path']=='trace.zip'
 page.evaluate("window.fail=true");click('new');click('reconnect')
 assert last('reconnect')=={} and page.evaluate('dockMode')=='split'
 click('follow');assert page.evaluate('dockMode')=='pause'
 click('follow');shot('selection')
 choose('readonly')
 send('以第一个为准，预览这四个数字的光学底对齐。');accept()
 page.wait_for_selector('article.answer')
 assert last('chat')['allow']==False and last('chat')['pinned']['slideId']==257
 choose('controlled');send('按刚才的方案应用，月份别动。')
 page.locator('article.answer').nth(1).wait_for();wait()
 assert page.locator('.trace').last.locator('small').text_content().count('layout_align')==1
 shot('chat')
 page.evaluate('events.reference({})')
 page.wait_for_selector('#refs .chip')
 page.evaluate("slide={...slide,slideId:256,slideIndex:1,shapes:[{id:4,kind:'图表',name:'订单量'}]}; events.bridge({payload:{event:'selection',data:slide}})")
 click('pin')
 assert page.locator('#refs .chip').count()==2
 page.evaluate("""()=>{const dt=new DataTransfer();dt.setData('text/plain',LiveData.tsv(LiveData.example));document.querySelector('#ask').dispatchEvent(new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}));}""")
 page.locator('#source').select_option('excel_pair')
 page.locator('#refs [data-do=sheet]').click();assert '142' in page.locator('#grid').input_value()
 click('keepSheet');page.locator('#ask').fill('按引用 2 的配色，在新页用这份数据做柱形图。左边保留能双击的 Excel 源表。')
 shot('excel')
 click('send');wait()
 turn=last('chat');assert turn['source']=='excel_pair' and turn['rows'][4][1]=='142' and [r['slideId'] for r in turn['references']]==[257,256]
 assert not page.evaluate("ops.some(a=>['layout_align','excel_pair','chart_create','text_add'].includes(a.op))")
 assert page.locator('#refs .chip').count()==2
 page.locator('#refs [data-remove="0"]').click()
 page.locator('#refs [data-ref="2"]').click()
 assert page.locator('#ask').input_value()=='@2 '
 page.evaluate("slide={...slide,slideId:257,slideIndex:2,shapes:[{id:4,name:'标题'},{id:8,name:'副标题'}]}")
 click('attachMenu');click('splitRefs')
 assert [e.get_attribute('data-ref') for e in page.locator('[data-ref]').all()]==['2','3','4']
 send('将 @4 的替代文字设为「季度订单量」，保留可见文字。');wait()
 assert 'AlternativeText' in page.locator('.trace').last.locator('pre').text_content()
 page.locator('.trace').last.locator('summary').click()
 page.evaluate("document.querySelector('#timeline').scrollTop=10000")
 shot('powershell')
 page.locator('.trace').last.locator('summary').click()
 assert [r['refNo'] for r in last('chat')['references']]==[2,3,4]
 page.evaluate("window.multi=[{slideId:256,slideIndex:1,shapes:[]},{slideId:257,slideIndex:2,shapes:[]}]")
 click('pin');click('pin')
 assert page.locator('#refs .chip').count()==5
 shot('references')
 click('attachMenu');click('clearRefs')
 assert not page.locator('#refs .chip').count()
 click('attachMenu');click('image');click('attachMenu');click('template')
 page.evaluate("window.refuse=true");send('加上这张图');page.wait_for_selector('article.error')
 assert page.locator('#ask').input_value()=='加上这张图' and last('chat')['imagePath']=='figure.png'
 send('再插入一次');wait()
 assert last('chat')['allow'] and not page.evaluate("ops.some(x=>x.op==='approve')")
 click('settings');page.locator('#step').fill('1.5');page.locator('#defaultSource').select_option('excel_pair');click('store')
 assert last('preferences')['profile']['step']==1.5
 click('rewind');accept();page.wait_for_selector('#ready')
 click('files');click('connect')
 page.locator('#openDocuments button[value=cancel]').click()
 last('cancel_selection')
 assert not page.evaluate("ops.some(o=>o.op==='connect_document')")
 click('files');click('connect')
 page.locator('#documentList button').nth(1).click()
 page.wait_for_function("document.getElementById('modeLabel').textContent==='只读'")
 assert last('connect_document')=={'key':'fixed-window-B'} and page.locator('#modeControlled').is_disabled()
 send('只读检查当前原件')
 page.locator('article.answer').first.wait_for();wait()
 assert last('chat')['allow']==False
 page.evaluate("events.bridge({payload:{event:'selection',data:{lost:true,error:'目标关闭'}}})")
 assert '重新连接' in page.locator('#selected').inner_text()
 click('attachMenu');click('localExcel')
 page.locator('#localNamed').select_option('TrendBlock')
 click('previewExcel')
 assert '13,205.40' in page.locator('#localPreview').inner_text()
 click('keepExcel')
 assert "周趋势!A1:C2" in page.locator('#refs').inner_text()
 page.locator('[data-replace-data]').click()
 click('keepExcel')
 assert last('read_workbook')['headers']==['周','金额','比例']
 for width,height in [(355,455),(390,655),(520,900)]:
    page.set_viewport_size({'width':width,'height':height})
    assert contact.is_visible()
    note=contact.bounding_box()
    assert 0<=width-note['x']-note['width']<=26 and 0<=height-note['y']-note['height']<=10.5
    assert page.evaluate("document.documentElement.scrollWidth<=innerWidth&&document.querySelector('#send').getBoundingClientRect().right<=innerWidth"),width
    click('settings');click('close')
 page.evaluate('window.authFailure=true;slide={...slide,lost:false}; info.bindingLost=false')
 page.evaluate("events.bridge({payload:{event:'selection',data:slide}})")
 click('files');click('reconnect')
 send('保留登录前的草稿')
 login=page.locator('article.error').last
 login.get_by_text('诊断详情').wait_for()
 assert '/login' in login.locator('p').inner_text() and login.locator('details').get_attribute('open') is None
 assert 'secret=opaque' not in login.text_content()
 login.get_by_text('诊断详情').click()
 assert login.locator('details small').inner_text()=='Not logged in · Please run /login'
 page.evaluate('window.authFailure=false')
 login.get_by_role('button',name='重新连接').click()
 assert page.locator('#ask').input_value()=='保留登录前的草稿'
 page.locator('#ask').press('Enter');wait()
 assert not errors,errors
 print("UI passed",page.evaluate("ops.length"),"calls")

 # v2.1 interaction layer. A fresh page and the synthetic host only: no deck, no model, no network.
 page.set_viewport_size({'width':438,'height':785});page.goto(url+'/src/')
 def got(op,args):
    page.wait_for_function("([op,a])=>ops.some(x=>x.op===op&&JSON.stringify(Object.entries(x.args||{}).sort())===JSON.stringify(Object.entries(a).sort()))",arg=[op,args]);return True
 def count(op):return page.evaluate("ops.filter(x=>x.op==='"+op+"').length")
 def emit(event,data):page.evaluate("([e,d])=>events.bridge({payload:{event:e,data:d}})",[event,data])
 def disabled(*ids):return [page.locator('#'+i).is_disabled() for i in ids]
 def stages():return page.locator('#stages li').evaluate_all("els=>els.map(x=>[x.querySelector('b').textContent,x.dataset.state,x.querySelector('small').textContent])")
 def settled():page.wait_for_function("!document.querySelector('#absorb').disabled")
 quick=page.locator('#quick')
 assert quick.get_attribute('role')=='toolbar' and quick.get_attribute('aria-label')
 assert page.locator('#quick>button').evaluate_all('els=>els.map(x=>x.textContent.trim())')==['学习风格','一键对齐','智能美化','默认风格']
 q,a=quick.bounding_box(),page.locator('#ask').bounding_box()
 assert q['y']+q['height']<=a['y'] and q['x']>=0 and q['x']+q['width']<=438 and q['height']<=44,(q,a)
 assert page.locator('#profileChip').get_attribute('aria-expanded')=='false'
 # disabled states: unbound, then a working copy without a style
 assert disabled('absorb','applyFast','opticalBtn','profileChip')==[False,True,True,False]
 click('attach');page.wait_for_function("!document.querySelector('#opticalBtn').disabled")
 assert disabled('absorb','applyFast','opticalBtn')==[False,False,False]
 assert '风格' in page.locator('#applyFast').get_attribute('title')
 assert all(term in page.locator('#absorb').get_attribute('title') for term in ['1–5','PPT','配色','字体','版式'])
 guide=page.locator('#ready')
 assert guide.locator('#readySteps li').count()==3 and guide.locator('#scenarios button').count()==4
 assert 'Alt + L' in guide.inner_text() and '回退上轮' in guide.inner_text()
 assert page.locator('#source option').evaluate_all('els=>els.map(x=>[x.value,x.textContent])')[1:]==[
     ['excel_pair','附带可编辑源表 + 图表'],['chart_create','仅生成原生图表'],['excel_chart','用当前选中表格画图']]
 click('profileMenu');page.locator('#profileMenu').get_by_text('导入参考 PPT 学习风格，或直接使用内置规范对齐').wait_for()
 page.keyboard.press('Escape')
 assert '已选中 4 个对象' in page.locator('#selectionHint').inner_text()
 selected=page.evaluate('slide');whole={**selected,'shapes':[]}
 emit('selection',{**selected,'shapes':selected['shapes'][:1]})
 assert '已选中 1 个对象' in page.locator('#selectionHint').inner_text()
 emit('selection',whole)
 assert page.locator('#selectionHint').is_hidden() and page.locator('#applyFast').inner_text()=='一键对齐'
 page.locator('#scenarioAlign').click();page.locator('#notice').get_by_text('请先在 PowerPoint 选中要对齐的对象。').wait_for()
 assert count('style_apply_fast')==0
 click('applyFast');assert got('style_apply_fast',dict(scope='slide',selectedIds=[],slideId=257,bindingId='work'))
 settled();emit('selection',selected)
 page.locator('#scenarioAlign').click();assert got('style_apply_fast',dict(scope='selection',selectedIds=[4,6,8,10],slideId=257,bindingId='work'))
 settled();page.locator('#scenarioRefine').click()
 assert '整理当前页的版面层次' in page.locator('#ask').input_value()
 page.locator('#scenarioChart').click()
 assert '整理当前页' in page.locator('#ask').input_value() and '画一张对比图' in page.locator('#ask').input_value()
 assert count('chat')==0
 page.locator('#ask').fill('')
 # Each visible control fits the composer at its smallest supported width.
 for width,height in [(355,455),(390,655),(440,785)]:
    page.set_viewport_size({'width':width,'height':height})
    assert page.locator('.compose').evaluate('e=>e.scrollWidth<=e.clientWidth+1 && document.querySelector("#selection").getBoundingClientRect().bottom<=document.querySelector("#quick").getBoundingClientRect().top')
    assert guide.locator('#scenarios').evaluate('e=>e.scrollWidth<=e.clientWidth+1')
 page.set_viewport_size({'width':438,'height':785})
 # A cancelled picker sends nothing; a real pick sends every path once.
 page.locator('#scenarioLearn').click();page.wait_for_function("pickerCalls.length===1");settled()
 assert count('style_absorb')==0
 refs3=['C:/参考/A.pptx','C:/参考/B.pptx','C:/参考/C.pptx']
 page.evaluate("([p,n])=>{manyPaths=p;styleName=n}",[refs3,'<img src=x onerror="window.pwned=1">周报'])
 page.locator('#absorb').click()
 card=page.locator('.card[aria-label="学习风格"]').first
 card.get_by_text('已保存样式').wait_for()
 assert page.evaluate('pickerCalls')==['pptx_multi','pptx_multi'] and got('style_absorb',{'paths':refs3}) and count('style_absorb')==1
 text=card.inner_text()
 assert '不含幻灯片文字' in text and '本机 Claude Code' in text and '语义综合已完成' in text and '语义综合未执行' not in text
 assert '低置信度：标题字号只有 2 页样本' in text
 assert '<img src=x onerror="window.pwned=1">周报' in text
 card.get_by_role('button',name='设为当前样式').click()
 assert got('style_activate',{'id':'s1'})
 page.wait_for_function("!document.querySelector('#applyFast').disabled")
 assert page.locator('#profileName').inner_text()=='<img src=x onerror="window.pwned=1">周报 v1'
 assert page.locator('img').count()==0 and page.evaluate('window.pwned')is None
 page.evaluate("llm=false;styleName='备用样式'");click('absorb')
 second=page.locator('.card[aria-label="学习风格"]').nth(1);second.get_by_text('已保存样式').wait_for()
 assert '语义综合未执行' in second.inner_text() and '本机 Claude Code 未登录' in second.inner_text()
 assert second.get_by_role('button',name='设为当前样式').count()==1 and page.locator('#profileName').inner_text().endswith('周报 v1')
 shot('absorb')
 # fast apply refreshes status so the rollback button can light up
 assert page.locator('#applyFast').inner_text()=='对齐选中 (4)' and page.locator('#opticalBtn').inner_text()=='美化选中 (4)'
 selected_args=dict(scope='selection',selectedIds=[4,6,8,10],slideId=257,bindingId='work')
 whole_args=dict(scope='slide',selectedIds=[],slideId=257,bindingId='work')
 click('applyFast');page.get_by_text('已微调 7 个对象 ·').wait_for()
 assert got('style_apply_fast',selected_args) and page.locator('#undo').is_enabled() and page.locator('#fastUndo').is_enabled()
 page.locator('#fastUndo').click();page.locator('#confirm button[value=yes]').click()
 assert got('rewind',{})
 page.wait_for_function("document.getElementById('fastFeedback').hidden")
 # keyboard: arrow keys walk the enabled buttons, Escape closes the menu
 page.locator('#absorb').focus()
 for want in ['applyFast','opticalBtn','profileChip','absorb']:
    page.keyboard.press('ArrowRight');assert page.evaluate('document.activeElement.id')==want,want
 # profile menu: switch, rename, delete
 click('profileMenu');menu=page.locator('#profileMenu')
 assert menu.is_visible() and page.locator('#profileChip').get_attribute('aria-expanded')=='true' and menu.locator('.styleRow').count()==2
 shot('profile-menu')
 page.keyboard.press('Escape');assert menu.is_hidden()
 click('profileMenu');menu.locator('.styleRow').nth(1).locator('button').first.click()
 assert got('style_activate',{'id':'s2'}) and menu.is_hidden()
 assert page.locator('#profileName').inner_text()=='备用样式 v1'
 click('profileMenu');menu.get_by_label('重命名「备用样式」').click()
 menu.locator('input').fill('终稿样式');menu.locator('input').press('Enter')
 assert got('style_rename',{'id':'s2','name':'终稿样式'})
 page.wait_for_function("document.getElementById('profileName').textContent==='终稿样式 v1'")
 click('profileMenu');menu.get_by_label('删除「终稿样式」').click();accept()
 assert got('style_delete',{'id':'s2'})
 page.wait_for_function("document.getElementById('profileName').textContent==='默认风格'")
 assert page.locator('#applyFast').is_enabled()
 click('profileMenu');menu.locator('.styleRow').first.locator('button').first.click()
 page.wait_for_function("!document.querySelector('#applyFast').disabled")
 # a running turn locks the toolbar
 page.evaluate("hold=true");send('先预览，不要移动。')
 page.wait_for_function("document.querySelector('#ask').disabled")
 assert disabled('absorb','applyFast','opticalBtn','profileChip')==[True,True,True,True]
 page.evaluate("release()");wait();settled()
 assert disabled('absorb','applyFast','opticalBtn','profileChip')==[False,False,False,False]
 page.evaluate("hold=false")
 # advanced mode: cost, do-not-edit warning, consent off by default
 click('optical');dlg=page.locator('#opticalDlg');dlg.wait_for()
 assert count('optical_prepare')==1 and not page.locator('#consentUpload').is_checked() and page.locator('#uploadRow').is_visible()
 body=dlg.inner_text()
 assert '计算量较大、Token 消耗较高、耗时较长' in body and '预计约 45 秒，约 12000 Token' in body
 assert '正在后台沙盒中计算最优布局，请暂勿对当前页进行大幅度增删，以免触发状态冲突' in body and '完成后可用「回退上轮」撤销' in body
 assert '仅本地几何' in page.locator('#opticalMode').inner_text()
 shot('optical-confirm')
 page.locator('#opticalDlg button[value=cancel]').click();assert dlg.is_hidden() and count('optical_run')==0
 click('optical');dlg.wait_for();page.locator('#opticalDlg button[value=yes]').click()
 assert got('optical_run',{**selected_args,'consentUpload':False,'previewOnly':True})
 strip=page.locator('#opticalStrip');strip.wait_for()
 assert page.locator('#stages li').evaluate_all('els=>els.map(x=>x.dataset.stage)')==['ShadowClone','GeometrySolve','VisualReview','Apply']
 assert stages()==[['准备安全副本','pending','等待'],['优化版面位置','pending','等待'],['检查视觉观感','pending','等待'],['写入画布','pending','等待']]
 assert '仅本地几何' in page.locator('#opticalLabel').inner_text()
 assert disabled('absorb','applyFast','opticalBtn','profileChip')==[True,True,True,True]
 chats=count('chat');page.locator('#ask').fill('运行期间不应发送');page.locator('#ask').press('Enter');page.wait_for_timeout(150)
 assert count('chat')==chats;page.locator('#ask').fill('')
 for event in [('ShadowClone','running',''),('ShadowClone','done',''),('GeometrySolve','running',''),('GeometrySolve','done','无重叠，4 处移动'),('VisualReview','skipped','未授权上传，已跳过视觉评审')]:
    emit('optical',dict(stage=event[0],state=event[1],detail=event[2]))
 page.wait_for_function("document.querySelector('[data-stage=VisualReview]').dataset.state==='skipped'")
 assert stages()==[['准备安全副本','done','完成'],['优化版面位置','done','完成'],['检查视觉观感','skipped','已跳过'],['写入画布','pending','等待']]
 assert '已跳过视觉评审' in page.locator('#opticalDetail').inner_text()
 emit('optical',dict(stage='Apply',state='skipped',detail='preview'))
 def finish_preview(plan_id, scope='selection', visual='reviewed'):
    page.wait_for_function("typeof window.finishOptical==='function'")
    page.evaluate("([planId,scope,visual])=>finishOptical({outcome:'preview_only',visual,moved:1,message:'方案已就绪',critic:{whitespace:8,contrast:9,flow:7,balance:8,summary:'布局清晰'},preview:{planId,scope,bindingId:'work',slideId:257,expiresUtc:new Date(Date.now()+300000).toISOString(),changedObjects:[{id:4,name:'<b>数字</b>',dx:1.25,dy:-2,dw:0,dh:0,fontDelta:1}]}})",[plan_id,scope,visual])
    page.locator('#opticalPreview').wait_for()
    settled()
 emit('optical',dict(stage='VisualReview',state='done',detail='partial:hints_unsatisfied'))
 finish_preview('discard-me',visual='partial:hints_unsatisfied')
 assert '留白 8/10 · 对比 9/10 · 阅读流 7/10 · 平衡 8/10' in page.locator('#previewScores').inner_text()
 assert '已复核，视觉评分未达标' in page.locator('#previewSummary').inner_text() and '布局清晰' in page.locator('#previewSummary').inner_text() and '<b>数字</b> (#4)' in page.locator('#previewChanges').inner_text()
 assert page.locator('#previewChanges b').count()==0 and count('optical_resolve_plan')==0
 assert page.locator('[data-stage=VisualReview] small').inner_text()=='已复核'
 shot('optical-preview')
 page.locator('#previewDiscard').click();assert got('optical_resolve_plan',{'planId':'discard-me','action':'discard'})
 assert page.locator('#opticalPreview').is_hidden() and page.evaluate('window.canvasWrites||0')==0
 page.locator('#opticalStop').click();assert strip.is_hidden()
 # explicit consent for this turn only, cancel mid-run, nothing remembered
 click('optical');dlg.wait_for();assert not page.locator('#consentUpload').is_checked()
 page.locator('#consentUpload').check();assert '上传' in page.locator('#opticalMode').inner_text() and '仅本地几何' not in page.locator('#opticalMode').inner_text()
 page.locator('#opticalDlg button[value=yes]').click();assert got('optical_run',{**selected_args,'consentUpload':True,'previewOnly':True}) and count('optical_run')==2
 strip.wait_for();emit('optical',dict(stage='ShadowClone',state='running',detail=''))
 page.locator('#opticalStop').click();assert got('optical_cancel',{}) and page.locator('#opticalStop').is_disabled()
 page.evaluate("finishOptical({outcome:'cancelled',visual:'',moved:0,message:'已按你的要求停止'})")
 page.wait_for_function("document.getElementById('opticalStop').textContent==='收起'")
 assert '已取消' in page.locator('#opticalDetail').inner_text() and stages()[3][1]=='idle'
 page.locator('#opticalStop').click()
 click('optical');dlg.wait_for();assert not page.locator('#consentUpload').is_checked();page.locator('#opticalDlg button[value=cancel]').click()
 # Selection labels and whole-slide previews follow the canvas even when automatic reference capture is off.
 page.evaluate("document.getElementById('auto').checked=false;events.bridge({payload:{event:'selection',data:{...slide,shapes:[]}}})")
 assert page.locator('#applyFast').inner_text()=='一键对齐' and page.locator('#opticalBtn').inner_text()=='智能美化'
 click('optical');dlg.wait_for();page.locator('#opticalDlg button[value=yes]').click()
 assert got('optical_run',{**whole_args,'consentUpload':False,'previewOnly':True})
 finish_preview('apply-me','slide')
 page.locator('#previewApply').click();assert got('optical_resolve_plan',{'planId':'apply-me','action':'apply'})
 assert page.locator('#opticalPreview').is_hidden() and page.evaluate('window.canvasWrites')==1
 settled()
 page.evaluate('window.finishOptical=null')
 click('optical');dlg.wait_for();page.locator('#opticalDlg button[value=yes]').click()
 finish_preview('stale','slide')
 page.evaluate("events.bridge({payload:{event:'selection',data:{...slide,slideId:256,shapes:[]}}})")
 assert page.locator('#opticalPreview').is_hidden() and count('optical_resolve_plan')==2
 page.evaluate("document.getElementById('auto').checked=true;events.bridge({payload:{event:'selection',data:slide}})")
 # a run started by an agent tool drives the same strip
 for event in [('ShadowClone','running'),('GeometrySolve','failed'),('Apply','failed')]:
    emit('optical',dict(stage=event[0],state=event[1],detail='求解失败' if event[1]=='failed' else ''))
 page.wait_for_function("document.getElementById('opticalStop').textContent==='收起'")
 assert stages()[1][1]=='failed' and stages()[2][1]=='idle' and strip.is_visible()
 page.locator('#opticalStop').click()
 # HITL exit 1: a slim bar that never takes focus or blocks chat
 page.locator('#ask').focus()
 emit('tweak',dict(id='t1',summary=dict(moved=3,fontChanged=2),profile='<b>周报</b>基准'))
 bar=page.locator('#tweakBar');bar.wait_for()
 assert bar.inner_text().startswith('检测到你手动微调了 5 处，是否据此更新样式「<b>周报</b>基准」？') and bar.locator('b').count()==0
 assert page.evaluate('document.activeElement.id')=='ask' and page.locator('dialog[open]').count()==0
 shot('tweak')
 chats=count('chat');send('微调之后继续发送');page.locator('article.answer').last.wait_for();wait()
 assert count('chat')==chats+1 and bar.is_visible() and count('tweak_confirm')==0
 bar.get_by_role('button',name='更新样式').click()
 assert got('tweak_confirm',{'id':'t1'})
 page.wait_for_function("document.getElementById('tweakText').textContent.includes('v2')")
 assert page.locator('#tweakYes').is_hidden() and page.locator('#profileName').inner_text().endswith('周报 v2')
 click('profileMenu');menu.get_by_label('回退「<img src=x onerror="window.pwned=1">周报」的版本').click()
 menu.get_by_role('button',name='v1').click()
 assert got('style_rollback',{'id':'s1','version':1}) and page.locator('#profileName').inner_text().endswith('周报 v1')
 emit('tweak',dict(id='t2',summary=dict(moved=1,fontChanged=0),profile='周报基准'))
 page.get_by_text('检测到你手动微调了 1 处').wait_for();bar.get_by_role('button',name='忽略').click()
 assert got('tweak_dismiss',{'id':'t2'}) and bar.is_hidden() and count('tweak_confirm')==1
 # HITL exit 2: structured card with four options, nothing written, follow-up goes through the normal chat path
 offered=[dict(id='condense',label='精简文字',detail={'说明':'<img src=x>'}),dict(id='split',label='拆分为两页',detail=dict(page1=[4,6],page2=[8])),dict(id='relax_font',label='放宽最小字号',detail=dict(suggestedMinFontPt=10)),dict(id='cancel',label='取消',detail='保持原样')]
 emit('overload',dict(kind='overload',id='o1',reason='无法同时满足 <i>最小字号</i> 与非重叠',metrics=dict(boxes=3,textChars=420,requiredArea=600,availableArea=500,minFontPt=12),violations=[dict(type='overlap',ids=[4,6]),dict(type='margin',ids=[8]),dict(type='overflow',ids=[6]),dict(type='font_too_small',ids=[8])],options=offered))
 over=page.locator('.card[aria-label="页面信息密度过高"]').first;over.wait_for()
 assert over.locator('.opts button').evaluate_all('els=>els.map(x=>x.querySelector("strong").textContent)')==['精简文字','拆分为两页','放宽最小字号','取消']
 text=over.inner_text()
 assert '[object Object]' not in text
 for summary in ['原稿未改动','对象数：3','字数：420','所需面积：600','可用面积：500','最小字号：12',
                 '第 1 页保留 2 项，第 2 页放入 1 项','建议字号下限 10 pt','对象重叠（对象 #4、#6）',
                 '超出安全边距（对象 #8）','内容溢出（对象 #6）','字号低于下限（对象 #8）','保持原样']:
    assert summary in text, summary
 assert '<i>最小字号</i>' in text and '<img src=x>' in text and over.locator('i,img').count()==0
 shot('overload')
 page.evaluate("resolution={action:'split',message:'将拆成两页，原文保持不变。',followUpPrompt:'把第 2 页拆成两页，保留全部文字。'}")
 choose('readonly');chats=count('chat')
 over.get_by_role('button',name='拆分为两页').click()
 assert got('overload_resolve',{'id':'o1','option':'split'})
 page.wait_for_function("ops.filter(x=>x.op==='chat').length==="+str(chats+1));wait()
 turn=last('chat');assert turn['prompt']=='把第 2 页拆成两页，保留全部文字。' and turn['allow']==False and page.locator('#modeReadonly').is_checked()
 choose('controlled')
 assert not page.evaluate("ops.some(x=>x.op==='approve')") and over.locator('.opts').count()==0 and '已生成后续指令并交给对话' in over.inner_text() and '原稿未改动。' not in over.inner_text()
 page.evaluate("resolution=null")
 emit('overload',dict(kind='overload',id='o2',reason='版面过密',metrics={},violations=[],options=offered))
 again=page.locator('.card[aria-label="页面信息密度过高"]').nth(1);again.wait_for()
 chats=count('chat');again.get_by_role('button',name='取消').click()
 assert got('overload_resolve',{'id':'o2','option':'cancel'}) and page.locator('.card[aria-label="页面信息密度过高"]').count()==1 and count('chat')==chats
 # a typed draft is never overwritten by a follow-up prompt
 emit('overload',dict(kind='overload',id='o3',reason='版面过密',metrics={},violations=[],options=offered))
 third=page.locator('.card[aria-label="页面信息密度过高"]').nth(1);third.wait_for()
 page.evaluate("resolution={action:'condense',message:'已选择精简。',followUpPrompt:'把第 2 页文字精简到 80 字。'}")
 page.locator('#ask').fill('我正在写的草稿');chats=count('chat');third.get_by_role('button',name='精简文字').click()
 third.get_by_text('后续指令未自动发送').wait_for()
 assert page.locator('#ask').input_value()=='我正在写的草稿' and count('chat')==chats
 assert '后续指令待发送' in third.inner_text() and '原稿未改动。' not in third.inner_text()
 emit('overload',dict(kind='overload',id='o4',reason='版面过密',metrics={},violations=[],options=offered))
 relaxed=page.locator('.card[aria-label="页面信息密度过高"]').last
 page.evaluate("resolution={action:'relax_font',message:'已放宽字号并应用，调整了 2 个对象。'}")
 relaxed.get_by_role('button',name='放宽最小字号').click()
 relaxed.get_by_text('已放宽字号并应用',exact=False).wait_for()
 assert '原稿未改动。' not in relaxed.inner_text() and count('chat')==chats
 # narrow window: nothing overflows
 for width,height in [(355,455),(438,785)]:
    page.set_viewport_size({'width':width,'height':height})
    assert page.evaluate("document.documentElement.scrollWidth<=innerWidth&&document.querySelector('#quick').scrollWidth<=document.querySelector('#quick').clientWidth"),width
    shot('narrow-'+str(width))
 # consent is never stored: reload, open again, still unchecked and nothing in web storage
 page.locator('#ask').fill('');page.reload();click('attach');page.wait_for_function("!document.querySelector('#opticalBtn').disabled")
 click('optical');page.locator('#opticalDlg').wait_for()
 assert not page.locator('#consentUpload').is_checked() and '仅本地几何' in page.locator('#opticalMode').inner_text()
 assert page.evaluate("Object.keys(localStorage).every(k=>k==='consent-dialog-120')&&sessionStorage.length===0")
 page.locator('#opticalDlg button[value=cancel]').click()
 # a lost binding stops both writers until the copy is reconnected
 emit('selection',dict(lost=True,error='目标关闭'))
 page.wait_for_function("document.querySelector('#opticalBtn').disabled")
 assert disabled('absorb','applyFast','opticalBtn')==[False,True,True] and '失效' in page.locator('#opticalBtn').get_attribute('title')
 click('files');click('reconnect');page.wait_for_function("!document.querySelector('#opticalBtn').disabled")
 # a read-only original offers only the local run and keeps absorb, but not apply
 click('files');click('connect');page.locator('#documentList button').nth(1).click()
 page.wait_for_function("document.getElementById('modeLabel').textContent==='只读'")
 assert disabled('absorb','applyFast','opticalBtn')==[False,True,False] and '只读' in page.locator('#applyFast').get_attribute('title')
 page.evaluate("prepare={canUpload:false,reason:'原件只读，页面不会上传',notice:[],estimate:{seconds:20,tokens:0}}")
 click('optical');page.locator('#opticalDlg').wait_for()
 assert page.locator('#uploadRow').is_hidden() and not page.locator('#consentUpload').is_checked()
 mode=page.locator('#opticalMode').inner_text();assert '仅本地几何' in mode and '原件只读，页面不会上传' in mode
 page.evaluate("document.getElementById('consentUpload').checked=true")
 page.locator('#opticalDlg button[value=yes]').click();assert got('optical_run',{**selected_args,'bindingId':'original','consentUpload':False,'previewOnly':True})
 page.evaluate("finishOptical({outcome:'preview_only',visual:'',moved:0,message:'只读原件，未写入。'})")
 page.wait_for_function("document.getElementById('opticalStop').textContent==='收起'")
 assert '仅预览，原稿未改动' in page.locator('#opticalDetail').inner_text() and not page.evaluate("ops.some(x=>x.op==='style_apply_fast')")
 assert not errors,errors
 print('v2.1 interaction layer passed',page.evaluate("ops.length"),'calls')
 # permission layer: three-tier mode, live approval cards, strong-warning full-tools flow. Synthetic host only.
 page.set_viewport_size({'width':438,'height':785});page.goto(url+'/src/')
 def pc(i):return page.locator('.perm[data-perm-id="'+i+'"]')
 def radios():return page.evaluate("[...document.querySelectorAll('#allow input')].map(x=>[x.value,x.checked,x.matches(':disabled')])")
 def label():return page.locator('#modeLabel').inner_text()
 def btns(card):return card.locator('.permBtns button').evaluate_all('els=>els.map(x=>x.textContent)')
 def decided(i,d):return got('permission_decide',{'id':i,'decision':d})
 def card(i,risk='regular',**kw):
    emit('permission',dict(dict(id=i,tool='text_edit',risk=risk,title='修改标题 '+i,summary='将把标题改为「季度回顾」',canCopyAllow=True),**kw));pc(i).wait_for()
 def idle_focus():return page.evaluate("!document.activeElement.closest('.perm')")
 # default: controlled, full tools locked, label says so
 assert label()=='受控编辑' and radios()==[['readonly',False,False],['controlled',True,False],['full_tools',False,True]]
 assert page.locator('#copyChip').is_hidden() and page.locator('.perm').count()==0
 click('attach');page.wait_for_function("!document.querySelector('#opticalBtn').disabled")
 send('先改一下标题。');wait()
 t=last('chat');assert (t['mode'],t['allow'],t['fullToolsConfirmed'])==('controlled',True,False),t
 choose('readonly');assert label()=='只读'
 send('只检查，不要改。');wait()
 t=last('chat');assert (t['mode'],t['allow'],t['fullToolsConfirmed'])==('readonly',False,False),t
 choose('controlled');assert label()=='受控编辑'
 # a read-only original forces read-only and locks the selector
 click('files');click('connect');page.locator('#documentList button').nth(1).click()
 page.wait_for_function("document.getElementById('modeLabel').textContent==='只读'")
 assert radios()==[['readonly',True,True],['controlled',False,True],['full_tools',False,True]]
 send('检查原件');wait()
 t=last('chat');assert (t['mode'],t['allow'],t['fullToolsConfirmed'])==('readonly',False,False),t
 click('files');click('attach');page.wait_for_function("document.getElementById('modeLabel').textContent==='受控编辑'")
 assert radios()[1]==['controlled',True,False]
 # regular card: no focus theft, three buttons, escaped text, targets, correct payloads
 page.locator('#ask').focus()
 card('p1',summary='将把标题改为「<b>季度回顾</b>」',detail=dict(slideId=257,ids=[4,8],refNo=2))
 c=pc('p1');assert idle_focus() and page.evaluate("document.activeElement.id")=='ask'
 assert c.get_attribute('role')=='alertdialog' and c.get_attribute('aria-modal')=='false' and c.get_attribute('aria-labelledby')
 assert btns(c)==['允许一次','本次副本放行','拒绝']
 ct=c.inner_text();assert '修改标题 p1' in ct and '<b>季度回顾</b>' in ct and c.locator('b').count()==0
 assert '幻灯片 ID 257' in ct and '#4 #8' in ct and '@2' in ct and '每次都需确认' not in ct
 shot('perm-regular')
 c.get_by_role('button',name='本次副本放行').click();assert decided('p1','copy_allow')
 page.wait_for_function("document.querySelector('.perm[data-perm-id=p1]').classList.contains('done')")
 assert c.locator('button').count()==0 and '副本放行' in c.inner_text() and '本次副本放行' not in c.inner_text()
 assert page.locator('#copyChip').is_visible() and page.locator('#copyChip').inner_text()=='副本放行中 ×' and label()=='受控编辑·副本放行中'
 page.locator('#copyChip').click();assert got('permission_revoke',{})
 page.wait_for_function("document.getElementById('copyChip').hidden");assert label()=='受控编辑'
 # the chip follows host state: events, status refresh after a turn, and a cleared state with its reason
 emit('permission_state',dict(copyAllow=True));page.wait_for_function("!document.getElementById('copyChip').hidden")
 assert label()=='受控编辑·副本放行中'
 emit('permission_state',dict(copyAllow=False,reason='已切换到另一份文稿'));page.wait_for_function("document.getElementById('copyChip').hidden")
 assert label()=='受控编辑' and '已切换到另一份文稿' in page.locator('#notice').inner_text()
 page.evaluate("info.permission={...info.permission,copyAllow:true}");send('再看一眼。');wait()
 assert page.locator('#copyChip').is_visible() and label()=='受控编辑·副本放行中'
 page.evaluate("info.permission={...info.permission,copyAllow:false}");emit('permission_state',dict(copyAllow=False))
 card('p2');page.get_by_role('button',name='允许一次').click();assert decided('p2','allow_once')
 page.wait_for_function("document.querySelector('.perm[data-perm-id=p2]').classList.contains('done')")
 assert '允许一次' in pc('p2').inner_text() and page.locator('#copyChip').is_hidden()
 card('p3');pc('p3').get_by_role('button',name='拒绝').click();assert decided('p3','deny')
 page.wait_for_function("document.querySelector('.perm[data-perm-id=p3]').classList.contains('done')")
 assert '已拒绝' in pc('p3').inner_text()
 emit('permission',dict(id='p4',risk='regular',title='无副本放行',summary='x',canCopyAllow=False));pc('p4').wait_for()
 assert btns(pc('p4'))==['允许一次','拒绝']
 # the host must acknowledge: an error or an empty reply leaves the card pending and usable
 page.evaluate("decideFail=true");pc('p4').get_by_role('button',name='允许一次').click()
 page.get_by_text('主机拒绝了这项决定').wait_for();assert btns(pc('p4'))==['允许一次','拒绝'] and not pc('p4').locator('button:disabled').count()
 page.evaluate("decideFail=false;decideReply={}");pc('p4').get_by_role('button',name='允许一次').click()
 page.get_by_text('主机未确认这项决定').wait_for();assert not pc('p4').locator('button:disabled').count() and 'done' not in pc('p4').get_attribute('class')
 page.evaluate("decideReply=null");pc('p4').get_by_role('button',name='拒绝').click();decided('p4','deny')
 # high risk and script: no copy-allow even if the host offers it, always-confirm line, red label, no default allow focus
 script=chr(36)+"s='<img src=x onerror=\"window.pwned=1\">'\n"+"\n".join('Write-Host line'+str(i) for i in range(60))+"\nRemove-Item C:\\Temp\\* -Recurse"
 page.locator('#ask').focus()
 card('h1','high',summary='将删除第 3 页',detail=dict(slideId=258),warning='<i>删除后只能通过回退找回</i>')
 card('s1','script',summary='将通过 PowerShell 修改对象',detail=dict(slideId=257,ids=[4,8]),script=script)
 card('w1','something-new')
 h,s1,w=pc('h1'),pc('s1'),pc('w1')
 assert idle_focus() and page.evaluate("document.activeElement.id")=='ask'
 for k in (h,s1,w):
    assert btns(k)==['允许一次','拒绝'] and '本次副本放行' not in k.inner_text(),btns(k)
    assert k.locator('strong.always').inner_text()=='每次都需确认。' and k.locator('.risk').inner_text() in ('高风险','脚本 · 高风险')
    assert page.evaluate("e=>getComputedStyle(e.querySelector('.risk')).backgroundColor",k.element_handle())=='rgb(166, 49, 32)'
 assert h.locator('i').count()==0 and '<i>删除后只能通过回退找回</i>' in h.inner_text() and '具本机用户权限' not in h.inner_text()
 pre=s1.locator('pre');assert pre.text_content()==script and pre.evaluate("e=>e.querySelector('*')===null")
 assert page.locator('img').count()==0 and page.evaluate('window.pwned')is None
 assert '具本机用户权限，外部副作用不可回退' in s1.inner_text() and '幻灯片 ID 257' in s1.inner_text() and '#4 #8' in s1.inner_text()
 assert pre.evaluate("e=>{const s=getComputedStyle(e);return /monospace/i.test(s.fontFamily)&&s.overflowY==='auto'&&e.scrollHeight>e.clientHeight&&e.tabIndex===0}")
 shot('perm-script')
 # Escape never decides, from the card or from anywhere else; Tab reaches the script, then the buttons
 pre.focus();page.keyboard.press('Escape');page.keyboard.press('Tab')
 assert page.evaluate("document.activeElement.textContent")=='允许一次'
 page.keyboard.press('Escape');page.locator('body').press('Escape');page.wait_for_timeout(150)
 assert not page.evaluate("ops.some(x=>x.op==='permission_decide'&&['h1','s1','w1'].includes(x.args.id))")
 assert pc('s1').locator('button:disabled').count()==0 and pc('s1').get_attribute('role')=='alertdialog'
 s1.get_by_role('button',name='拒绝').click();assert decided('s1','deny')
 page.wait_for_function("document.querySelector('.perm[data-perm-id=s1]').classList.contains('done')")
 assert '已拒绝' in pc('s1').inner_text() and pc('s1').locator('pre').count()==0
 h.get_by_role('button',name='允许一次').click();assert decided('h1','allow_once')
 w.get_by_role('button',name='拒绝').click();assert decided('w1','deny')
 # cancel from the host disables the card and keeps what was asked
 card('c1',detail=dict(slideId=257));emit('permission_cancel',dict(id='c1'));emit('permission_cancel',dict(id='nope'))
 page.wait_for_function("document.querySelector('.perm[data-perm-id=c1]').classList.contains('cancelled')")
 assert '已取消' in pc('c1').inner_text() and pc('c1').locator('button:not(:disabled)').count()==0 and not page.evaluate("ops.some(x=>x.op==='permission_decide'&&x.args.id==='c1')")
 # queue: arrival order, position tags, decisions routed by id, a duplicate id ignored
 n=page.locator('.perm').count()
 card('q1');card('q2','high');emit('permission',dict(id='q1',risk='regular',title='重复',summary='x'))
 assert page.locator('.perm').count()==n+2 and page.locator('.perm').evaluate_all("els=>els.slice(-2).map(x=>x.dataset.permId+':'+x.querySelector('.queueTag').textContent)")==['q1:待确认 1/2','q2:待确认 2/2']
 pc('q2').get_by_role('button',name='拒绝').click();assert decided('q2','deny')
 page.wait_for_function("document.querySelector('.perm[data-perm-id=q1] .queueTag').textContent===''")
 pc('q1').get_by_role('button',name='允许一次').click();assert decided('q1','allow_once')
 # while a turn runs: cards stay decidable, the revoke chip works, the selector is locked; a card left open when the turn ends is closed
 page.evaluate("hold=true");send('运行中的一轮');page.wait_for_function("document.querySelector('#ask').disabled")
 assert page.locator('#modeControlled').is_disabled() and page.locator('#modeFull').is_disabled()
 card('r1');pc('r1').get_by_role('button',name='允许一次').click();assert decided('r1','allow_once')
 emit('permission_state',dict(copyAllow=True));page.wait_for_function("!document.getElementById('copyChip').hidden")
 assert page.locator('#copyChip').is_enabled();n=count('permission_revoke');page.locator('#copyChip').click()
 page.wait_for_function("document.getElementById('copyChip').hidden");assert count('permission_revoke')==n+1
 card('r2');page.evaluate("release()");wait();page.evaluate("hold=false")
 page.wait_for_function("document.querySelector('.perm[data-perm-id=r2]').classList.contains('cancelled')")
 assert pc('r2').locator('button:not(:disabled)').count()==0 and '已取消' in pc('r2').inner_text()
 # full tools: locked until the strong warning is acknowledged with the exact phrase
 assert radios()[2]==['full_tools',False,True]
 click('settings');sw=page.locator('#fullSwitch');assert not sw.is_checked();sw.click()
 dlg=page.locator('#fullDlg');dlg.wait_for();go=page.locator('#fullGo');box=page.locator('#fullConfirm')
 body=dlg.inner_text()
 assert all(x in body for x in ['绕过逐项确认','PowerShell','文件工具','无法回退','工作副本','ENABLE-FULL-TOOLS']),body
 assert go.is_disabled() and page.evaluate("document.activeElement.value")=='cancel' and not sw.is_checked()
 for wrong in ['enable-full-tools','ENABLE-FULL-TOOLS ','ENABLE FULL TOOLS','ENABLE-FULL-TOOL']:
    box.fill(wrong);assert go.is_disabled(),wrong
 box.fill('ENABLE-FULL-TOOLS');assert go.is_enabled()
 page.keyboard.press('Escape');assert dlg.is_hidden() and count('permission_full_tools')==0 and page.locator('#modeFull').is_disabled() and not sw.is_checked()
 sw.click();dlg.wait_for();assert box.input_value()=='' and go.is_disabled();page.locator('#fullDlg button[value=cancel]').click()
 assert dlg.is_hidden() and count('permission_full_tools')==0 and not sw.is_checked()
 sw.click();dlg.wait_for();box.fill('ENABLE-FULL-TOOLS');shot('perm-full-dialog');go.click()
 assert got('permission_full_tools',{'enable':True,'confirm':'ENABLE-FULL-TOOLS'})
 page.wait_for_function("!document.getElementById('modeFull').disabled");assert sw.is_checked() and dlg.is_hidden()
 assert label()=='受控编辑' and radios()[1][1]==True and radios()[2][1]==False
 click('close')
 choose('full_tools');assert label()=='显式全工具' and radios()[2]==['full_tools',True,False]
 assert page.evaluate("document.querySelector('.compose').dataset.mode")=='full_tools'
 assert page.evaluate("getComputedStyle(document.getElementById('modeLabel')).backgroundColor")=='rgb(166, 49, 32)'
 shot('perm-full')
 send('全工具模式下改一下。');wait()
 t=last('chat');assert (t['mode'],t['allow'],t['fullToolsConfirmed'])==('full_tools',True,True),t
 click('settings');sw.click();assert got('permission_full_tools',{'enable':False,'confirm':''})
 page.wait_for_function("document.getElementById('modeFull').disabled");assert not sw.is_checked() and label()=='受控编辑'
 click('close');send('关闭后恢复受控。');wait()
 t=last('chat');assert (t['mode'],t['allow'],t['fullToolsConfirmed'])==('controlled',True,False),t
 # nothing about approval, consent or copy-allow survives a reload
 emit('permission_state',dict(copyAllow=True));page.wait_for_function("!document.getElementById('copyChip').hidden")
 card('z1','script',script='x');page.reload();click('attach');page.wait_for_function("!document.querySelector('#opticalBtn').disabled")
 assert page.locator('#copyChip').is_hidden() and page.locator('.perm').count()==0 and label()=='受控编辑' and page.locator('#modeFull').is_disabled()
 assert page.evaluate("Object.keys(localStorage).every(k=>k==='consent-dialog-120')&&sessionStorage.length===0")
 # coexistence: consent dialog, tweak bar and overload card with an open script card; nothing overflows and the contact line stays whole
 page.evaluate("localStorage.removeItem('consent-dialog-120')");page.locator('#ask').fill('需要同意的一轮');page.locator('#ask').press('Enter')
 page.locator('#confirm').wait_for();card('k1','script',summary='将通过 PowerShell 修改对象',detail=dict(slideId=257,ids=[4]),script=script)
 assert page.locator('#confirm').is_visible() and pc('k1').count()==1
 page.locator('#confirm button[value=cancel]').click();page.locator('#confirm').wait_for(state='hidden')
 page.evaluate("localStorage.setItem('consent-dialog-120','yes')");page.locator('#ask').fill('')
 emit('tweak',dict(id='t9',summary=dict(moved=3,fontChanged=2),profile='周报基准'))
 emit('overload',dict(kind='overload',id='o9',reason='版面过密',metrics={},violations=['对象重叠'],options=offered))
 page.locator('#tweakBar').wait_for();page.locator('.card[aria-label="页面信息密度过高"]').wait_for()
 for width,height in [(438,785),(355,455),(355,640)]:
    page.set_viewport_size({'width':width,'height':height})
    page.evaluate("document.getElementById('timeline').scrollTop=0")
    assert page.evaluate("document.documentElement.scrollWidth<=innerWidth"),width
    assert page.evaluate("[...document.querySelectorAll('#conversation .card')].every(c=>{const r=c.getBoundingClientRect();return r.left>=0&&r.right<=innerWidth})"),width
    assert page.evaluate("(()=>{const p=document.querySelector('.perm pre');return p.scrollWidth<=p.clientWidth+1})()"),width
    note=contact.bounding_box()
    assert contact.inner_text()=='Contact：Milo Zhuang' and note['x']>=0 and note['x']+note['width']<=width and note['y']>=0 and note['y']+note['height']<=height,(width,note)
    assert page.evaluate("(()=>{const r=document.getElementById('contact').getBoundingClientRect(),e=document.elementFromPoint(r.x+r.width/2,r.y+r.height/2);return e&&e.closest('#contact')!==null})()"),width
    assert page.evaluate("document.getElementById('contact').scrollWidth<=document.getElementById('contact').clientWidth")
    if height>=640:assert page.locator('#timeline').bounding_box()['height']>=60,width
    shot('perm-narrow-'+str(width))
 pc('k1').scroll_into_view_if_needed();assert pc('k1').is_visible()
 pc('k1').get_by_role('button',name='拒绝').click();assert decided('k1','deny')
 assert not errors,errors
 print('permission layer passed',page.evaluate("ops.length"),'calls')
 # Switch documents with live shape and workbook refs, a template, pasted data and an image.
 page.set_viewport_size({'width':438,'height':785})
 page.goto(url+'/src/')
 click('new')
 def add_document_inputs():
    click('pin')
    click('attachMenu');click('localExcel');click('keepExcel')
    click('attachMenu');click('image')
    click('attachMenu');click('template')
    page.evaluate("""()=>{const dt=new DataTransfer();dt.setData('text/plain',LiveData.tsv(LiveData.example));document.querySelector('#ask').dispatchEvent(new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}));}""")
    assert page.locator('#refs .chip').count()==5
 def reset_after_switch():
    page.wait_for_function("document.querySelectorAll('#refs .chip').length===0 && !info.profile.templateName")
    assert page.locator('#ask').input_value()==''
    click('pin')
    assert page.locator('#refs [data-ref="1"]').count()==1
    assert page.evaluate('dataRefs.length===0 && rows===null && imagePath===null')
    click('attachMenu');click('clearRefs')
 for op in ['open','attach','new','connect']:
    add_document_inputs()
    click('files');click(op)
    if op=='connect':page.locator('#documentList button').nth(1).click()
    reset_after_switch()
 # Explicit Excel finish retains the control while the editor is still active.
 click('files');click('new')
 page.evaluate("window.editorOpen=true;events.bridge({payload:{event:'excel_state',data:{state:'editing',slideId:257,sourceId:4,chartIds:[]}}})")
 click('finishExcel');assert page.locator('#finishExcel').is_visible()
 page.evaluate('window.editorOpen=false');click('finishExcel')
 page.locator('#syncExcel').wait_for();assert page.locator('#finishExcel').is_hidden()
 # An automatically created first copy carries the user's input into the first turn.
 page.goto(url+'/src/')
 click('attachMenu');click('image')
 send('在新页插入附图');accept()
 page.locator('article.answer').first.wait_for();wait()
 assert last('chat')['imagePath']=='figure.png'
 assert not errors,errors
 print('document reset and embedded Excel interactions passed')

 # Switch the live UI in place, including open controls, with real bridge message shapes.
 page.goto(url+'/src/')
 language=page.locator('header .language-toggle')
 def check_language(lang,button=None):
    button=language if button is None else button
    assert page.locator('html').get_attribute('lang')==lang
    english=lang=='en'
    name='切换为中文' if english else 'Switch to English'
    assert button.inner_text()==('中文' if english else 'EN')
    assert button.get_attribute('lang')==('zh-CN' if english else 'en')
    assert button.get_attribute('aria-label')==button.get_attribute('title')==name
 def english_ui(selector,*data):
    node=page.locator(selector)
    content=node.evaluate('''root=>[root.innerText,...[root,...root.querySelectorAll('*')].flatMap(e=>{
      if(!e.getClientRects().length||e.closest('.language-toggle'))return [];
      return ['title','aria-label','placeholder'].map(a=>e.getAttribute(a)||'');
    })].join('\\n')''')
    for value in ('中文',*data):content=content.replace(value,'')
    assert not re.search(r'[\u3400-\u9fff]',content),(selector,content)
 def switch_to(lang,button=None):
    (language if button is None else button).click()
    check_language(lang,button)
    assert page.evaluate("localStorage.getItem('powerpoint-live.language')")==lang
 def modal_language(selector):return page.locator(selector+' .language-toggle')
 check_language('zh-CN')
 switch_to('en')
 assert 'Edit slides with Claude' in page.locator('#welcome').inner_text()
 for selector in ('header','#welcome','footer'):english_ui(selector)
 assert contact.inner_text()=='Contact: Milo Zhuang'
 page.reload()
 check_language('en')
 assert page.evaluate("localStorage.getItem('powerpoint-live.language')")=='en'
 click('files')
 assert page.locator('#files button').all_inner_texts()==[
    'Copy current PowerPoint deck','Open a .pptx as a copy','Connect to open original (read only)',
    'New blank presentation','Save working copy','Save as PPTX','Export PDF','Reconnect working copy','Export diagnostic logs']
 english_ui('#files')
 click('open');page.locator('#ready').wait_for()
 assert page.locator('#summary').inner_text()=='2 slides · 11 objects · Working copy'
 assert page.evaluate('pickerLanguage.at(-1)') is True
 assert 'Get started in three steps' in page.locator('#ready').inner_text()
 assert page.locator('#readySteps li').count()==3 and page.locator('#scenarios button').count()==4
 assert '4 objects selected' in page.locator('#selectionHint').inner_text()
 assert page.locator('#quick>button').all_inner_texts()==['Learn style','Align selected (4)','Beautify selected (4)','Default style']
 assert page.locator('#source option').all_text_contents()==['Excel data source','Editable source table + chart','Native chart only','Chart from selected table']
 english_ui('#ready');english_ui('#quick');english_ui('header','经营分析.pptx','经营分析-Live-abcd12.pptx')
 click('profileMenu')
 assert 'built-in rules' in page.locator('#profileMenu').inner_text();english_ui('#profileMenu')
 page.keyboard.press('Escape')
 page.locator('#scenarioRefine').click();page.locator('#scenarioChart').click()
 draft=page.locator('#ask').input_value()
 assert 'refine the layout' in draft and 'create a comparison chart' in draft
 page.locator('#scenarioLearn').click();settled()
 assert page.evaluate('pickerLanguage.at(-1)') is True
 assert count('chat')==0
 click('pin')
 assert '@1 · Slide 2' in page.locator('#refs').inner_text()
 page.locator('#source').select_option('excel_pair')
 switch_to('zh-CN')
 assert '@1 · 第 2 页' in page.locator('#refs').inner_text()
 assert page.locator('#ask').input_value()==draft and page.locator('#source').input_value()=='excel_pair'
 assert page.locator('#source option[value=excel_pair]').text_content()=='附带可编辑源表 + 图表'
 page.locator('#scenarioRefine').click()
 assert page.locator('#ask').input_value().endswith('先给我看调整建议。')
 switch_to('en')
 page.locator('#ask').fill('')
 click('attachMenu');english_ui('#attachMenu');click('clearRefs')
 click('follow');assert page.locator('#dockText').inner_text()=='Paused'
 assert page.locator('#follow').get_attribute('title')=='Resume docking'
 click('follow');assert page.locator('#dockText').inner_text()=='Docked'
 emit('excel_state',dict(state='editing',slideId=257,sourceId=4,chartIds=[],message='请按 Enter 提交单元格，再单击当前幻灯片空白处退出 Excel。'))
 assert page.locator('#finishExcel').inner_text()=='Finish Excel editing';english_ui('#sourceState')
 emit('excel_state',dict(state='pending',slideId=257,sourceId=4,chartIds=[6]))
 assert page.locator('#syncExcel').inner_text()=='Refresh chart';english_ui('#sourceState')
 emit('excel_state',None)
 click('settings')
 assert 'PowerPoint preferences' in page.locator('#settings').inner_text()
 assert 'Version 2.1.0.' in page.locator('#info').inner_text()
 assert page.locator('#kind option').all_text_contents()==['Column','Bar','Line','Area','Pie','Doughnut','Stacked column','Stacked bar','Combo','Scatter']
 english_ui('#settings')
 page.locator('#prefs').fill('保留我的偏好')
 switch_to('zh-CN',modal_language('#settings'))
 assert 'PPT 操作偏好' in page.locator('#settings').inner_text()
 switch_to('en',modal_language('#settings'))
 assert page.locator('#prefs').input_value()=='保留我的偏好'
 page.locator('#fullSwitch').click()
 full=page.locator('#fullDlg');full.wait_for();english_ui('#fullDlg')
 page.locator('#fullConfirm').fill('ENABLE-FULL-TOOLS')
 switch_to('zh-CN',modal_language('#fullDlg'))
 assert page.locator('#fullGo').is_enabled() and page.locator('#fullConfirm').input_value()=='ENABLE-FULL-TOOLS'
 switch_to('en',modal_language('#fullDlg'))
 assert page.locator('#fullGo').inner_text()=='Enable full tools'
 page.locator('#fullDlg button[value=cancel]').click()
 click('close')
 click('optical');page.locator('#opticalDlg').wait_for();english_ui('#opticalDlg')
 page.locator('#opticalDlg button[value=yes]').click()
 page.wait_for_function("typeof window.finishOptical==='function'")
 assert [s[0] for s in stages()]==['Prepare safe copy','Optimize layout','Visual review','Apply to slide']
 assert page.locator('#opticalStop').inner_text()=='Cancel';english_ui('#opticalStrip')
 emit('optical',dict(stage='GeometrySolve',state='running',detail=''))
 switch_to('zh-CN');assert stages()[1]==['优化版面位置','running','进行中']
 switch_to('en');assert stages()[1]==['Optimize layout','running','In progress']
 page.evaluate("finishOptical({outcome:'preview_only',moved:1,visual:'partial:hints_unsatisfied',message:'方案已就绪，等待确认。',critic:{whitespace:8,contrast:9,flow:7,balance:8,summary:'模型评语'},preview:{planId:'bilingual',scope:'selection',bindingId:'work',slideId:257,expiresUtc:new Date(Date.now()+300000).toISOString(),changedObjects:[{id:4,name:'只读',dx:1,dy:2,dw:3,dh:4,fontDelta:1}]}})")
 page.locator('#opticalPreview').wait_for()
 assert page.locator('#previewScores').inner_text()=='Whitespace 8/10 · Contrast 9/10 · Reading flow 7/10 · Balance 8/10'
 assert '只读 (#4)' in page.locator('#previewChanges').inner_text() and '模型评语' in page.locator('#previewSummary').inner_text()
 english_ui('#opticalPreview','只读','模型评语');english_ui('#opticalStrip')
 switch_to('zh-CN');assert '选中对象预览' in page.locator('#previewTitle').inner_text()
 switch_to('en');page.locator('#previewDiscard').click()
 assert got('optical_resolve_plan',dict(planId='bilingual',action='discard'))
 page.locator('#opticalStop').click()
 click('applyFast');page.locator('#fastFeedback').wait_for();english_ui('#fastFeedback')
 assert page.locator('#fastUndo').inner_text()=='Undo'
 emit('tweak',dict(id='translated-tweak',profile='只读',summary=dict(moved=1,fontChanged=1)))
 english_ui('#tweakBar','只读');assert page.locator('#tweakYes').inner_text()=='Update style'
 page.locator('#tweakNo').click();assert got('tweak_dismiss',dict(id='translated-tweak'))
 emit('overload',dict(id='translated-overload',reason='当前页信息密度过高，在保持可读性的前提下无法排出不重叠、不越界的版面。建议精简文字，或拆分为两页。',
    metrics=dict(boxes=3,textChars=420,requiredArea=600,availableArea=500,minFontPt=12),
    violations=[dict(type='overlap',ids=[4,6]),dict(type='text_width',ids=[8])],
    options=[{**choice,'detail':None} if choice['id']=='condense' else choice for choice in offered]))
 over=page.get_by_role('group',name='Slide is too dense');over.wait_for();english_ui('.card[aria-label="Slide is too dense"]')
 assert over.locator('.opts strong').all_inner_texts()==['Shorten text','Split into two slides','Use smaller fonts','Cancel']
 assert over.locator('li').all_inner_texts()==['Overlapping objects (objects #4, #6)','Text box too narrow (object #8)']
 page.evaluate("resolution={message:'已放宽字号并应用，调整了 2 个对象。'}")
 over.get_by_role('button',name='Use smaller fonts').click()
 over.get_by_text('Applied a smaller minimum font size').wait_for();english_ui('.card[aria-label="Slide is too dense"]')
 emit('permission',dict(id='translated-perm',tool='mcp__ppt_live__text_edit',risk='regular',title='text_edit',
    summary='将修改：页标识 257，对象 #4。',detail=dict(slideId=257,ids=[4]),canCopyAllow=True))
 assert pc('translated-perm').get_by_text('Edit text',exact=True).is_visible()
 assert pc('translated-perm').locator('.sum').inner_text()=='This will edit slide ID 257 · object #4.'
 assert pc('translated-perm').locator('.where').inner_text()=='Target: Slide ID 257 · Object #4'
 english_ui('[data-perm-id="translated-perm"]')
 switch_to('zh-CN');assert pc('translated-perm').get_by_role('button',name='允许一次').is_enabled()
 switch_to('en');pc('translated-perm').get_by_role('button',name='Allow for this copy').click()
 assert got('permission_decide',dict(id='translated-perm',decision='copy_allow'))
 assert pc('translated-perm').get_attribute('aria-label')=='Permission history'
 assert page.locator('#copyChip').inner_text()=='Copy approved ×';english_ui('#permission')
 emit('permission_state',dict(copyAllow=False,reason='已撤销副本放行。'))
 english_ui('#notice');assert page.locator('#copyChip').is_hidden()
 emit('permission',dict(id='translated-risk',tool='mcp__ppt_live__powershell_com',risk='script',title='通过 PowerShell 操作 PowerPoint',
    summary='将在本机运行下面的脚本。',warning='具本机用户权限，外部副作用不可回退。',script='# 脚本示例'))
 english_ui('[data-perm-id="translated-risk"]','脚本示例')
 pc('translated-risk').get_by_role('button',name='Deny').click()
 assert got('permission_decide',dict(id='translated-risk',decision='deny'))
 for width in (355,438):
    page.set_viewport_size({'width':width,'height':715})
    assert page.evaluate('''()=>{
     const head=[...document.querySelectorAll('header button')].map(e=>e.getBoundingClientRect());
     const inside=r=>r.left>=0&&r.right<=innerWidth&&r.width>0;
     return document.documentElement.scrollWidth<=innerWidth&&head.every(inside)&&
       head.every((r,i)=>!i||head[i-1].right<=r.left)&&
       inside(document.querySelector('#contact').getBoundingClientRect())&&
       ['.compose','#quick','#actions'].every(q=>{const e=document.querySelector(q);return e.scrollWidth<=e.clientWidth+1;});
    }'''),width
 page.evaluate('authFailure=true')
 send('这个草稿保持原样')
 login=page.locator('article.error').last;login.get_by_text('Diagnostic details').wait_for()
 assert 'Run claude in a terminal' in login.inner_text() and 'secret=opaque' not in login.text_content()
 assert page.locator('#ask').input_value()=='这个草稿保持原样'
 switch_to('zh-CN');assert 'Claude Code 需要登录' in login.inner_text()
 switch_to('en');page.evaluate('authFailure=false')
 login.get_by_role('button',name='Reconnect').click()
 page.locator('#ask').press('Enter');wait()
 assert '已对齐 4 个数字，月份标签保持原位。' in page.locator('article.answer').last.inner_text()
 page.evaluate('info.claude=false')
 click('files');click('reconnect');page.locator('#cli').get_by_text('Claude Code not found').wait_for()
 send('仍需保留')
 page.locator('#notice').get_by_text('Claude Code could not be found.',exact=False).wait_for()
 english_ui('#notice')
 switch_to('zh-CN')
 assert contact.inner_text()=='Contact：Milo Zhuang' and '找不到 Claude Code' in page.locator('#notice').inner_text()
 assert page.locator('#ask').input_value()=='仍需保留'
 page.evaluate("overviewSlides=[{count:1}];slide={...slide,total:1,slideIndex:1,shapes:slide.shapes.slice(0,1)}")
 click('files');click('open')
 page.get_by_text('1 页　·　1 个对象　·　工作副本',exact=True).wait_for()
 switch_to('en')
 assert page.locator('#summary').inner_text()=='1 slide · 1 object · Working copy'
 assert not errors,errors
 print('Bilingual UI passed: persistence, live state, safety cards, data preservation and narrow widths')
 page.goto(url+'/Tutorial.html')
 links=page.locator('#nav a').evaluate_all('els=>els.map(x=>x.hash)')
 assert '#templates' in links and '#prefs' in links and '#blank' in links
 for link in links:
    page.evaluate('(link)=>location.hash=link',link)
    page.wait_for_function('(link)=>document.querySelector("#nav [aria-current=page]").hash===link',arg=link)
    assert page.locator('article h1').inner_text()
    assert page.locator('[data-copy=prompt]').count()==1
    assert all(x in links for x in page.locator('article a[href^="#"]').evaluate_all('els=>els.map(x=>x.hash)'))
    if link=='#sync':
        page.locator('#b5').fill('160');page.locator('#simulate').click()
        assert '160' in page.locator('#simStatus').inner_text()
 assert not errors,errors
 print('Tutorial passed',len(links),'lessons')
 b.close()
http.shutdown()
