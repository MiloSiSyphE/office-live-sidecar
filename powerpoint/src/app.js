'use strict';
const $=id=>document.getElementById(id);
const {parse,tsv,escape:esc}=LiveData;
const bridge=window.__TAURI__;
const invoke=(name,args)=>bridge.core.invoke(name,args);
const request=(op,args={})=>invoke('request',{op,args});
const picker=kind=>invoke('picker',{kind,english:locale()==='en'});
const pickMany=()=>invoke('picker_many',{kind:'pptx_multi',english:locale()==='en'});
const icon=name=>'<svg aria-hidden="true"><use href="icons.svg#'+name+'"></use></svg>';
const show=(id,on)=>$(id).hidden=!on;
const text=(id,value)=>localized($(id),value);
const title=(id,value)=>localized($(id),value,'title');
const nameOf=path=>path?.split(/[\\/]/).pop()||'';
const basename=s=>nameOf(s).replace(/-Live-[0-9a-f]{6}\.pptx$/i,'.pptx');
const onOff=(id,on)=>$(id).checked=on;
const plural=(noun,count)=>count===1?noun:noun+'s';
const attachName=(rows,lang=locale())=>words(`Excel · ${rows.length} 行 × ${rows[0].length} 列`,`Excel · ${rows.length} ${plural('row',rows.length)} × ${rows[0].length} ${plural('column',rows[0].length)}`)(lang);
const titles={
 powershell_com:words('通过 PowerShell 操作 PowerPoint','Run PowerShell in PowerPoint'),
 selection_read:words('核对当前选区','Check current selection'),
 presentation_read:words('了解文稿结构','Read presentation structure'),
 slide_read:words('读取页面对象','Read slide objects'),
 chart_read:words('核对图表源数据','Check chart data'),
 chart_update:words('更新内嵌工作簿','Update embedded workbook'),
 chart_create:words('创建可编辑图表','Create editable chart'),
 chart_style:words('调整图表格式','Format chart'),
 chart_detail:words('调整图表细节','Edit chart details'),
 chart_sync:words('从源表刷新图表','Refresh chart from source'),
 excel_chart:words('从选中工作表制图','Chart from selected worksheet'),
 excel_pair:words('嵌入 Excel 表对象并制图','Embed Excel table and chart'),
 excel_blank:words('插入空白 Excel 表','Insert blank Excel table'),
 excel_read:words('读取 Excel 源表','Read Excel source table'),
 excel_update:words('更新源表单元格','Update source cells'),
 excel_create:words('嵌入工作表','Embed a worksheet'),
 layout_preview:words('测量对齐位移','Measure alignment changes'),
 layout_align:words('应用对齐','Align objects'),
 layout_audit:words('检查页面排版','Check slide layout'),
 layout_transform:words('调整对象位置与尺寸','Move and resize objects'),
 style_extract:words('提取样式','Extract style'),
 style_apply:words('应用样式','Apply style'),
 style_remember:words('记住对象样式','Remember object style'),
 template_read:words('读取母版与版式','Read masters and layouts'),
 template_apply:words('套用版式','Apply layout'),
 template_reuse:words('复用参考页','Reuse reference slide'),
 template_add:words('按版式新增页','Add slide using layout'),
 template_remember:words('记住默认版式','Remember default layout'),
 preferences_read:words('读取偏好','Read preferences'),
 slide_add:words('新增页面','Add slide'),
 slide_goto:words('定位页面','Go to slide'),
 shape_select:words('定位对象','Locate object'),
 shape_add:words('添加形状','Add shape'),
 text_add:words('添加文本','Add text'),
 text_edit:words('修改文字','Edit text'),
 data_insert:words('使用所附数据','Use attached data'),
 picture_insert:words('插入所附图片','Insert attached image'),
 table_add:words('创建表格','Create table'),
 table_edit:words('修改表格','Edit table'),
 delete_selected:words('删除对象','Delete objects'),
 delete_slide:words('删除页面','Delete slide'),
 template_deck:words('应用模板','Apply template'),
};
const operationTitle=op=>resolveText(titles[op]||words('PowerPoint 操作','PowerPoint operation'));
let status={},selection=null,refs=[],nextRef=1,rows=null,imagePath=null,following=true,running=false,working=false,steps=[],scripts=[],progress=null,noticeTimer,lastPath='';
let dataRefs=[],workbookDraft=null,replacing=null,sourceStatus=null,completed=[],planLines=[],clarifying=null;
let canvasSelection=null,previewPlan=null,previewTimer,lastInvalidatedPlan=null,fastUndoBinding=null;
let styles={active:null,items:[]},job=false,tweak=null,tweakTimer,stripDone=true,rolling=null,chosen='controlled';
const FULL_CONFIRM='ENABLE-FULL-TOOLS',perm=()=>status.permission||{};

function describe(s,lang=locale()) {
 const count=s.shapes?.length||0;
 const scope=count===1?s.shapes[0].name:count?words(`${count} 个对象`,`${count} objects`)(lang):words('整页','Whole slide')(lang);
 return words(`第 ${s.slideIndex} 页 · ${scope}`,`Slide ${s.slideIndex} · ${scope}`)(lang);
}
function srcLabel(lang) {
 const option=$('source').selectedOptions[0];
 return lang==='en'?option.dataset.en:option.dataset.zh;
}
const profile=()=>status.profile||{};
function cliIssue(error){
 const raw=String(error?.message??error);
 const missing=raw.match(/未找到本机 Claude Code|没有找到 Claude Code|Claude Code (?:CLI )?(?:not found|is unavailable)|command not found: claude/i);
 const login=raw.match(/本机 Claude Code 未登录|Not logged in(?: [·–—-] Please run \/login)?|Please run \/login|\bunauthorized\b|\bauthentication (?:failed|error|required)\b|invalid API key|API Error: 401/i);
 if(missing)return {detail:missing[0],message:words('找不到 Claude Code。请先安装，在终端运行 claude --version 确认安装成功，然后点击「重新连接」。','Claude Code could not be found. Install it, run claude --version in a terminal, then choose Reconnect.')};
 if(login)return {detail:login[0],message:words('Claude Code 需要登录。请在终端运行 claude，输入 /login 完成登录，然后点击「重新连接」。','Claude Code needs you to sign in. Run claude in a terminal, enter /login, then choose Reconnect.')};
}
function showCliIssue(container,issue){
 const details=el('details');
 details.append(el('summary','',words('诊断详情','Diagnostic details')),el('small','',system(issue.detail)));
 localized(container,'');
 container.append(el('p','',issue.message),details,btn(words('重新连接','Reconnect'),async()=>{
  updateStatus(await request('status'));
  if(!status.claude)return notice('未找到本机 Claude Code',true);
  container.hidden=true;$('ask').focus();
 }));
}
function notice(message,error=false){
 clearTimeout(noticeTimer);
 const issue=error&&cliIssue(message);
 if(issue)showCliIssue($('notice'),issue);else text('notice',typeof message==='function'?message:system(String(message?.message||message)));$('notice').className=error?'error':'';
 const container=document.querySelector('dialog[open]')||document.body;container.append($('notice'));
 show('notice',true);if(!issue)noticeTimer=setTimeout(()=>show('notice',false),error?7000:3000);
}
function confirmAction(title,message){
 const d=$('confirm');text('confirmTitle',title);text('question',message);d.returnValue='cancel';
 return new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue==='yes');d.showModal();});
}
function add(tag,css,value){
 const e=el(tag,css,value);$('conversation').append(e);show('empty',false);
 scrollEnd();return e;
}
function scrollEnd(){$('timeline').scrollTop=$('timeline').scrollHeight;}
function message(prompt,labels,labelsEn){
 const article=add('article','user',prompt);
 if(labels?.length)article.prepend(el('small','',words(labels.join('　·　'),(labelsEn??labels).join(' · '))));
 scrollEnd();
}
function answer(value){
 const e=add('article','answer','');
 e.innerHTML=esc(value).replace(/\*\*([^*\n]+)\*\*/g,'<strong>$1</strong>').replace(/\x60([^\x60\n]+)\x60/g,'<code>$1</code>');
 scrollEnd();
}
function scopeQuestion(value,targets){
 if(!value.startsWith('你要修改哪一处？'))return system(value);
 const choices=targets.slice(0,8).map(r=>{
  const objects=r.shapes?.map(s=>s.name||`Object ${s.id}`).join(', ')||'Whole slide';
  return `@${r.refNo} Slide ${r.slideIndex} · ${objects}`;
 });
 return words(value,`Which target should I edit? ${choices.join('; ')}. Reply with the reference number, such as @1.`);
}
function trace(ops=[],code=[]){
 if(!ops.length)return;
 const d=add('details','trace','');
 const summary=document.createElement('summary'),list=document.createElement('small');
 localized(summary,words(`${ops.length} 次 PowerPoint 工具调用`,`${ops.length} PowerPoint tool ${ops.length===1?'call':'calls'}`));
 localized(list,()=>ops.map(op=>operationTitle(op)+'  ·  '+op).join('\n'));d.append(summary,list);
 for(const source of code){
  const pre=document.createElement('pre');pre.textContent=source;d.append(pre);
 }
}
function updateStatus(s){
 if(status.bindingId!==s.bindingId||s.bindingLost||!s.bound)clearPreview();
 if(status.bindingId!==s.bindingId||status.undo!==s.undo||s.bindingLost||!s.bound){show('fastFeedback',false);fastUndoBinding=null;}
 status=s;$('undo').disabled=running||!s.undo;
 text('filename',basename(s.path));show('filename',!!s.path);title('file',s.path||words('工作副本与导出','Working copies and exports'));
 text('path',s.pending||s.path||words('尚未打开文稿','No presentation open'));show('recover',!!s.pending);
 text('pending',s.pending?words('待固定 · '+nameOf(s.pending),'Ready to reconnect · '+nameOf(s.pending)):'');
 $('allow').disabled=running||!!s.original;updateMode();
 text('cli',s.claude?'Claude Code':words('未找到 Claude Code','Claude Code not found'));$('cli').classList.toggle('ok',!!s.claude);
 text('info',()=>tr(s.claude?'已找到本机 Claude Code。':'请先安装并登录 Claude Code，再重新启动。',s.claude?'Local Claude Code is available. ':'Install and sign in to Claude Code, then restart. ')+
  tr(`版本 ${s.version}。受控编辑在写入前逐项请你确认，只读不修改文稿。`,`Version ${s.version}. Controlled mode asks before each edit. Read-only mode allows inspection.`));
 text('templateName',profile().templateName||words('使用当前文稿的母版和版式。','Use the current presentation’s masters and layouts.'));
 text('storedStyle',()=>{const count=Object.keys(profile().style||{}).length;return profile().style?tr(`已保存 ${count} 项样式。`,`${count} style ${plural('setting',count)} saved.`):tr('可在对话中说“记住这个标题的字体和字号”。','Try asking Claude to remember this title’s font and size.');});
 show('welcome',!s.bound);show('ready',s.bound);show('target',s.bound);
 show('empty',!$('conversation').children.length);
 if(!s.bound)text('hint',words('先打开文稿，也可直接输入后新建副本','Open a presentation or send a request to create a copy'));
 else text('hint',words('Enter 发送　Shift + Enter 换行','Enter to send · Shift + Enter for a new line'));
 renderRefs();renderQuick();
}
function observe(s,force=false){
 canvasSelection=s;
 if(previewPlan&&s?.slideId!==previewPlan.slideId)clearPreview();
 if(s?.lost){show('fastFeedback',false);fastUndoBinding=null;}
 renderQuick();
 if(!force&&!$('auto').checked&&selection&&!s?.error)return;
 if(s?.lost){status.bindingLost=true;renderQuick();text('summary',words('文稿连接已失效','Presentation connection lost'));if(following)invoke('dock',{mode:'pause'}).catch(()=>{});}
 selection=s;
 text('selected',s?.slideId?()=>describe(s):s?.lost?words('请选择文稿重新连接','Select a presentation to reconnect'):s?.error?words('等待 PowerPoint 恢复','Waiting for PowerPoint'):words('等待选区','Waiting for selection'));
 title('selection',s?.shapes?.map(o=>o.name+' #'+o.id).join('\n')||words('引用此页 · Alt + L','Reference this slide · Alt + L'));

}
function renderRefs(){
 const box=$('refs');box.replaceChildren();
 function chip(label,key,edit=false,refNo=0){
  const tag=el('div','chip');localized(tag,label,'title');
  const content=el(edit||refNo?'button':'span','',label);
  if(edit)content.dataset.do='sheet';
  const remove=el('button');remove.dataset.remove=key;remove.innerHTML=icon('x');
  localized(remove,words('移除','Remove'),'title');
  localized(remove,words('移除','Remove'),'aria-label');
  if(refNo){
   content.dataset.ref=refNo;
   localized(content,()=>tr('点击插入 @','Insert @')+refNo+' · '+resolveText(label),'title');
   if(refs[key]?.missing){tag.classList.add('expired');content.disabled=true;}
  }
  tag.append(content,remove);
  box.append(tag);
 }
 show('clearRefs',refs.length+dataRefs.length>0);
 refs.forEach((s,i)=>chip(()=>`@${s.refNo} · `+(s.missing?tr('已失效 · ','Expired · '):'')+describe(s),i,false,s.refNo));
 dataRefs.forEach((item,i)=>chip('@'+item.refNo+' · '+item.sheet+'!'+item.range,'data'+i,false,item.refNo));
 for(const b of box.querySelectorAll('[data-remove^="data"]')){
  const i=Number(b.dataset.remove.slice(4));
  const change=document.createElement('button');
  localized(change,words('换表','Replace'));change.dataset.replaceData=i;
  localized(change,words('换文件或重新读取此区域','Replace the file or reread this range'),'title');
  b.before(change);
 }
 for(const b of box.querySelectorAll('[data-remove]')){
  if(!/^\d+$/.test(b.dataset.remove))continue;
  const pin=refs[Number(b.dataset.remove)];
  if(!pin||pin.missing)continue;
  const locate=document.createElement('button');
  localized(locate,words('定位','Locate'));locate.dataset.locate=pin.refNo;
  localized(locate,words('在 PowerPoint 中定位此引用','Locate this reference in PowerPoint'),'title');b.before(locate);
 }
 const [first,second]=refs;
 localized($('ask'),second?words(`例如，把 @${first.refNo} 的样式用到 @${second.refNo}`,`For example, apply the style of @${first.refNo} to @${second.refNo}`):
  words('输入要求，或直接粘贴 Excel 数据…','Describe what you want or paste Excel data…'),'placeholder');
 if(rows){const grid=rows;chip(()=>attachName(grid),'rows',true);};
 if(imagePath)chip(nameOf(imagePath),'image');
 if(profile().templateName&&status.bound)chip(()=>tr('模板 · ','Template · ')+profile().templateName,'template');
 $('dataChoice').classList.toggle('active',!!$('source').value);
}
const MODE={readonly:words('只读','Read only'),controlled:words('受控编辑','Controlled'),full_tools:words('显式全工具','Full tools')};
const MODE_TIP={readonly:words('Claude 只能读取，不会修改文稿。','Claude can inspect the presentation in read-only mode.'),
 controlled:words('每次写入前在对话里请你确认。','Ask before each edit.'),
 full_tools:words('已绕过逐项确认，外部副作用无法回退。','Per-action approval is off. External changes cannot be undone here.')};
function effMode(){
 if(status.original)return 'readonly';
 if(chosen==='full_tools'&&!perm().fullTools)chosen='controlled';
 return chosen;
}
function updateMode(){
 const m=effMode(),copy=!!perm().copyAllow,label=$('modeLabel');
 for(const r of $('allow').querySelectorAll('input'))r.checked=r.value===m;
 $('modeFull').disabled=!perm().fullTools;
 text('modeLabel',m==='controlled'&&copy?words('受控编辑·副本放行中','Controlled · copy approved'):MODE[m]);
 label.dataset.mode=m;localized(label,MODE_TIP[m],'title');$('permission').closest('.compose').dataset.mode=m;
 show('copyChip',copy);
}
async function setPermission(op,args){
 const r=await request(op,args);status={...status,permission:{...perm(),...r}};updateMode();onOff('fullSwitch',!!perm().fullTools);
}
function resetInputs(){clarifying=null;rows=null;imagePath=null;$('source').value=profile().source||'';renderRefs();}
function resetDocumentRefs(){refs=[];dataRefs=[];nextRef=1;workbookDraft=null;replacing=null;}

function refreshDock(mode){
 text('dockText',({waiting:words('待连接','Waiting'),docked:words('已贴合','Docked'),moving:words('贴合中','Docking'),paused:words('已暂停','Paused'),minimized:words('已最小化','Minimized'),detached:words('重新贴合','Redock')})[mode]||words('贴合','Dock'));
 $('dock').classList.toggle('matched',mode==='docked');
}
async function dock(on){
 if(on&&(status.original||status.bindingLost)){await invoke('dock',{mode:'pause'});refreshDock('paused');return;}
 if(on&&!status.bound)throw Error('请先打开文稿。');
 const ok=await invoke('dock',{mode:on?'split':'pause',title:nameOf(status.path)});
 following=on;$('follow').innerHTML=icon(on?'pause':'play');title('follow',on?words('暂停贴合','Pause docking'):words('恢复贴合','Resume docking'));
 if(!ok)refreshDock('waiting');if(!on)refreshDock('paused');
}
async function load(op,path,keepAttachments=false,key=null){
 if(op==='open'&&!path){path=await picker('pptx');if(!path)return false;}
 if(op==='rewind'&&!await confirmAction(words('回退上轮','Rewind last turn'),words('修改过文稿时会打开恢复副本，保留当前版本。','If the presentation changed, rewind opens a recovery copy and keeps the current version.')))return false;
 const sameDocument=op==='rewind'||(op==='reconnect'&&!status.pending);
 const r=await request(op,key?{key}:path?{path}:{});lastPath=r.status.path;
 $('conversation').replaceChildren();hideTweak();clearPreview();show('fastFeedback',false);fastUndoBinding=null;updateStatus(r.status);updateSource(r.excelState??null);
 const n=r.overview.slides.reduce((a,b)=>a+b.count,0);
 const pages=r.overview.slides.length;
 text('summary',()=>tr(`${pages} 页　·　${n} 个对象　·　`,`${pages} ${plural('slide',pages)} · ${n} ${plural('object',n)} · `)+(status.original?tr('原件只读','Read-only original'):tr('工作副本','Working copy')));
 if(sameDocument){
  const retained=[];
  for(const ref of refs){
   try{retained.push(await request('resolve_reference',ref));}
   catch{retained.push({...ref,missing:true});}
  }
  refs=retained.filter(Boolean);
 }else if(!keepAttachments)resetDocumentRefs();
 if(!keepAttachments){resetInputs();$('ask').value='';resize();}
 else renderRefs();
 observe(r.selection,true);
 for(const t of status.history||[]){message(t.ask,t.labels,t.labelsEn);trace(t.tools);if(t.error)chatError(t.answer);else answer(t.answer);}
 if(following)try{await dock(true);}catch(e){notice(e,true);}
 $('ask').focus();return true;
}
function setRunning(isRunning){
 running=isRunning;
 for(const b of document.querySelectorAll('header button:not(.language-toggle),#actions button:not(#send),#actions select,#refs button,#selection,#allow,#ask'))b.disabled=running;
 $('allow').disabled=running||!!status.original;
 $('send').innerHTML=icon(running?'square':'arrow-up');title('send',running?words('停止本轮','Stop this turn'):words('发送 · Enter','Send · Enter'));$('undo').disabled=running||!status.undo;renderQuick();
}
async function send(){
 if(running){await request('cancel');return;}
 const prompt=$('ask').value.trim();if(!prompt)throw Error('请告诉 Claude 你想怎么做。');
 if(!status.claude)throw Error('未找到本机 Claude Code');
 if(!status.bound){
  if(status.pending)throw Error('请先重新连接已有工作副本。');
  if(!await confirmAction(words('新建工作副本','Create working copy'),words('还没有连接文稿，要新建空白演示文稿并发送这条指令吗？','No presentation is connected. Create a blank presentation and send this request?')))return;
  await load('new',null,true);
 }
 if(localStorage.getItem('consent-dialog-120')!=='yes'){
  if(!await confirmAction(words('使用本机 Claude Code','Use local Claude Code'),words(
   '问题、选区、引用、所附表格预览、偏好及工具读取的内容可能发送至模型服务。受控编辑模式下，写入 PowerPoint 或运行脚本前会在对话里逐项请你确认，只读模式不会修改文稿。回退只覆盖 PPT 副本。',
   'Your request, selection, references, attached table previews, preferences and data read by tools may be sent to the model service. Controlled mode asks before each PowerPoint edit or script run. Read-only mode allows inspection. Rewind covers the PowerPoint copy only.')))return;
  localStorage.setItem('consent-dialog-120','yes');
 }
 if(status.bindingLost)throw Error('文稿连接已失效，请从文件菜单重新选择。');
 const source=$('source').value;
 const refsNow=refs.slice(),sel=$('auto').checked?await request('selection_read'):selection;
 if(!sel?.slideId)throw Error('请切回正在编辑的工作副本。');
 for(const [,number] of prompt.matchAll(/(?<![\w@])@(\d+)(?![\d.]*[a-zA-Z])/g)){
  if(![...refsNow,...dataRefs].some(ref=>ref.refNo===Number(number)&&!ref.missing))throw Error('@'+number+' 未在引用中，请重新引用或修改要求。');
 }
 const labelsFor=lang=>{
  const items=dataRefs.map(s=>'@'+s.refNo+' · '+s.sheet+'!'+s.range).concat(refsNow.map(s=>'@'+s.refNo+' · '+describe(s,lang)));
  if(!refsNow.length)items.push(describe(sel,lang));
  if(rows)items.push(attachName(rows,lang));
  if(imagePath)items.push(nameOf(imagePath));
  if(source)items.push(srcLabel(lang));
  return items;
 };
 const labels=labelsFor('zh-CN'),labelsEn=labelsFor('en');
 if(rows&&source==='excel_chart')throw Error('请选用粘贴的数据，或移除附件后从已有 Excel 表制图。');
 const payload={prompt,clarificationId:clarifying,labels,labelsEn,references:refsNow,dataReferences:dataRefs,pinned:refsNow.length===1?refsNow[0]:sel,source,rows,imagePath,mode:effMode(),allow:effMode()!=='readonly',fullToolsConfirmed:effMode()==='full_tools'};
 steps=[];scripts=[];completed=[];planLines=[];setRunning(true);
 message(prompt,labels,labelsEn);$('ask').value='';resize();
 progress=add('div','progress',words('Claude 正在处理…','Claude is working…'));
 try{
  const result=await request('chat',payload);
  trace(result.tools||steps,scripts);
  if(result.clarification){
   add('article','answer',scopeQuestion(result.answer,refsNow));
   clarifying=result.clarificationId||null;return;
  }
  answer(result.answer);clarifying=null;
  if(completed.length)traceSummary();
  if(result.changed&&lastPath!==result.path) add('small','revision',words('已在经校验的新副本中继续编辑，先前版本保留。','Editing continued in a verified new copy. The earlier version was kept.'));
  if(result.references)refs=result.references;
  resetInputs();
 }catch(e){
  trace(steps,scripts);traceSummary();
  chatError(e);
  $('ask').value=prompt;resize();
 }finally{
  if($('confirm').open)$('confirm').close();
  permissionsEnd();progress?.remove();progress=null;setRunning(false);
  updateStatus(await request('status'));
  if(status.bound&&lastPath!==status.path){lastPath=status.path;if(following)await dock(true);}
  if(status.bound)observe(await request('selection_read'),true);
  scrollEnd();$('ask').focus();
 }
}
function chatError(error){
 const issue=cliIssue(error),article=add('article','error',issue?'':system(String(error?.message||error)));
 if(issue)showCliIssue(article,issue);
}
function traceSummary(){
 if(!completed.length&&!planLines.length)return;
 const d=document.createElement('details');
 const summary=document.createElement('summary'),list=document.createElement('small');
 localized(summary,words('计划和已完成步骤','Plan and completed steps'));
 const plans=[...planLines],results=[...completed];
 localized(list,()=>[...plans,...results.map(x=>x.state==='ok'?tr('已验证 · ','Verified · ')+x.op+(x.key?' · '+x.key:''):tr('未完成 · ','Incomplete · ')+x.op)].join('\n'));
 d.className='trace';d.append(summary,list);$('conversation').append(d);
}
function resize(){
 const a=$('ask');a.style.height='auto';a.style.height=Math.min(a.scrollHeight,Math.max(52,innerHeight*.26))+'px';
}
function range(){
 try{const grid=parse($('grid').value);text('range',grid.length?()=>attachName(grid):words('尚未粘贴数据','No data pasted yet'));}catch(e){text('range',system(e.message));}
}
function defaults(){
 const p=profile();
 for(const [id,v] of Object.entries({auto:p.auto??true,split:p.splitOnLoad??true,useLayout:p.useLayout,legend:p.legend??true,labels:p.labels??false}))onOff(id,!!v);
 for(const [id,v] of Object.entries({prefs:status.prefs,font:p.font,size:p.size,defaultSource:p.source||'',kind:p.kind||'column',optical:String(p.optical??true),reference:p.reference||'selection',step:p.step??.5,threshold:p.threshold??.08}))$(id).value=v??'';
 onOff('fullSwitch',!!perm().fullTools);
}
async function store(){
 for(const id of ['size','step','threshold'])if(!$(id).reportValidity())return;
 const p={};for(const id of ['auto','useLayout','legend','labels'])p[id]=$(id).checked;
 for(const id of ['size','threshold','step'])p[id]=$(id).value===''?null:Number($(id).value);
 for(const id of ['font','kind','reference'])p[id]=$(id).value;
 p.optical=$('optical').value==='true';p.source=$('defaultSource').value;p.splitOnLoad=$('split').checked;
 const changed=(profile().splitOnLoad??true)!==p.splitOnLoad;
 updateStatus(await request('preferences',{profile:p,text:$('prefs').value}));
 updateMode();$('source').value=p.source;renderRefs();$('settings').close();
 if(changed){following=p.splitOnLoad;if(status.bound)await dock(following);}
 notice(words('已保存操作偏好。','Preferences saved.'));
}
async function workbookDialog(previous=null,dropPath=null){
 const path=dropPath||await picker('xlsx');
 if(!path)return;
 const meta=await request('inspect_workbook',{path});
 workbookDraft={path,meta};
 replacing=previous;
 text('inputWorkbook',meta.name);
 $('localTab').replaceChildren(...meta.sheets.map(name=>new Option(name,name)));
 if(previous&&meta.sheets.includes(previous.sheet))$('localTab').value=previous.sheet;
 $('localRange').value=previous?.range||'';
 $('localCols').value=previous?.columns?.join(',')||'';
 localNames(previous?.named);
 text('localMeta','');$('localPreview').replaceChildren();
 $('localSheet').showModal();
}
function localNames(selected=''){
 const regions=workbookDraft?.meta.areas.filter(a=>a.sheet===$('localTab').value)||[];
 $('localNamed').replaceChildren(localized(new Option('',''),words('输入矩形范围','Enter a cell range')),...regions.map(a=>new Option(a.name+' · '+a.range,a.name)));
 if(regions.some(a=>a.name===selected))$('localNamed').value=selected;
}
async function readWorkbook(){
 if(!workbookDraft)throw Error('请先选择 Excel 文件。');
 const names=$('localCols').value.trim();
 if(names&&!/^\d+(\s*,\s*\d+)*$/.test(names))throw Error('列映射请用逗号分隔的正整数。');
 const args={path:workbookDraft.path,sheet:$('localTab').value,range:$('localRange').value,named:$('localNamed').value};
 if(names)args.columns=names.split(',').map(Number);
 if(replacing)args.headers=replacing.headers;
 const result=await request('read_workbook',args);
 const table=document.createElement('table');
 result.preview.forEach((row,i)=>{
  const tr=table.insertRow();
  row.forEach(value=>{
   const cell=document.createElement(i?'td':'th');cell.textContent=value;tr.append(cell);
  });
 });
 $('localPreview').replaceChildren(table);
 text('localMeta',()=>`${result.sheet}!${result.range} · `+
  tr(`${result.rowCount} 行 × ${result.columnCount} 列`,`${result.rowCount} ${plural('row',result.rowCount)} × ${result.columnCount} ${plural('column',result.columnCount)}`)+
  (result.formulas?tr(` · ${result.formulas} 个公式缓存值`,` · ${result.formulas} cached formula ${plural('value',result.formulas)}`):''));
 return result;
}
function updateSource(data){
 sourceStatus=data;
 show('sourceState',!!data&&!status.original);
 if(!data)return;
 text('sourceStateLabel',data.message?system(data.message):({editing:words('正在编辑 Excel 源表','Editing Excel source table'),
  pending:words('Excel 源表已变化 · 待刷新','Excel source changed · refresh pending'),synced:words('Excel 源表与图表已同步','Excel source and chart are in sync'),
  busy:words('正在等 Excel 退出编辑','Waiting for Excel to exit editing'),unlinked:words('可见 Excel 源表','Visible Excel source table')})[data.state]||'');
 show('syncExcel',data.state==='pending'&&data.chartIds.length>0);
 show('finishExcel',['editing','busy','blocked','finish_failed'].includes(data.state));
}
async function act(id){
 if(id==='send')return send();
 if(running)return;
 if(['new','attach','open','rewind','reconnect'].includes(id))return load(id);
 if(id==='connect'){
  const items=await request('open_documents');
  if(!items.length)throw Error('没有可连接的 PowerPoint 编辑窗口。');
  const d=$('openDocuments'),list=$('documentList');
  list.replaceChildren();
  for(const item of items){
   const button=document.createElement('button');
   button.value=item.key;
   const title=document.createElement('strong'),path=document.createElement('small');
   localized(title,words(`${item.name} · 窗口 ${item.window}`,`${item.name} · Window ${item.window}`));
   path.textContent=item.path;
   button.append(title,path);list.append(button);
  }
  d.returnValue='cancel';
  const key=await new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue);d.showModal();});
  if(key==='cancel')return request('cancel_selection');
  return load('connect_document',null,false,key);
 }
 if(['save_pdf','save_pptx','logs'].includes(id)){
  if(id!=='logs'&&!status.bound)throw Error('请先打开文稿。');
  const path=await picker(id==='logs'?'save_zip':id);if(!path)return;
  await request(id==='logs'?'logs':'export',{path});return notice(words('已导出到 '+path,'Exported to '+path));
 }
 switch(id){
  case 'absorb':return exclusive(absorb);
  case 'alignSelection':
   if(!canvasSelection?.shapes?.length)return notice(words('请先在 PowerPoint 选中要对齐的对象。','Select the objects to align in PowerPoint first.'));
   return exclusive(applyFast);
  case 'applyFast':return exclusive(applyFast);
  case 'refineSlide':case 'draftChart':{
   const ask=$('ask');
   const draft=id==='refineSlide'?tr('请整理当前页的版面层次，统一标题、正文和图表的对齐与间距，保留原有文字和数据。先给我看调整建议。',
    'Please refine the layout of this slide. Align the title, body text, and charts and make their spacing consistent. Keep the original text and data. Show me the proposed changes first.'):
    tr('请用我提供或当前选中的表格数据画一张对比图。先确认类别和要比较的系列，把图放在当前页并保留源数据。',
    'Please create a comparison chart from the table I provided or selected. Confirm which categories and series to compare, then place the chart on this slide and keep the source data.');
   ask.value=[ask.value.trimEnd(),draft].filter(Boolean).join('\n');
   resize();ask.focus();return;
  }
  case 'optical':return advanced();
  case 'save':await request('save');return notice(words('已保存工作副本。','Working copy saved.'));
  case 'split':return dock(true);
  case 'follow':return dock(!following);
  case 'close':return document.querySelector('dialog[open]')?.close();
  case 'settings':defaults();$('settings').showModal();return;
  case 'store':return store();
  case 'image':imagePath=await picker('image')||imagePath;break;
  case 'clearRefs':refs=[];dataRefs=[];break;
  case 'localExcel':return workbookDialog();
  case 'previewExcel':return readWorkbook();
  case 'keepExcel':{
   const data=await readWorkbook();
   const existing=dataRefs.find(x=>x.path===data.path&&x.sheet===data.sheet&&x.range===data.range&&JSON.stringify(x.columns)===JSON.stringify(data.columns));
   const prior=replacing||existing;
   if(!prior&&dataRefs.length>=16)throw Error('最多保留 16 个 Excel 区域。');
   if(prior)Object.assign(prior,data);else dataRefs.push({...data,refNo:nextRef++});
   $('localSheet').close();break;
  }
  case 'editSource':await request('excel_open');break;
  case 'finishExcel':{
   updateSource(await request('excel_edit_finish'));
   if(!['editing','busy','blocked','finish_failed'].includes(sourceStatus?.state)){
    updateStatus(await request('status'));
    observe(await request('selection_read'),true);
   }
   break;
  }
  case 'syncExcel':{
   if(!sourceStatus?.chartIds.length)return;
   if(sourceStatus.chartIds.length>1){notice(words('这个源表关联多个图表，请点选目标图表后说“从源表刷新”。','This table feeds several charts. Select the chart you want and ask Claude to refresh it from the source.'));return;}
   await request('chart_sync',{slideId:sourceStatus.slideId,ids:sourceStatus.chartIds});
   updateStatus(await request('status'));
   updateSource({...sourceStatus,state:'synced'});break;
  }
  case 'pin':case 'splitRefs':{
   if(!status.bound)throw Error('请先打开文稿。');
   const {current,targets}=await request('selection_refs');
   const items=id==='splitRefs'&&current.shapes?.length?current.shapes.map(sh=>({...current,shapes:[sh]})):targets;
   const key=s=>JSON.stringify(LiveData.target(s));
   const fresh=items.filter(item=>!refs.some(s=>key(s)===key(item)));
   if(refs.length+fresh.length>40)throw Error('最多保留 40 处引用，请减少选区或移除旧引用。');
   for(const item of fresh)refs.push({...item,refNo:nextRef++});
   if(!fresh.length)notice(words('选区已在引用中，点标签可插入编号。','This selection is already referenced. Click its label to insert the reference number.'));
   observe(current,true);requestAnimationFrame(()=>{$('refs').scrollTop=$('refs').scrollHeight;});break;
  }
  case 'template':case 'current':{
   if(!status.bound)throw Error('请先打开工作副本。');
   const path=id==='current'?'':await picker('template');if(path===null)return;
   await request('template_choose',{path});updateStatus(await request('status'));onOff('useLayout',false);break;
  }
  case 'sheet':$('grid').value=rows?tsv(rows):'';range();$('sheet').showModal();$('grid').focus();return;
  case 'keepSheet':rows=parse($('grid').value);if(!rows.length)rows=null;$('sheet').close();break;
 }
 renderRefs();$('ask').focus();
}
function dispatch(id){
 if(working&&!(running&&id==='send'))return;
 if(running){if(id==='send')request('cancel').catch(e=>notice(e,true));return;}
 working=true;
 act(id).catch(async e=>{notice(e,true);try{updateStatus(await request('status'));}catch{}}).finally(()=>working=false);
}
const MENUS=['files','attachMenu','profileMenu'];
function menus(id=''){
 for(const menu of MENUS)show(menu,id===menu&&$(menu).hidden);
 $('profileChip').setAttribute('aria-expanded',String(!$('profileMenu').hidden));
}
const PRIVACY=words('仅统计数据和色板离开文稿解析步骤，不含幻灯片文字，由本机 Claude Code 归纳。',
 'Local Claude Code summarizes only layout statistics and color palettes. Slide text stays in the document parser.');
const STAGE_STATE={pending:words('等待','Waiting'),running:words('进行中','In progress'),done:words('完成','Done'),
 reviewed:words('已复核','Reviewed'),skipped:words('已跳过','Skipped'),failed:words('失败','Failed'),idle:words('未执行','Not run')};
const OUTCOME={applied:words('已应用','Applied'),geometry_only:words('已完成（仅本地几何）','Done with local geometry'),
 preview_only:words('仅预览，原稿未改动','Preview only · presentation intact'),overload:words('页面信息密度过高，原稿未改动','Slide too dense · presentation intact'),
 stale:words('页面已变化，未应用','Slide changed · application canceled'),cancelled:words('已取消','Canceled'),failed:words('未完成','Incomplete')};
const str=v=>typeof v==='string'?v:JSON.stringify(v);
const guard=fn=>(...a)=>fn(...a).catch(e=>notice(e,true));
const activeStyle=()=>styles.items.find(x=>x.id===styles.active);
const busy=()=>running||job;
function el(tag,css='',value=''){const e=document.createElement(tag);e.className=css;return localized(e,value);}
function btn(label,fn,css=''){const b=el('button',css,label);b.dataset.lock='';b.disabled=busy();b.onclick=guard(fn);return b;}
function iconBtn(name,label,fn){const b=btn('',fn);b.innerHTML=icon(name);localized(b,label,'title');return localized(b,label,'aria-label');}
function card(title){
 const c=el('section','card'),h=el('strong','',title);
 c.setAttribute('role','group');localized(c,title,'aria-label');c.append(h);
 $('conversation').append(c);show('empty',false);return c;
}
const line=(c,value,css='')=>{const e=c.appendChild(el('small',css,value));scrollEnd();return e;};
async function exclusive(fn){job=true;renderQuick();try{return await fn();}finally{job=false;renderQuick();}}
function renderQuick(){
 const on=activeStyle(),off=busy()?words('正在处理，请稍候','Working…'):'',gone=!status.bound?words('请先打开文稿','Open a presentation first'):
  status.bindingLost?words('文稿连接已失效，请重新连接','Presentation connection lost. Reconnect to continue.') : '';
 const gate=(id,reason,tip)=>{$(id).disabled=!!reason;title(id,reason||tip);};
 const learn=()=>tr('导入 1–5 份参考 PPT，提取配色、字体和版式规范。','Import 1–5 reference decks to learn their colors, fonts and layout rules. ')+PRIVACY();
 const edit=off||gone||(status.original?words('原件只读，请先创建工作副本','The original is read only. Create a working copy to edit it.'):'');
 const count=canvasSelection?.shapes?.length||0;
 gate('absorb',off,learn);
 gate('applyFast',edit,words('使用当前风格的排版规则对齐选区或整页','Align the selection or slide using the current style’s layout rules'));
 gate('opticalBtn',off||gone,words('检查版面并生成美化预览','Check the layout and preview changes'));
 gate('scenarioAlign',edit,count?words('对齐当前选区','Align current selection'):words('请先在 PowerPoint 选中要对齐的对象','Select objects to align in PowerPoint first'));
 gate('scenarioLearn',off,learn);
 gate('scenarioRefine',off||gone,words('填入可编辑的版面调整指令','Draft a layout request'));
 gate('scenarioChart',off||gone,words('填入可编辑的对比图指令','Draft a comparison chart request'));
 $('profileChip').disabled=!!off;
 title('profileChip',on?words(on.name+' · 切换、重命名、删除或回退',on.name+' · Switch, rename, delete or restore a version'):words('风格库','Style library'));
 text('profileName',on?on.name+' v'+on.version:words('默认风格','Default style'));
 text('applyFast',count?words(`对齐选中 (${count})`,`Align selected (${count})`):words('一键对齐','Quick align'));
 text('opticalBtn',count?words(`美化选中 (${count})`,`Beautify selected (${count})`):words('智能美化','Smart beautify'));
 text('selectionHint',count?words(`已选中 ${count} 个对象。可点下方「对齐选中」或「美化选中」，也可以描述修改要求。`,
  `${count} ${count===1?'object':'objects'} selected. Choose Align selected or Beautify selected, or describe your changes.`):'');
 show('selectionHint',count>0&&!gone);
 for(const id of ['previewApply','previewDiscard','fastUndo'])$(id).disabled=busy();
 for(const b of document.querySelectorAll('[data-lock]'))b.disabled=busy();
}
function setStyles(s){styles={active:s?.active??null,items:s?.items||[]};renderStyles();}
async function refreshStyles(){try{setStyles(await request('style_list'));}catch{setStyles(null);}}
async function styleOp(op,args){rolling=null;setStyles(await request(op,args));menus();}
function renameRow(row,it){
 const input=el('input');input.value=it.name;input.maxLength=60;localized(input,words('样式名称','Style name'),'aria-label');
 const save=async()=>{const name=input.value.trim();if(!name||name===it.name)return renderStyles();await styleOp('style_rename',{id:it.id,name});};
 input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();guard(save)();}if(e.key==='Escape'){e.stopPropagation();renderStyles();}};
 row.replaceChildren(input,iconBtn('check',words('保存名称','Save name'),save));input.focus();input.select();
}
function renderStyles(){
 const box=$('profileMenu');box.replaceChildren();
 if(!activeStyle())box.append(el('small','',words('导入参考 PPT 学习风格，或直接使用内置规范对齐','Learn a style from reference decks or align with the built-in rules.')));
 for(const it of styles.items){
  const row=el('div','styleRow'),pick=btn(()=>(it.id===styles.active?'✓ ':'')+it.name+' · v'+it.version+(it.llmSynthesized?'':tr(' · 未语义综合',' · No AI synthesis')),()=>styleOp('style_activate',{id:it.id}));
  if(it.id===styles.active)pick.setAttribute('aria-current','true');
  row.append(pick,iconBtn('pencil',words(`重命名「${it.name}」`,`Rename “${it.name}”`),async()=>renameRow(row,it)));
  if(it.versions?.length>1)row.append(iconBtn('undo-2',words(`回退「${it.name}」的版本`,`Restore a version of “${it.name}”`),async()=>{rolling=rolling===it.id?null:it.id;renderStyles();}));
  row.append(iconBtn('trash-2',words(`删除「${it.name}」`,`Delete “${it.name}”`),async()=>{if(await confirmAction(words('删除样式','Delete style'),words(`从样式库删除「${it.name}」及其所有版本？`,`Remove “${it.name}” and all its versions from the style library?`)))await styleOp('style_delete',{id:it.id});}));
  box.append(row);
  if(rolling===it.id){
   const sub=el('div','styleRow older');sub.append(el('small','',words('回退到：','Restore version:')));
   for(const v of [...it.versions].sort((a,b)=>b-a).filter(v=>v!==it.version))sub.append(btn('v'+v,()=>styleOp('style_rollback',{id:it.id,version:v})));
   box.append(sub);
  }
 }
 renderQuick();
}
async function absorb(){
 const paths=await pickMany();
 if(!paths?.length)return;
 const c=card(words('学习风格','Learn style'));line(c,PRIVACY);
 const names=paths.map(nameOf);
 const state=line(c,words(`正在学习 ${paths.length} 份参考文稿：${names.join('、')}…`,`Learning from ${paths.length} reference ${paths.length===1?'deck':'decks'}: ${names.join(', ')}…`));
 try{
  const r=await request('style_absorb',{paths});
  await refreshStyles();
  localized(state,words(`已保存样式「${r.name}」v${r.version}。`,`Saved style “${r.name}” v${r.version}.`));
  line(c,r.llmSynthesized?words('语义综合已完成','AI synthesis complete'):words('语义综合未执行','AI synthesis skipped'),r.llmSynthesized?'ok':'warn');
  if(r.note)line(c,system(r.note));
  for(const n of r.lowConfidence||[])line(c,()=>tr('低置信度：','Low confidence: ')+systemText(n),'warn');
  if(r.id!==styles.active){const use=btn(words('设为当前样式','Use this style'),async()=>{await styleOp('style_activate',{id:r.id});use.remove();});c.append(use);scrollEnd();}
 }catch(e){localized(state,system(String(e?.message||e)));state.classList.add('error');}
}
function opticalScope(){
 const selectedIds=canvasSelection?.shapes?.map(o=>o.id)||[];
 return {scope:selectedIds.length?'selection':'slide',selectedIds,
  slideId:canvasSelection?.slideId,bindingId:status.bindingId};
}
async function applyFast(){
 if(!status.bound||status.bindingLost||status.original)throw Error('请先连接有效的工作副本。');
 const r=await request('style_apply_fast',opticalScope());
 updateStatus(await request('status'));
 if(r.moved){
  fastUndoBinding=status.bindingId;
  text('fastFeedbackText',words(`已微调 ${r.moved} 个对象 ·`,`Adjusted ${r.moved} ${r.moved===1?'object':'objects'} ·`));
  show('fastFeedback',true);
 }else notice(r.message||'当前布局无需微调。');
}
function clearPreview(){
 clearTimeout(previewTimer);previewPlan=null;show('opticalPreview',false);
}
function showPreview(plan,critic,visual){
 if(plan.planId===lastInvalidatedPlan||plan.bindingId!==status.bindingId||
    plan.slideId!==canvasSelection?.slideId||status.bindingLost)return;
 const ttl=Date.parse(plan.expiresUtc)-Date.now();
 if(!(ttl>0))return;
 clearPreview();previewPlan=plan;previewTimer=setTimeout(clearPreview,ttl);
 const selected=plan.scope==='selection',count=plan.changedObjects.length;
 text('previewTitle',words(`${selected?'选中对象':'整页'}预览 · ${count} 个对象`,`${selected?'Selection':'Slide'} preview · ${count} ${count===1?'object':'objects'}`));
 const delta=n=>`${n>0?'+':''}${Number(n.toFixed(2))} pt`;
 $('previewChanges').replaceChildren(...plan.changedObjects.map(o=>{
  const changes=[[words('横向','Horizontal'),o.dx],[words('纵向','Vertical'),o.dy],[words('宽度','Width'),o.dw],
   [words('高度','Height'),o.dh],[words('字号','Font size'),o.fontDelta]].filter(([,v])=>Math.abs(v)>=.005);
  return el('li','',()=>`${o.name} (#${o.id}) · ${changes.map(([label,value])=>`${label()} ${delta(value)}`).join(' · ')}`);
 }));
 const scores=[[words('留白','Whitespace'),critic?.whitespace],[words('对比','Contrast'),critic?.contrast],
  [words('阅读流','Reading flow'),critic?.flow],[words('平衡','Balance'),critic?.balance]].filter(([,v])=>Number.isFinite(v));
 text('previewScores',()=>scores.map(([label,value])=>`${label()} ${value}/10`).join(' · '));show('previewScores',scores.length>0);
 const partial=visual?.startsWith('partial:');
 text('previewSummary',()=>[partial?tr('已复核，视觉评分未达标。可查看评分和几何调整建议。','Visual review finished below the target score. Check the scores and proposed layout.'):'',critic?.summary].filter(Boolean).join(' '));
 show('previewSummary',partial||!!critic?.summary);
 show('opticalPreview',true);
}
async function resolvePreview(action){
 if(!previewPlan||busy())return;
 const planId=previewPlan.planId;
 await exclusive(async()=>{
  try{
   const r=await request('optical_resolve_plan',{planId,action});
   finishStrip(system(r.message));
   updateStatus(await request('status'));
  }finally{clearPreview();}
 });
}
function opticalConfirm(r){
 const d=$('opticalDlg'),box=$('consentUpload'),can=!!r.canUpload,{seconds,tokens}=r.estimate||{};
 text('opticalEstimate',seconds!=null?words(`预计约 ${seconds} 秒，约 ${tokens} Token。`,` About ${seconds} ${plural('second',seconds)} and ${tokens} ${plural('token',tokens)}.`):'');
 $('opticalNotice').replaceChildren(...(r.notice||[]).map(n=>el('li','',system(n))));
 box.checked=false;box.disabled=!can;show('uploadRow',can);
 const label=()=>text('opticalMode',()=>can&&box.checked?
  tr('本次运行：几何求解加视觉评审，当前页渲染图将上传给本机 Claude Code。','This run uses geometry and visual review. Local Claude Code will send an image of this slide for review.'):
  tr('本次运行：仅本地几何，页面渲染图不离开本机。','This run uses local geometry. The slide image stays on this computer.')+
  (!can&&r.reason?tr(`（${r.reason}）`,` (${systemText(r.reason)})`):''));
 box.onchange=label;label();d.returnValue='cancel';
 return new Promise(resolve=>{d.onclose=()=>{const go=d.returnValue==='yes',up=go&&can&&box.checked;box.checked=false;resolve(go?up:null);};d.showModal();});
}
async function advanced(){
 if(!status.bound)throw Error('请先打开文稿。');
 const scope=opticalScope();
 const consent=await opticalConfirm(await request('optical_prepare'));
 if(consent!==null)await exclusive(()=>runOptical(consent,scope));
}
async function runOptical(consentUpload,scope){
 clearPreview();
 openStrip(consentUpload?words('几何求解加视觉评审（本次已授权上传当前页渲染图）','Geometry and visual review · slide image approved for this run'):words('仅本地几何','Local geometry only'));
 try{
  const r=await request('optical_run',{...scope,consentUpload,previewOnly:true});
  finishStrip(()=>[resolveText(OUTCOME[r.outcome]||r.outcome),
   r.moved?tr((r.outcome==='preview_only'?'建议调整 ':'移动 ')+r.moved+' 处',`${r.moved} ${r.outcome==='preview_only'?'proposed':'applied'} ${r.moved===1?'change':'changes'}`):'',
   r.visual?.startsWith('partial:')?tr('已复核，评分未达标','Reviewed below target score'):
    r.visual==='reviewed'?tr('已复核','Reviewed'):r.visual?tr('视觉评审已跳过','Visual review skipped'):'',systemText(r.message)].filter(Boolean).join(' · '),r.outcome==='failed');
  updateStatus(await request('status'));
  if(r.preview)showPreview(r.preview,r.critic,r.visual);
 }catch(e){finishStrip(system(String(e?.message||e)),true);throw e;}
}
function openStrip(label){
 for(const li of $('stages').children)setStage(li,'pending');
 text('opticalLabel',label);show('opticalLabel',!!label);text('opticalDetail','');$('opticalDetail').classList.remove('error');
 stripDone=false;text('opticalStop',words('取消','Cancel'));$('opticalStop').disabled=false;show('opticalStrip',true);
}
function finishStrip(detail,bad=false){
 for(const li of $('stages').children)if(li.dataset.state==='pending')setStage(li,'idle');
 stripDone=true;text('opticalDetail',detail);$('opticalDetail').classList.toggle('error',bad);
 text('opticalStop',words('收起','Hide'));$('opticalStop').disabled=false;
}
function setStage(li,state){li.dataset.state=state;localized(li.lastElementChild,STAGE_STATE[state]||state);}
function opticalEvent({stage,state,detail}){
 if((stage==='ShadowClone'&&state==='running'&&stripDone)||$('opticalStrip').hidden)openStrip('');
 const li=[...$('stages').children].find(x=>x.dataset.stage===stage);
 if(li)setStage(li,stage==='VisualReview'&&detail?.startsWith('partial:')?'reviewed':state);
 const note=()=>{
  if(detail?.startsWith('skipped:'))return tr('已跳过视觉评审','Visual review skipped');
  if(detail?.startsWith('partial:'))return tr('已复核，评分未达标','Reviewed below target score');
  return systemText(detail||'');
 };
 if(detail&&!stripDone)text('opticalDetail',note);
 if(stage==='Apply'&&['done','skipped','failed'].includes(state)&&!stripDone&&!job)finishStrip(note,state==='failed');
}
function hideTweak(){clearTimeout(tweakTimer);tweak=null;show('tweakBar',false);}
function showTweak(d){
 clearTimeout(tweakTimer);tweak=d;
 const moved=d.summary?.moved||0,font=d.summary?.fontChanged||0;
 text('tweakText',words(`检测到你手动微调了 ${moved+font} 处，是否据此更新样式「${d.profile}」？`,
  `You made ${moved+font} ${(moved+font)===1?'manual adjustment':'manual adjustments'}. Update style “${d.profile}”?`));
 title('tweakBar',words(`位置 ${moved} 处，字号 ${font} 处`,`${moved} position ${plural('change',moved)}, ${font} font size ${plural('change',font)}`));
 show('tweakYes',true);show('tweakNo',true);show('tweakBar',true);
}
async function tweakAnswer(yes){
 const t=tweak;if(!t)return;
 $('tweakYes').disabled=$('tweakNo').disabled=true;
 try{
  if(!yes){await request('tweak_dismiss',{id:t.id});if(tweak===t)hideTweak();return;}
  const r=await request('tweak_confirm',{id:t.id});await refreshStyles();
  if(tweak!==t)return;
  text('tweakText',words(`样式「${r.profile}」已更新到 v${r.version}，可在样式菜单中回退。`,
   `Updated “${r.profile}” to v${r.version}. Restore an earlier version from the style menu.`));show('tweakYes',false);show('tweakNo',false);
  tweakTimer=setTimeout(hideTweak,8000);
 }finally{$('tweakYes').disabled=$('tweakNo').disabled=false;}
}
const OVERLOAD_METRICS=new Map(Object.entries({boxes:words('对象数','Objects'),textChars:words('字数','Text characters'),
 requiredArea:words('所需面积','Required area'),availableArea:words('可用面积','Available area'),minFontPt:words('最小字号','Minimum font size')}));
const SMALL_FONT=words('字号低于下限','Font below minimum');
const OVERLOAD_VIOLATIONS=new Map(Object.entries({overlap:words('对象重叠','Overlapping objects'),margin:words('超出安全边距','Outside safe margins'),
 overflow:words('内容溢出','Text overflow'),text_width:words('文本框太窄','Text box too narrow'),font:SMALL_FONT,font_too_small:SMALL_FONT}));
const OVERLOAD_OPTIONS=new Map(Object.entries({condense:'Shorten text',split:'Split into two slides',relax_font:'Use smaller fonts',cancel:'Cancel'}));
const overloadLabel=o=>tr(o.label,OVERLOAD_OPTIONS.get(o.id)||systemText(o.label));
function overloadValue(value){
 return value==null?'':typeof value==='object'?JSON.stringify(value):String(value);
}
function overloadDetail({id,detail}){
 if(id==='split'&&Array.isArray(detail?.page1)&&Array.isArray(detail?.page2))
  return tr(`第 1 页保留 ${detail.page1.length} 项，第 2 页放入 ${detail.page2.length} 项`,
   `Slide 1 keeps ${detail.page1.length} ${plural('item',detail.page1.length)}, slide 2 takes ${detail.page2.length}.`);
 if(id==='relax_font'&&Number.isFinite(detail?.suggestedMinFontPt))return tr(`建议字号下限 ${detail.suggestedMinFontPt} pt`,`Suggested minimum: ${detail.suggestedMinFontPt} pt`);
 return systemText(overloadValue(detail));
}
function overloadViolation(v){
 if(!v||typeof v!=='object')return systemText(overloadValue(v));
 const label=resolveText(OVERLOAD_VIOLATIONS.get(v.type))||overloadValue(v.type)||tr('布局违规','Layout constraint');
 const ids=Array.isArray(v.ids)?v.ids.filter(Number.isInteger).map(id=>'#'+id):[];
 return ids.length?label+tr('（对象 '+ids.join('、')+'）',` (${plural('object',ids.length)} ${ids.join(', ')})`):label;
}
function overloadCard(d){
 const c=card(words('页面信息密度过高','Slide is too dense')),opts=el('div','opts');
 line(c,d.reason?system(d.reason):words('在保持可读性的前提下无法排出美观的版面。','The slide content cannot fit at a readable size.'));
 const metrics=Object.entries(d.metrics||{});
 if(metrics.length)line(c,()=>metrics.map(([k,v])=>(resolveText(OVERLOAD_METRICS.get(k))||k)+tr('：',': ')+overloadValue(v)).join(tr('　·　',' · ')));
 if(d.violations?.length){const ul=el('ul');for(const v of d.violations)ul.append(el('li','',()=>overloadViolation(v)));c.append(ul);}
 const state=line(c,words('原稿未改动。','Presentation left intact.'),'ok');
 const options=(d.options||[]).some(o=>o.id==='cancel')?d.options:[...(d.options||[]),{id:'cancel',label:'取消',detail:'保持原样'}];
 for(const o of options){
  const b=btn('',async()=>{
   if(o.id==='cancel'){try{await request('overload_resolve',{id:d.id,option:'cancel'});}catch{}return c.remove();}
   const r=await request('overload_resolve',{id:d.id,option:o.id}),follow=r.followUpPrompt;
   const draft=!!$('ask').value.trim();
   localized(state,follow?(draft?words('后续指令待发送。','Follow-up is ready to send.'):
    words('已生成后续指令并交给对话。','Follow-up sent to chat.')):r.message?system(r.message):words('已处理。','Done.'));
   opts.replaceWith(el('small','ok',()=>tr(`已选择「${o.label}」。`,`Selected “${overloadLabel(o)}”.`)+
    (follow&&draft?tr(` 输入框有未发送内容，后续指令未自动发送：${follow}`,` Your draft was kept. Follow-up to send: ${systemText(follow)}`):'')));
   if(follow&&!draft){$('ask').value=systemText(follow);resize();dispatch('send');}
  });
  b.append(el('strong','',()=>overloadLabel(o)),el('small','',()=>overloadDetail(o)));opts.append(b);
 }
 c.append(opts);scrollEnd();
}
const PERM_RISK={regular:words('需要确认','Approval needed'),high:words('高风险','High risk'),script:words('脚本 · 高风险','Script · high risk')};
const PERM_DONE={allow_once:words('允许一次','Allowed once'),copy_allow:words('副本放行','Copy approved'),deny:words('已拒绝','Denied')};
function permissionTitle(d){
 const raw=String(d.title||'');
 const op=String(d.tool||'').replace(/^mcp__ppt_live__/,'');
 return ()=>systemText(raw===op&&locale()==='en'&&Object.hasOwn(titles,op)?operationTitle(op):raw)||tr('需要确认','Approval needed');
}
function permissionSummary(raw,detail,ids){
 if(locale()!=='en'||!raw.startsWith('将修改：'))return systemText(raw);
 const target=[Number.isInteger(detail.slideId)?'slide ID '+detail.slideId:Number.isInteger(detail.refNo)?'reference @'+detail.refNo:'',
  ids.length?plural('object',ids.length)+' '+ids.map(id=>'#'+id).join(', '):''].filter(Boolean);
 return target.length?'This will edit '+target.join(' · ')+'.':systemText(raw);
}
const permCards=new Map();let permSeq=0;
function permTag(){
 for(const [k,e] of permCards)if(!e.el.isConnected)permCards.delete(k);
 const open=[...permCards.values()].filter(e=>e.state==='pending'||e.state==='sending');
 open.forEach((e,i)=>localized(e.tag,open.length>1?words(`待确认 ${i+1}/${open.length}`,`Pending ${i+1}/${open.length}`):''));
}
function permissionCard(d){
 if(!d||!['string','number'].includes(typeof d.id)||permCards.has(d.id))return;
 const risk=d.risk==='regular'||d.risk==='script'?d.risk:'high',n=++permSeq,c=el('section','card perm');
 const title=permissionTitle(d),e={id:d.id,el:c,title,state:'pending',btns:[],tag:el('small','queueTag')};
 c.dataset.risk=risk;c.dataset.permId=String(d.id);c.setAttribute('role','alertdialog');c.setAttribute('aria-modal','false');
 const t=d.detail||{},ids=Array.isArray(t.ids)?t.ids.filter(Number.isInteger):[];
 const head=el('div','permHead'),name=el('strong','',title),sum=el('div','sum',()=>permissionSummary(String(d.summary||''),t,ids));
 name.id='permT'+n;sum.id='permS'+n;c.setAttribute('aria-labelledby',name.id);c.setAttribute('aria-describedby',sum.id);
 head.append(el('span','risk',PERM_RISK[risk]),name,e.tag);c.append(head,sum);
 if(Number.isInteger(t.slideId)||ids.length||Number.isInteger(t.refNo))c.append(el('small','where',()=>tr('目标：','Target: ')+[
  Number.isInteger(t.slideId)?tr('幻灯片 ID ','Slide ID ')+t.slideId:'',ids.length?tr('对象 ',plural('Object',ids.length)+' ')+ids.map(i=>'#'+i).join(' '):'',
  Number.isInteger(t.refNo)?tr('引用 @','Reference @')+t.refNo:''].filter(Boolean).join(tr('　·　',' · '))));
 if(risk==='script'||(typeof d.script==='string'&&d.script)){
  const pre=el('pre','script',typeof d.script==='string'?d.script:'');
  pre.tabIndex=0;pre.setAttribute('role','region');localized(pre,words('将执行的脚本全文','Full script to run'),'aria-label');c.append(pre);
  if(!pre.textContent)c.append(el('small','warn',words('未收到脚本全文，建议拒绝。','The full script is missing. Deny this request.')));
 }
 if(risk==='script')c.append(el('small','note',words('具本机用户权限，外部副作用不可回退','Runs with your local permissions. External changes cannot be undone here.')));
 if(typeof d.warning==='string'&&d.warning)c.append(el('small','warn',system(d.warning)));
 if(risk!=='regular')c.append(el('strong','always',words('每次都需确认。','Approval is required every time.')));
 const bar=el('div','permBtns');
 const mk=(label,decision,css='')=>{const b=el('button',css,label);b.type='button';b.onclick=()=>permDecide(e,decision);e.btns.push(b);bar.append(b);};
 mk(words('允许一次','Allow once'),'allow_once');
 if(risk==='regular'&&d.canCopyAllow===true)mk(words('本次副本放行','Allow for this copy'),'copy_allow');
 mk(words('拒绝','Deny'),'deny','deny');
 c.append(bar);permCards.set(d.id,e);$('conversation').append(c);show('empty',false);permTag();scrollEnd();
}
async function permDecide(e,decision){
 if(e.state!=='pending')return;
 e.state='sending';for(const b of e.btns)b.disabled=true;
 try{
  const r=await request('permission_decide',{id:e.id,decision});
  if(r?.ok!==true)throw Error('主机未确认这项决定，请重试或拒绝。');
  if(e.state==='cancelled')return;
  e.state='done';
  const voided=decision!=='deny'&&r.allowed===false;
  e.el.replaceChildren(el('small','permLog',()=>{
   const reason=r.reason||'绑定已变化';
   return (voided?tr(`授权已作废（${reason}）`,`Approval withdrawn (${systemText(reason)})`):PERM_DONE[decision]())+' · '+e.title();
  }));
  e.el.classList.add('done');e.el.removeAttribute('role');e.el.removeAttribute('aria-labelledby');e.el.removeAttribute('aria-describedby');localized(e.el,words('权限记录','Permission history'),'aria-label');
  if(decision==='copy_allow'&&!voided){status={...status,permission:{...perm(),copyAllow:true}};updateMode();}
 }catch(err){
  if(e.state==='sending'){e.state='pending';for(const b of e.btns)b.disabled=false;}
  notice(err,true);
 }finally{permTag();}
}
function permissionCancel(d){
 const e=permCards.get(d?.id);
 if(!e||e.state==='done'||e.state==='cancelled')return;
 e.state='cancelled';for(const b of e.btns)b.disabled=true;
 e.el.classList.add('cancelled');localized(e.tag,words('已取消','Canceled'));permTag();
}
const permissionsEnd=()=>{for(const e of permCards.values())permissionCancel(e);};
function permissionState(d){
 status={...status,permission:{...perm(),copyAllow:!!d?.copyAllow}};updateMode();
 if(!d?.copyAllow&&d?.reason)notice(()=>tr('副本放行已关闭：','Copy approval ended: ')+systemText(d.reason));
}
function fullDialog(){
 const d=$('fullDlg'),input=$('fullConfirm'),go=$('fullGo');
 input.value='';go.disabled=true;d.returnValue='cancel';input.oninput=()=>{go.disabled=input.value!==FULL_CONFIRM;};
 return new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue==='yes'&&input.value===FULL_CONFIRM);d.showModal();});
}
async function fullSwitch(){
 const sw=$('fullSwitch');
 try{
  if(!sw.checked)return await setPermission('permission_full_tools',{enable:false,confirm:''});
  sw.checked=false;
  if(await fullDialog())await setPermission('permission_full_tools',{enable:true,confirm:FULL_CONFIRM});
 }finally{$('fullConfirm').value='';onOff('fullSwitch',!!perm().fullTools);}
}
async function push({payload:p}){
 if(p.event==='selection')observe(p.data);
 if(p.event==='excel_state')updateSource(p.data);
 if(p.event==='step'&&running)completed.push(p.data);
 if(p.event==='transaction'&&progress){
  const stage=({save_copy:words('保存工作副本','Save working copy'),write_package:words('写入工作簿和图表','Write workbook and chart'),
   verify_layout:words('核对排版','Verify layout'),open_revision:words('打开修订','Open revision'),
   verified_saved_objects:words('读回源表和图表','Verify saved table and chart'),retry_occupied:words('文件暂被占用，有限重试','File in use. Retrying…')})[p.data.stage];
  if(stage)localized(progress,()=>stage()+tr(' · 幻灯片 ID ',' · Slide ID ')+p.data.slideId);
 }
 if(p.event==='revision'){
  text('filename',p.data.name);
  if(following)invoke('dock',{mode:'split',title:p.data.name}).catch(e=>notice(e,true));
  if(!running)request('status').then(updateStatus).catch(e=>notice(e,true));
 }
 if(p.event==='docking')refreshDock(p.data);
 if(p.event==='warning')notice(p.data,true);
 if(p.event==='optical')opticalEvent(p.data);
 if(p.event==='optical_plan_invalidated'){
  lastInvalidatedPlan=p.data.planId;if(previewPlan?.planId===lastInvalidatedPlan)clearPreview();
 }
 if(p.event==='tweak')showTweak(p.data);
 if(p.event==='overload')overloadCard(p.data);
 if(p.event==='permission')permissionCard(p.data);
 if(p.event==='permission_cancel')permissionCancel(p.data);
 if(p.event==='permission_state')permissionState(p.data);
 if(p.event==='disconnect'){permissionsEnd();hideTweak();refs=[];updateSource(null);updateStatus({...status,path:null,bound:false});observe(null,true);notice(p.data,true);}
 if(p.event==='progress'&&progress){
  if(p.data.script)scripts.push(p.data.script);
  if(p.data.op){steps.push(p.data.op);localized(progress,()=>operationTitle(p.data.op)+'…');}
  else if(p.data.text){
   localized(progress,p.data.text.slice(-210));
   if(planLines.length<12)planLines.push(p.data.text.slice(0,800));
  }
  scrollEnd();
 }
}
async function init(){
 for(const n of document.querySelectorAll('[data-i]'))n.insertAdjacentHTML('afterbegin',icon(n.dataset.i));
 for(const dialog of document.querySelectorAll('dialog')){
  const button=el('button','language-toggle');button.type='button';dialog.append(button);
 }
 initLanguage();
 const kinds=[['column','柱形图','Column'],['bar','条形图','Bar'],['line','折线图','Line'],['area','面积图','Area'],
  ['pie','饼图','Pie'],['doughnut','圆环图','Doughnut'],['stacked','堆积柱形','Stacked column'],['stackedBar','堆积条形','Stacked bar'],
  ['combo','组合图','Combo'],['scatter','散点图','Scatter']];
 $('kind').append(...kinds.map(([value,zh,en])=>localized(new Option('',value),words(zh,en))));
 document.addEventListener('click',e=>{
  const b=e.target.closest('button'),id=b?.dataset.do;
  if(e.target===$('notice'))show('notice',false);
  menus(id);
  if(b?.dataset.replaceData!=null&&!running){
   workbookDialog(dataRefs[Number(b.dataset.replaceData)]).catch(e=>notice(e,true));return;
  }
  if(b?.dataset.locate&&!running){
   const item=refs.find(r=>r.refNo===Number(b.dataset.locate));
   request('locate_reference',item).catch(e=>notice(e,true));return;
  }
  if(b?.dataset.ref&&!running){
   const a=$('ask');a.setRangeText('@'+b.dataset.ref+' ',a.selectionStart,a.selectionEnd,'end');
   a.focus();resize();return;
  }
  if(b?.dataset.remove!=null&&!running){
   const key=b.dataset.remove;
   if(key==='template')return dispatch('current');
   if(key==='rows')rows=null;else if(key==='image')imagePath=null;else if(key.startsWith('data'))dataRefs.splice(Number(key.slice(4)),1);else refs.splice(Number(key),1);
   renderRefs();return;
  }
  if(id&&!MENUS.includes(id))dispatch(id);
 });
 document.addEventListener('keydown',e=>{if(e.key==='Escape')menus();});
 $('ask').onkeydown=e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();if(!running)dispatch('send');}};
 $('profileMenu').onclick=e=>e.stopPropagation();
 $('quick').onkeydown=e=>{
  const k={ArrowRight:1,ArrowLeft:-1}[e.key],bs=[...$('quick').querySelectorAll(':scope>button:not(:disabled)')],i=bs.indexOf(document.activeElement);
  if(k&&i>=0){e.preventDefault();bs[(i+k+bs.length)%bs.length].focus();}
 };
 $('copyChip').onclick=guard(()=>setPermission('permission_revoke'));
 $('fullSwitch').onchange=guard(fullSwitch);
 $('tweakYes').onclick=guard(()=>tweakAnswer(true));$('tweakNo').onclick=guard(()=>tweakAnswer(false));
 $('previewApply').onclick=guard(()=>resolvePreview('apply'));
 $('previewDiscard').onclick=guard(()=>resolvePreview('discard'));
 $('fastUndo').onclick=guard(()=>{if(!busy()&&fastUndoBinding===status.bindingId)return load('rewind');return Promise.resolve();});
 $('opticalStop').onclick=()=>{
  if(stripDone)return show('opticalStrip',false);
  $('opticalStop').disabled=true;text('opticalDetail',words('正在取消…','Canceling…'));
  request('optical_cancel').catch(e=>{notice(e,true);$('opticalStop').disabled=false;});
 };
 $('localTab').onchange=()=>localNames();$('allow').onchange=e=>{if(e.target.name==='mode'){chosen=e.target.value;updateMode();}};$('ask').oninput=resize;$('grid').oninput=range;$('source').onchange=renderRefs;
 $('ask').onpaste=e=>{
  const raw=e.clipboardData.getData('text/plain');
  if(!raw.includes('\t')||running)return;
  try{
   const grid=parse(raw);if(!grid.length||grid[0].length<2)return;
   e.preventDefault();
   if(rows){$('grid').value=raw;range();$('sheet').showModal();return;}
   rows=grid;renderRefs();
  }catch(err){notice(err,true);}
 };
 if(!bridge)return notice(words('请从 Windows 测试包启动 PowerPointLive.exe。','Start PowerPointLive.exe from the Windows package.'),true);
 await bridge.event.listen('bridge',push);await bridge.event.listen('reference',()=>dispatch('pin'));
 for(const type of ['enter','leave','drop'])await bridge.event.listen('tauri://drag-'+type,async({payload})=>{
  document.body.classList.toggle('drag',type==='enter');
  if(type!=='drop'||working||running)return;
  const path=payload.paths?.[0]||'';
  if(/\.(png|jpe?g)$/i.test(path)){imagePath=path;renderRefs();return;}
  if(/\.xlsx$/i.test(path)){workbookDialog(null,path).catch(e=>notice(e,true));return;}
  if(!/\.pptx$/i.test(path))return notice(words('请拖入 .pptx、.xlsx、PNG 或 JPG。','Drop a .pptx, .xlsx, PNG or JPG file.'),true);
  working=true;try{await load('open',path);}catch(e){notice(e,true);updateStatus(await request('status'));}finally{working=false;}
 });
 updateStatus(await request('status'));await refreshStyles();defaults();updateMode();following=$('split').checked;resetInputs();
 if(status.bound)await load('reconnect');
 const tools=await request('tools');text('count',words(`MCP 工具 · ${tools.length} 项`,`MCP tools · ${tools.length}`));text('tools',tools.map(t=>t.name).join(' · '));
}
init().catch(e=>notice(e,true));
