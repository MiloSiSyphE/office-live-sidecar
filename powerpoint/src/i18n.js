'use strict';

const LANGUAGE_KEY = 'powerpoint-live.language';
const readLanguage = () => {
 try { return localStorage.getItem(LANGUAGE_KEY) === 'en' ? 'en' : 'zh-CN'; }
 catch { return 'zh-CN'; }
};
let language = readLanguage();
document.documentElement.lang = language;

const locale = () => language;
const tr = (zh,en) => language === 'en' ? en : zh;
const words = (zh,en) => (lang=locale()) => lang === 'en' ? en : zh;
const resolveText = value => typeof value === 'function' ? value() : value;

// Keep bindings on existing nodes so a language change preserves focus, open
// details and dialogs, form values, and the identity of pending action cards.
const localizedNodes = new WeakMap();
function localized(node,value,attribute='') {
 let bindings=localizedNodes.get(node);
 if(typeof value==='function') {
  if(!bindings) {
   bindings=new Map();localizedNodes.set(node,bindings);
   node.dataset.localized='';
  }
  bindings.set(attribute,value);
 } else bindings?.delete(attribute);
 writeLocalized(node,attribute,resolveText(value));
 return node;
}
function writeLocalized(node,attribute,value) {
 if(attribute)node.setAttribute(attribute,value);
 else node.textContent=value;
}
function setLocale(next) {
 language=next==='en'?'en':'zh-CN';
 try { localStorage.setItem(LANGUAGE_KEY,language); } catch { /* Use the in-memory choice. */ }
 document.documentElement.lang=language;
 renderLanguage();
}
function renderLanguage() {
 for(const node of document.querySelectorAll('[data-localized]')) {
  for(const [attribute,value] of localizedNodes.get(node))writeLocalized(node,attribute,value());
 }
 for(const button of document.querySelectorAll('.language-toggle')) {
  button.textContent=tr('EN','中文');
  button.title=tr('Switch to English','切换为中文');
  button.setAttribute('aria-label',button.title);
  button.lang=tr('en','zh-CN');
 }
}
function initLanguage() {
 for(const attribute of ['', 'title','aria-label','placeholder']) {
  const key=attribute?'data-en-'+attribute:'data-en';
  for(const node of document.querySelectorAll('['+key+']')) {
   const original=attribute?node.getAttribute(attribute):node.textContent;
   if(node instanceof HTMLOptionElement&&!attribute)node.dataset.zh=original;
   localized(node,words(original,node.getAttribute(key)),attribute);
  }
 }
 for(const button of document.querySelectorAll('.language-toggle')) {
  button.addEventListener('click',event=>{
   event.stopPropagation();
   setLocale(tr('en','zh-CN'));
  });
 }
 renderLanguage();
}

// Only call this for application-owned diagnostics and fixed bridge fields.
// Keep names, prompts, file paths, worksheet cells and model responses intact.
const systemMessages = new Map(Object.entries({
 '还有未闭合的双引号。':'Check for an unclosed double quote.',
 '准备安全副本':'Prepare safe copy',
 '优化版面位置':'Optimize layout',
 '检查视觉观感':'Visual review',
 '写入画布':'Apply to slide',
 '取消':'Cancel',
 '保持原样':'Keep as is',
 '数据最多 5000 行、200 列，合计不超过 5 万个单元格。':'Use at most 5,000 rows, 200 columns and 50,000 cells.',
 '未找到本机 Claude Code':'Claude Code was not found',
 '没有找到 Claude Code':'Claude Code was not found',
 '本机 Claude Code 未登录':'Local Claude Code is signed out',
 '固定的文稿或窗口已关闭或更换。请重新选择文稿。':'The pinned presentation or window was closed or replaced. Select the presentation again.',
 '请重新选择已打开的文稿。':'Select an open presentation again.',
 '当前文稿为只读连接。请先复制工作副本。':'This presentation is connected as read only. Create a working copy first.',
 'PowerShell 需要前台是已固定的工作副本。请切回副本后再执行。':'PowerShell requires the pinned working copy in the foreground. Switch back to it and try again.',
 '请在 Windows 上运行桌面版 PowerPoint。':'Run desktop PowerPoint on Windows.',
 '找不到 Microsoft PowerPoint，请安装桌面版 Office。':'PowerPoint was not found. Install desktop Microsoft Office.',
 '请先打开演示文稿。':'Open a presentation first.',
 '当前文稿没有幻灯片，请先新增一页。':'This presentation has no slides. Add a slide first.',
 '工作副本只读，请检查受保护视图。':'The working copy is read only. Check whether it is in Protected View.',
 '没有可重试的文稿实例，请从文件菜单重新选择。':'There is no presentation to reconnect. Select it again from the file menu.',
 '请选择有效的 .pptx 文件。':'Choose a valid .pptx file.',
 '请先将演示文稿另存为 .pptx。':'Save the presentation as .pptx first.',
 '工作副本文件已不存在。请从文件菜单重新打开或导入文稿。':'The working copy is missing. Reopen or import the presentation from the file menu.',
 '工作副本已在其他窗口打开。请关闭该窗口后重试，或从文件菜单重新选择文稿。':'The working copy is open in another window. Close that window and try again, or select the presentation again.',
 '锚定文稿存在多个编辑窗口。请关闭多开的视图后重试。':'The pinned presentation has several editing windows. Close the extra views and try again.',
 '锚定窗口正在处理 Office 编辑。请退出编辑后再试。':'The pinned window is busy with an Office edit. Exit editing and try again.',
 '上一次目标确认已失效，请重新发送完整指令。':'The earlier target confirmation expired. Send the full request again.',
 '引用编号重复，请重新选择。':'The reference numbers are duplicated. Select the references again.',
 '每轮最多引用 16 个 Excel 数据区域。':'Reference up to 16 Excel ranges per turn.',
 '无效的制图来源。':'Select a valid chart data source.',
 '最多保留 40 处引用。':'Keep up to 40 references.',
 '引用编号重复或无效。':'The reference number is duplicated or invalid.',
 '所附区域的列数不一致。':'Rows in the attached range have different numbers of columns.',
 '当前对象不是嵌入式 Excel 工作表。':'The selected object is not an embedded Excel worksheet.',
 '请单击选中一个嵌入式 Excel 对象的外框。':'Click the border of one embedded Excel object to select it.',
 '请只选择一个原生图表。':'Select one native chart.',
 '请先在 PowerPoint 中选中要编辑的对象。':'Select the objects to edit in PowerPoint first.',
 '仅支持导出 PPTX 或 PDF。':'Export as PPTX or PDF.',
 '数据范围须在 5000 行、200 列、共 50000 格内。可先在 Excel 中精简数据或删除多余格式。':'Use up to 5,000 rows, 200 columns and 50,000 cells. Reduce the range or remove excess formatting in Excel.',
 '图表至少需两行两列，首行为表头，首列为分类。':'Use at least two rows and two columns for a chart, with headers in the first row and categories in the first column.',
 '饼图或圆环图请选择一列分类和一列数值。':'For a pie or doughnut chart, select one category column and one value column.',
 '双轴组合图至少需要两个数值系列。':'Use at least two value series for a dual-axis combo chart.',
 '连接已关闭':'The connection was closed',
 'PowerPoint 服务已退出':'The PowerPoint service exited',
 'PowerPoint 服务返回的数据格式无效':'The PowerPoint service returned invalid data',
 'PowerPoint 服务已断开。下一次操作时会重新连接，请先核对上次修改。':'The PowerPoint service disconnected. It will reconnect on your next action. Check the previous changes first.',
 'PowerPoint 服务写入失败，请核对幻灯片后重试。':'Could not write to PowerPoint. Check the slides and try again.',
 '贴合服务已停止':'Window docking stopped',
 '无法识别的贴合方式':'Unrecognized docking mode',
 '当前显示器工作区太窄，请降低显示缩放或暂停贴合。':'The display workspace is too narrow. Reduce display scaling or pause docking.',
 'Alt+L 已被占用，请使用引用按钮。':'Alt+L is already in use. Use the reference button.',
 '不支持的文件类型':'Unsupported file type',
 '文件路径编码无效':'The file path has invalid encoding',
 '请使用所选格式的文件扩展名。':'Use the file extension for the selected format.',
 '文件已存在。请使用新文件名。':'That file already exists. Choose a new name.',
 '选择的文件过多或路径过长，请减少后重试。':'Select fewer files or use shorter paths and try again.',
 '请先打开文稿。':'Open a presentation first.',
 '请先打开工作副本。':'Open a working copy first.',
 '请先连接有效的工作副本。':'Connect to a valid working copy first.',
 '请先重新连接已有工作副本。':'Reconnect to your working copy first.',
 '请告诉 Claude 你想怎么做。':'Tell Claude what you would like to do.',
 '文稿连接已失效，请从文件菜单重新选择。':'The presentation connection was lost. Select it again from the file menu.',
 '请切回正在编辑的工作副本。':'Switch back to the working copy you are editing.',
 '请选用粘贴的数据，或移除附件后从已有 Excel 表制图。':'Use the pasted data or remove the attachment to chart from an existing Excel table.',
 '请先选择 Excel 文件。':'Choose an Excel file first.',
 '列映射请用逗号分隔的正整数。':'Enter column numbers as positive integers separated by commas.',
 '没有可连接的 PowerPoint 编辑窗口。':'No PowerPoint editing window is available to connect.',
 '最多保留 16 个 Excel 区域。':'Keep up to 16 Excel ranges.',
 '最多保留 40 处引用，请减少选区或移除旧引用。':'Keep up to 40 references. Select fewer objects or remove older references.',
 '主机未确认这项决定，请重试或拒绝。':'The host did not confirm this decision. Try again or deny it.',
 '无法从当前窗口读取选区。':'Could not read the selection in the current window.',
 '工具不可用':'The tool is unavailable',
 '请等本轮对话完成或先停止。':'Wait for this turn to finish or stop it first.',
 '请输入问题。':'Enter a question.',
 '请先导入或新建演示文稿。':'Import or create a presentation first.',
 '本轮文稿绑定已失效。':'The presentation connection for this turn was lost.',
 '没有待重连的工作副本。':'There is no working copy to reconnect.',
 '没有可以回退的轮次。':'There is no turn to rewind.',
 '请选择 ZIP 路径。':'Choose a .zip file path.',
 '当前原件只读。此操作需要工作副本。':'The original is read only. This action requires a working copy.',
 '全工具需要先在设置中启用并再次确认。':'Enable and confirm full tools in settings first.',
 '文稿已切换或失效，副本放行已清除。':'The presentation changed or disconnected. Approval for the copy was cleared.',
 '已撤销副本放行。':'Approval for this copy was revoked.',
 '绑定已变化':'The document connection changed',
 '文稿或页面已变化，请重新选择。':'The presentation or slide changed. Select it again.',
 '页面、文稿或对象已变化，请重新预览。':'The slide, presentation or objects changed. Preview again.',
 '绑定已变化，已停止。':'The presentation connection changed. The operation stopped.',
 '绑定已变化，请重新发起。':'The presentation connection changed. Start again.',
 '锚定 PowerPoint 窗口当前禁止输入。请检查该文稿及 Excel 的对话框，恢复输入后再完成编辑。':'The pinned PowerPoint window cannot accept input. Check PowerPoint and Excel for dialogs, then finish editing.',
 '请按 Enter 提交单元格，再单击当前幻灯片空白处退出 Excel。':'Press Enter to commit the cell, then click a blank area on the slide to exit Excel.',
 '工作簿未读到已提交的新值。请检查输入并按 Enter 提交。':'The workbook did not return a newly committed value. Check your entry and press Enter to commit it.',
 'Office 正在处理编辑，稍后会重试一次。':'Office is processing the edit. It will retry shortly.',
 '当前为只读原件，只能本地几何计算，不会写入。':'The original is read only. Layout runs locally without writing to it.',
 '没有找到 Claude Code，只做本地几何计算。':'Claude Code was not found. Layout runs locally.',
 '当前模式计算量较大、Token 消耗较高、耗时较长。':'This mode takes longer and can use more tokens.',
 '正在后台沙盒中计算最优布局，请暂勿对当前页进行大幅度增删，以免触发状态冲突。':'Layout runs in a sandbox. Avoid adding or removing objects on this slide during the run.',
 '勾选后，本轮会把当前页的渲染图交给本机已登录的 Claude Code 做一次视觉评审，评审后立即删除，不会发送其他页面。':'If selected, local Claude Code reviews one image of the current slide. The image is then deleted. Other slides are excluded.',
 '未授权上传时只做本地几何硬切。':'Without upload permission, layout uses local geometry only.',
 '完成后可用「回退上轮」撤销。':'Use Rewind last turn to undo after applying.',
 '当前布局无需微调。':'The current layout needs no adjustment.',
 '当前布局无需调整。':'The current layout needs no adjustment.',
 '方案已就绪，等待确认。':'The plan is ready for review.',
 '方案已就绪':'The plan is ready',
 'preview':'Preview ready',
 'read_only_original':'Read-only original',
 'overload':'Slide too dense',
 'readback':'Could not verify the applied changes',
 'cancelled':'Canceled',
 'stale':'Slide or presentation changed',
 '未授权上传，已跳过视觉评审':'Visual review skipped because upload was not approved',
 '请选择应用或放弃方案。':'Apply or discard the plan.',
 '请先在 PowerPoint 中选择要整理的页面。':'Select the slide you want to arrange in PowerPoint first.',
 '请切回已绑定文稿的目标页。':'Switch back to the target slide in the pinned presentation.',
 '写回后读回与方案不一致，请回退本轮后重试。':'The applied changes differ from the plan. Rewind this turn and try again.',
 '写回后读回与方案不一致，请回退后重试。':'The applied changes differ from the plan. Rewind and try again.',
 '没有待处理的澄清卡，或已失效。':'There is no active layout decision to resolve.',
 '澄清卡已更新，请重新选择。':'The layout options changed. Choose again.',
 '样式名称需为 1 到 60 个字符。':'Use a style name from 1 to 60 characters.',
 '请选择参考演示文稿。':'Choose reference presentations.',
 '请选择 1 到 5 份参考演示文稿，建议 2 到 3 份。':'Choose 1 to 5 reference presentations. Two or three are recommended.',
 '只能吸收已存在的 .pptx 文件。':'Choose existing .pptx files to learn from.',
 '参考文件超过 200 MB。':'The reference file is larger than 200 MB.',
 '没有可更新的样式档案。':'There is no style profile to update.',
 '方案已失效，请重新预览。':'The plan expired. Preview again.',
 '已应用到画布':'Applied to the slide',
 '已放弃预览方案':'Preview discarded',
 '已放弃预览方案。':'Preview discarded.',
 '信息密度过高，已停止，原稿未改动。':'The slide is too dense. The presentation was left intact.',
 '原件只读：已计算几何方案但未写入。':'The original is read only. The layout plan was calculated without writing.',
 '已应用通过几何校验的方案，视觉评审未达标。':'The applied plan passed geometry checks. Visual scores fell short.',
 '已应用。':'Applied.',
 '已按几何规则应用，未完成视觉评审。':'Applied using geometry checks. Visual review did not complete.',
 '已取消，原稿未改动。':'Canceled. The presentation was left intact.',
 '演算期间绑定或当前页已变化，已放弃写入。':'The presentation connection or slide changed during layout. The write was canceled.',
 '当前页已变化，已放弃写入。':'The slide changed. The write was canceled.',
 '放宽字号后仍无法排下，原稿未改动。':'The layout still does not fit with a smaller font. The presentation was left intact.',
 '当前页信息密度过高，在保持可读性的前提下无法排出不重叠、不越界的版面。建议精简文字，或拆分为两页。':'The slide is too dense to arrange without overlap or clipping at a readable size. Shorten the text or split it across two slides.',
 '版面过密':'The layout is too dense',
 '对象重叠':'Overlapping objects',
 '将在本机运行下面的脚本。':'The following script will run on this computer.',
 '将修改当前工作副本。':'This will edit the current working copy.',
 '具本机用户权限，外部副作用不可回退。':'Runs with your local permissions. External changes cannot be undone here.',
 '此操作每次都需要确认，不能被副本放行覆盖。':'Approve this action each time, even if the copy is already approved.',
 '通过 PowerShell 操作 PowerPoint':'Run PowerShell in PowerPoint',
 '删除页面':'Delete slide',
 '删除对象':'Delete objects',
 '对话已停止。已执行的修改可通过回退恢复。':'Chat stopped. Use Rewind last turn to undo changes already made.',
 '在本机运行命令（Bash）':'Run a local command (Bash)',
 '在本机运行 PowerShell':'Run local PowerShell',
 '写入本机文件':'Write a local file',
 '编辑本机文件':'Edit a local file',
 '编辑本机笔记本':'Edit a local notebook',
 '应用模板到整个副本':'Apply template to the whole copy',
 '（未知路径）':'(unknown path)',
 '执行失败':'The operation failed',
 '求解失败':'The layout could not be calculated',
}));

const systemPatterns = [
 [/^第 (\d+) 行列数不一致，请检查空格、制表符或逗号。$/, 'Row $1 has a different number of columns. Check spaces, tabs or commas.'],
 [/^@([0-9]+) 未在引用中，请重新引用或修改要求。$/, '@$1 is missing. Add the reference again or revise the request.'],
 [/^已应用到画布，调整了 (\d+) 个对象。$/, 'Applied to the slide and adjusted $1 objects.'],
 [/^已放宽字号并应用，调整了 (\d+) 个对象。$/, 'Applied a smaller minimum font size and adjusted $1 objects.'],
 [/^找不到 (.+)，请完整解压运行包。$/, 'Could not find $1. Extract the complete package.'],
 [/^文件对话框错误 (0x[\dA-F]+)$/, 'File dialog error $1'],
 [/^最多选择 (\d+) 份文件。$/, 'Select up to $1 files.'],
 [/^将修改本机文件：(.+)$/, 'This will edit a local file: $1'],
 [/^工具 (.+) 请求运行。$/, 'Tool $1 is requesting permission to run.'],
 [/^未获批准：(.+)。$/, 'Approval denied: $1.'],
 [/^失败：(.+)$/, 'Failed: $1'],
 [/^启动 PowerPoint 服务失败（(.+)）$/, 'Could not start the PowerPoint service ($1).'],
 [/^找不到对象 #(\d+)，请重新选取。$/, 'Object #$1 was not found. Select it again.'],
 [/^引用 @(\d+) 已失效，请重新选择。$/, 'Reference @$1 expired. Select it again.'],
 [/^副本已生成。可重试固定刚才打开的窗口。(.+)$/, 'The copy was created. Reconnect to the window you just opened. $1'],
 [/^副本已保存但无法打开。请从文件菜单重新选择。(.+)$/, 'The copy was saved but could not be opened. Select it again from the file menu. $1'],
 [/^(.*) 可在 PowerPoint 核对后点击「完成 Excel 编辑」重试。$/, '$1 Check PowerPoint, then choose Finish Excel editing to retry.'],
 [/^当前页信息密度过高。请精简文案并保持单页，涉及文本对象 ([\d, ]+)，字号不得低于 ([\d.]+) pt，不要删减事实数据。完成后用 optical_align 复核。$/, 'This slide is too dense. Shorten the text in objects $1 and keep it on one slide. Use at least $2 pt and retain all factual data. Then verify with optical_align.'],
 [/^当前页信息密度过高。请拆分为两页：第一页保留对象 ([\d, ]*)，第二页放入对象 ([\d, ]*)。先用 slide_duplicate 复制本页，再在两页各自删除对方的对象，完成后分别用 optical_align 复核。$/, 'Split this dense slide in two. Keep objects $1 on the first slide and $2 on the second. Use slide_duplicate first, remove the other slide’s objects from each copy, then verify both with optical_align.'],
];
function systemText(value) {
 if(locale()!=='en'||!value)return value;
 if(systemMessages.has(value))return systemMessages.get(value);
 for(const [pattern,english] of systemPatterns)if(pattern.test(value))return value.replace(pattern,english);
 return value;
}
const system = value => () => systemText(value);
