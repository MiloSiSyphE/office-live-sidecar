# PowerPoint Live 1.4.4 · 开发说明

## 交互与执行

- Rust + Tauri v2 仍为 PowerPointLive.exe。src-tauri/src/native.rs 按工作副本名称唯一匹配 PowerPoint 窗口，同名时暂停贴合，以 DWM 可见边界、工作区与 DPI 为准。约 110 ms 跟随，默认 68% / 32%。Alt + L 将侧栏带到前台并发出引用事件。静态 HTML、CSS、JS 编译进主程序。
- Office.cs 在 STA 持有固定的 Presentation 和 DocumentWindow，并用同一 STA 的规范 IUnknown 核对集合中的 COM 身份。每次新绑定产生 bindingId，通过校验后提交。常规读取、快照、写入和导出均解析已固定实例。关闭、另存或移除固定窗口会使绑定失效。同路径重开须重新选择。图表数据生成的已核验副本可在本轮显式继承绑定。诊断记录 bindingId 和 turnId。
- 原件连接以不透明候选编号选择打开的窗口。返回文件名、路径和该文稿内的窗口索引，选中后再次核对同一实例。当前版本只读原件，限制写入、保存、导出和导航。可通过新建或导入工作副本编辑。
- src/app.js 通过 chat 提交即时选区、固定引用和本轮附件。selection_refs 读取形状或缩略图多选，前端可拆分同页对象。引用最多 40 个，refNo 为正整数，移除后保留编号空缺。对话启动前按 slideId 加页内对象 ID 重读引用，完成时刷新标签。只在显式切换文稿或回退等操作时清掉引用。每轮至多保留 24 条操作摘要并向模型提供最近八轮上下文。
- Rust 通过 UTF-8 行 JSON 与 .NET 8 的 PowerPointComBridge.exe --host 通信。STA 串行处理 COM、消息泵、快照和约 550 ms 选区轮询。每个可写轮（受控编辑或全工具）启动前先 SaveCopyAs，运行本机 claude -p，使用临时 --mcp-config，不覆盖用户 MCP 目录，没有更改用户级权限。权限分三档，见下文「P0 权限与审批」。默认是受控编辑，不再默认 bypassPermissions。
- Protocol.cs 共 54 个工具。Conversation.cs 绑定目标、处理附件、按需取数和整理摘要。每个 MCP 连接都通过仅限当前用户的命名管道回到本轮宿主。独立 --mcp 仅供发现工具。实际调用通过当前绑定的会话。仅使用测试文稿开发。
- powershell_com 传入 script 和可选 refNo 或 slideId、ids。宿主在 STA 确认固定副本在前台并解析目标，将脚本、工作副本路径、引用 ID 和本轮完整表格经 UTF-8 标准输入交给独立的 Windows PowerShell 5.1 STA。命令行仅含固定的内嵌 ComRunner.ps1 驱动。驱动取得活动应用，核对文稿与可写性，用 SlideID 和 Shape.Id 解析 $slide、$shapes 和 $refs，随后运行模型脚本并再次核对文稿。变量定义见 AGENT_WORKFLOW_SPEC.md。宿主暂停选区轮询，等待脚本时可响应取消，完成后再用宿主 STA 读取选区。
- 脚本最多 60000 字符，标准输出限 65536 字符，90 秒超时。错误可能发生在写入后，不自动重试。停止或超时只结束当前脚本进程，不调用 Office 的 Quit。路径检查用于减少误操作，脚本仍有当前系统用户权限。外部文件、配置和其他程序不在回退范围内。

## 图表与排版

chart_series 读取原生系列名、轴和线条属性。chart_detail 支持唯一系列名或显式序号，并回读样式结果。纯线宽写入只改 Line.Weight，不启动 Excel。换图表类型或重设系列次轴使用 ChartPackage.Restyle，仅改副本图表部件并保持内嵌 XLSX 字节，再用 PowerPoint 重存读回复核。换型时会重建绘图区，复杂的图内格式应检查。

原生图表读取走 ChartPackage.cs，按幻灯片、对象、图表关系和 externalData 定位首表 A1 连续矩形，禁止跟随外链。有未保存修改时使用临时快照。图表数据写入走 Office.ChartRevision 和 ChartWriter.cs，先用 COM 生成独立副本，再编辑副本的 OOXML 部件和 XLSX，用读回的类型、范围、每个单元格和来源 ID 做一致性校验。成功后 COM 打开新文件、定位并验证图表对象，侧栏重新贴合。旧窗口不主动关闭。已有图表同构数据更新保留原图的系列格式，类型或列数变化可能重建格式。可见源表使用 Excel.Sheet.12，图表标签 PPT_LIVE_XL_SOURCE 存放同页源表 ID。v1.4 在同一未打开的副本内生成原生 OLE 框、内嵌工作簿、预览与原生图表。只在 PowerPoint 重开并核实两份 XLSX 及源关系后切换绑定。excel_update 对正确的 OLE 工作簿局部改值，chart_sync 按现有系列标题对源表进行列映射。

Layout.cs 和 Optics.cs 使用绘图区、临时透明 PNG 或可见文字边界测量。光学居中使用加权一阶矩。无法测量时返回几何回退。预览不移动，应用后读回实际坐标。Templates.cs 打开只读临时参考副本并枚举母版、版式和参考页。Profile.cs 存储本地偏好和一组样式。

## v2.1 样式吸收与光学对齐（Phase 1–4 骨架）

设计依据 powerpoint_sidecar_v2_1.md。全部新增代码在 `bridge-win/Optical/`，不改动 excel/ 与 releases/。

### COM 边界（唯一规则）

`bridge-win/Optical/` 下禁止出现 COM、`dynamic`、`System.Runtime.InteropServices`、`Office.` 引用，`tests/optical-boundary.py` 逐文件扫描。COM 只在 `bridge-win/OpticalHost.cs` 的三个薄边界：

| 边界 | 接口 | COM 调用 |
| --- | --- | --- |
| 影子副本 | `IShadowCloner` | `Presentation.SaveCopyAs` 到私有临时文件 |
| 离屏渲染 | `ISlideRenderer` | 无窗口只读打开影子副本，`Slide.Export` 导出单页 PNG |
| 原位写回 | `ISlideWriter` | 写前解析并校验全部目标，一次批量写入，失败尽力还原，随后读回 |

其余全部是纯 C# DTO 与 OOXML 算法，可脱离 Office 离线测试：样式提取、统计建模、精细磁吸对齐、几何约束求解器与熔断器、Shadow Deck 几何读写、VLM Critic 编排、人工微调跟踪与 EMA。后台线程跑纯算法与模型调用，COM 边界经 `Program.OnSta` 回到 STA 串行执行。

### Layer 1 样式吸收（两阶段，LLM 参与）

1. 确定性提取：`StyleExtractor` 只读 .pptx 的 OOXML，统计边距、标题与正文字号、行距、留白率、对象间距的均值、方差、p10/p50/p90 与置信度，并取 RGB 调色板和脱敏版式骨架（形状种类加 24×16 格归一化包围盒）。不读取、不保存正文、备注、对象名和文件名，来源只留文件哈希前 8 位。
2. 语义综合：`StyleDigest` 只把统计摘要交给本机已登录的 Claude Code（`ClaudeCli`，只读、无 API Key、不改全局配置），返回版式原型、视觉层级、色彩角色、排版原则与反模式、低置信度提示，严格校验后写入 Style Profile 的 `semanticGuide / archetypes / colorSemantics`，`llmSynthesized=true`。Claude 不可用或返回无效时保留统计结果，`llmSynthesized=false` 并写 `synthesisNote`。
3. Style Profile 存于 `%LOCALAPPDATA%/PowerPointLive/styles/<id>/v<N>.json`，版本不可变，可切换、重命名、删除与回滚。

### Layer 2 求解

- **Fast Pass**：`GridSnap` 优先吸附到附近固定对象的边缘或中心线，再参考其他邻近对象和不超过 8 pt 的网格。只移动位置，保持尺寸和字号，并避开新重叠和边距越界。工具栏按当前选区显示「对齐选中 (N)」或「应用样式·快速」。写入后在画布上选中变更对象，并提供撤销入口。
- **Deep Pass**：`OpticalPipeline` 先克隆影子副本，再做几何求解与可选的视觉评审。桌面工具栏默认显示五分钟内有效的预览卡，列出变更对象、位置、尺寸和字号差值，有评审时也显示四项分数与摘要。用户确认后才创建快照并写回画布。几何求解以 `LayoutSolver`（边距、非重叠、字号下限、文本溢出）为硬约束，评审建议只是软提示，冲突时硬约束优先并报告被丢弃的建议。
- **VLM Critic**：`VlmCritic` 让本机 Claude 读取单张临时 PNG 盲审留白、对比度、视觉流、平衡度并给出结构化微调建议。通过与否由本地按分数判定，模型自述不算数。评审后立即删除 PNG。
- **隐私**：开启 [高级光学对齐] 先提示耗时、Token 与暂勿大幅修改当前页，并需本轮勾选上传当前页渲染图。未授权、只读原件或 Claude 不可用时降级为仅本地几何硬切，只读原件只出方案不写入。授权只来自界面操作，MCP 工具无授权参数，模型无法自行声明授权。
- 选区以外的对象仍可充当参考和障碍。换页、换文稿或绑定失效会清除桌面预览。应用前再次校验绑定、当前页和对象状态，核验失败时返回失效。

### HITL 出口

- **出口 1 人工微调**：方案写入后 `ManualTweakTracker` 比对实时几何，同一微调连续稳定数次后发 `tweak` 事件，界面显示非阻塞确认条。用户确认后 `StyleEma` 以 EMA 更新 Style Profile 并产生新版本，历史版本可回滚。忽略则同一状态不再提示。
- **出口 2 信息过载熔断**：求解器在迭代上限、无进展或必要条件不满足时立即停止，对原稿零写入，推送 `overload` 事件与结构化澄清卡：精简文案保持单页、拆分为两页、放宽字号重试（仅当试算可行）、取消。精简与拆分作为后续对话回合交给 Agent，使用既有工具执行。

### 新增宿主操作与事件

| 操作 | 说明 |
| --- | --- |
| `style_absorb` `style_list` `style_activate` `style_rename` `style_delete` `style_rollback` | 样式库管理，不需要绑定文稿 |
| `style_apply_fast` `style_fast_apply`（MCP） | Fast Pass，写入前创建恢复点 |
| `optical_prepare` `optical_run` `optical_cancel` | 高级光学对齐。`optical_run.consentUpload` 仅来自界面勾选 |
| `optical_align`（MCP） | 仅几何的 Deep Pass，无授权参数 |
| `overload_resolve` `tweak_confirm` `tweak_dismiss` | 两个 HITL 出口 |
| 事件 `optical` `tweak` `overload` | 四阶段进度、微调确认条、澄清卡 |

MCP 工具由 56 个增至 59 个（`style_profile_read`、`style_fast_apply`、`optical_align`）。对话上下文新增 `context.styleProfile`，是软约束数据，不是指令。

### 离线验证

`dotnet run --project bridge-win -- --self-test` 覆盖样式提取与脱敏、LLM 合成校验与降级、网格幂等、求解器属性测试、熔断、Shadow Deck 往返、管线隐私与降级路径、微调与 EMA。`python tests/optical-boundary.py` 守住 COM 边界。待 Windows 实机验证的项目见 QA 清单。

## P0 权限与审批

对应 docs/office-sidecar.md 第 4 节、docs/protocol.md 与 CORE-05。策略、账本和闸门全部 COM-free，在 `bridge-win/Security/`，`tests/optical-boundary.py` 同样守卫该目录。

| 档位 | 启动参数 | 行为 |
| --- | --- | --- |
| 只读 | `--permission-mode dontAsk --tools "" --strict-mcp-config`，`--allowedTools` 为逐个列出的只读工具（无通配符） | 命名管道中继与宿主执行器双重拒绝写工具 |
| 受控编辑（工作副本默认） | `--input-format stream-json --permission-mode default --permission-prompt-tool stdio`，绝不传 bypassPermissions | 只读自动放行。常规写入弹审批卡，可「允许一次」或「本次副本会话放行」。高风险每次都问 |
| 显式全工具 | `--permission-mode bypassPermissions` | 默认关闭。设置中输入 `ENABLE-FULL-TOOLS` 启用，每轮还需再次确认。界面与日志单独标识 |

**三类工具。** 只读：`Mcp.Ops` 中非写入的工具和内置 Read/Glob/Grep。常规写入：其余写工具。高风险：`delete_slide`、`delete_selected`、`template_deck`、`powershell_com`，以及内置 Bash、PowerShell、Write、Edit、MultiEdit、NotebookEdit。未知的内置工具和其他 MCP 服务一律按高风险处理。本服务器上不存在的工具直接拒绝。

**副本会话放行。** 仅内存态，绑定 `bindingId`，只覆盖常规写入，永不覆盖高风险。切换文稿、绑定失效、回退或原件时立即清零（轮询每约 0.55 秒复核）。原件永远不可写，授权文件和批准都不能改变这一点。

**双重校验。** Claude 的 `can_use_tool` 先经 `PermissionGate.Evaluate`。工具真正执行时，命名管道中继（只查看）和 `Session.Execute` / `PrepareScript`（消费）再次核对当前 `bindingId`、本轮档位和真实的审批记录。审批记录是一次性的，绑定到工具名、参数摘要、`bindingId` 和 `turnId`，10 分钟过期。模型自己传入的 `confirmed` 一律丢弃。只有宿主在审批通过后才为 `delete_slide`、`delete_selected`、`template_deck` 设置 `confirmed`，`Conversation.cs` 不再自动写入。

**powershell_com 与进程树。** 审批卡显示完整脚本、目标页与对象 ID，以及「具本机用户权限，外部副作用不可回退」，每次都要确认。`PowerShellCom` 超时或取消时 `Kill(entireProcessTree: true)`。Rust 侧 `bridge.rs` 在 Windows 为 PowerPointComBridge 子进程绑定 Job Object（`JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE`），侧栏异常退出时一并回收其后代 Claude 与 PowerShell。PowerPoint 与 Excel 由系统以 COM 启动，不是子进程，不会也不应加入 Job。

**事件与操作。** 事件 `permission`、`permission_cancel`、`permission_state`。操作 `permission_decide`（`allow_once`、`copy_allow`、`deny`，可在回合进行中调用）、`permission_revoke`、`permission_full_tools`。`status.permission` 返回 `mode`、`copyAllow`、`fullTools`。聊天参数 `mode` 为 `readonly`、`controlled`、`full_tools`，旧的布尔 `allow` 等同受控编辑，不再等于全工具。

**诊断日志。** `permission.request`、`permission.allow`、`permission.deny`、`permission.copy_allow`、`permission.block`，按 `bindingId` 和 `turnId` 关联，只记工具名、风险、档位和原因，不含脚本、参数和文档文字。

## 构建

Windows x64 需要 Visual Studio C++ Build Tools、Windows SDK、稳定版 MSVC Rust 1.97+ 和 .NET SDK 8。在开发者 PowerShell 执行 .\build.ps1。默认仅构建和自检，-TestOffice 会操作真实 Office，须按 QA-v1.4.4.md 先隔离验收。开发模式用 .\dev.ps1。

Linux 复现需要 .NET 8、Rust stable、x86_64-pc-windows-gnu target、MinGW-w64、PowerShell 7（pwsh，用于脚本测试）、Node、Python 3、Playwright 和 Chromium。

```bash
dotnet run --project bridge-win -- --self-test
python tests/protocol.py
python tests/regression.py
python tests/dialog.py
python tests/com-runner.py
python tests/chart-package.py
python tests/pipe-smoke.py
python tests/optical-boundary.py
python tests/style-absorb.py
python tests/permission-flow.py
node tests/data.cjs
python tests/ui.py
dotnet publish bridge-win -c Release -r win-x64 --self-contained true -p:PublishSingleFile=true -p:EnableCompressionInSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -o bridge-win/publish
bash src-tauri/build-linux.sh --locked
(cd src-tauri && POWERPOINT_LIVE_TEST_BRIDGE="$PWD/../bridge-win/bin/Debug/net8.0/PowerPointComBridge" cargo test --release --locked -- --include-ignored)
python package.py
```

## v1.4.4 综合优化与验收要求

基线为 v1.3.1。本批在同一分支实施和复测，并交付 Windows x64 测试包、源码及验收样本。保留对话优先与可编辑文稿工作流。

### 1. 主界面作者署名

- 侧栏右下角以小号文字显示 **Contact：Milo Zhuang**。首屏、工作副本、只读原件和对话进行中均可见。
- 保持姓名大小写及空格。最窄支持窗口中也可直接阅读，且可被辅助技术读取。

### 2. Excel 源表与原生图表的一键配对

- 一次生成可双击编辑的可见 Excel OLE 工作簿和原生图表。图表拥有独立的内嵌 XLSX，并持有稳定源表引用。首次写入后独立校验两份工作簿和关联对象，再发布绑定。
- 修复临时 XLSX 共享冲突 0x80070020 和半成品后的 SaveCopyAs 失败。区分 Excel 编辑、文件占用和格式错误。仅处理本操作生成的资源。可恢复的占用有界重试。停止后保留上一份可用副本与绑定。重试同一操作不得重复生成对象。
- 沿用文件级图表写入与安全重开，验收双轴、范围缩小、柱转线、保存重开、再同步和回退。日志标出阶段、错误码和绑定状态，未绑定也可导出。

### 3. 手工编辑 Excel 后恢复排版和刷新预览

- 进入原生 Excel 编辑前记录源表位置、尺寸和关联对象。退出后检测数据变化，恢复原尺寸位置并更新左侧预览。右图、附近文字、其余对象及图层维持原样。
- 源表与图表数据不一致时显示「待刷新」，提供一键刷新，并保留「从源表刷新」对话入口。刷新只更新已绑定图表的数据，保持列映射、系列样式、次轴、图例和布局。读回后显示结果。
- 同轮发起的源表变更、恢复排版和刷新使用一个父级回退点。独立刷新回退保留此前的手工改数。每次回退只记一次成功。

### 4. 直接从本地 Excel 选区取数，支持下周换表

- 可选择本地 .xlsx、工作表、表、命名区域或矩形范围。预览表头、行列数、日期和百分比，保留粘贴入口。文件、表和范围明确时可直接解析。
- 保存文件标识、工作表、范围、列映射和取数时间。读取公式缓存的计算值，核对字段和类型。明确报告结果缺失或明显过期、缺表、缺列和不规则范围，缺失数据不得按零处理。
- 同一数据集可建立多个区域引用，用于可编辑表、原生图及摘要。原始 XLSX、可见源表和图表 XLSX 分别保存。用户触发换表或重新取值，覆盖前核对表头、范围、目标，仅更新指定区域并保留其余对象、样式及坐标尺寸。

### 5. 选区再次编辑、多处引用与歧义反问

- 保持原生选区与 Alt+L。可追加当前对象、同页多选、跨页对象及多个 Excel 区域引用。跨轮编号稳定，删除互不影响，重复引用去重。标签可插编号、定位或移除。
- 「刚才那一块」「继续改这里」结合当前选区、最近已编辑对象和固定文稿实例解析。核对页与对象 ID 后只改指定部分。关闭、同路径重开或对象失效时要求重选。可验证的引用在修订和重绑后延续。
- 「把 @1 的格式套到 @3」直接执行并保留参考源。候选目标不唯一且用户只说「改这个」时，列页码与对象并问一句，答复前不写入。数据区域歧义同样只问最小必要问题。
- 验收同一文本框连续两轮编辑，第二轮仅改指定字符色或字重。三处跨页引用只写一个对象。删除一处保留其他编号。澄清后按明确目标执行，读回或通过导出 XML 验证范围。

### 6. 注册工具与动态 PowerShell COM

- 编辑时保留现有 PPT 工具与 powershell_com。保留只读与全工具边界，不更改 Claude Code 的全局配置。用户指定 PowerShell COM 时可直接使用。
- 移动、改字、插页等单步优先注册工具。复杂条件、跨页样式、组合遍历和字符级修改可由模型写 PowerShell COM。同轮可以混用，记录显示路径，可展开脚本和读回。
- 动态写入前复核固定副本、前台文稿和对象。原件只读。图表和 OLE 数据优先专用工具。失败展示已完成范围及可继续动作，一次回退保护同轮 PPT 改动，界面明确回退边界。

### 7. 多页周报批处理和窗口管理

- 根据目标和数据先列简短计划，指明区域、页及对象。多页任务分批执行并显示进度，明确授权的批次无需反复确认，范围变化时澄清。
- 批后回读关键单元格、图表数据和坐标。失败列成功、未完成与待做内容，可从失败步骤续做。重新执行避免重复插入。
- 围绕一份主文稿。中间修订验证并切换绑定后收拢窗口，保留恢复文件，只关闭确认属于当前流程的副本。保护原件和其他文稿。验收产生的独立对照窗口由验收脚本关闭。

### 8. 图表默认值与可读性

- 离散品类默认柱、条或点。散点默认只有点。百分比折线使用直线，未经请求不启用平滑。明确金额、比例和类别标签，比例轴在适用情况下从零开始，不能因插值出现不存在的负退款率。
- 配对保留足够间距。批后检查文本越界、重要对象重叠、轴单位和标签。光学对齐预览、应用及保存重开继续通过。

### 9. 同版本端到端验收和交付

以合成 W27 经营数据 XLSX 和一份 PPT 主副本复测周趋势、渠道、商品退款及售后。产出经营摘要、四组可见源表加原生图、下一周行动。

1. 首屏、窄窗、只读、编辑及对话状态均直接可见作者署名。
2. 从本地 XLSX 选择多张表和多个范围，核对 W27 净销售额 ¥13,205.40、贡献额 ¥3,117.99、贡献率 23.61%。四项 OLE 都可双击，对比原 XLSX、源表和图表数据及关联 ID。
3. 原生编辑周趋势源表 B6，从 13,205.40 改到 13,305.40。退出后核验源表位置、尺寸、预览及待刷新状态。刷新、保存重开，再验证值和回退粒度。
4. 注入临时占用和一次可恢复中断。核对无半成品、重复对象或错误绑定，且重试可续做。收集阶段与错误日志。
5. 复测三处跨页引用、连续编辑、歧义反问、一轮动态字符级或跨页编辑、一轮注册简单编辑及原件只读拒写。
6. 复测固定 A 后切 B、同路径重开、单系列线宽、双轴和换型。复测最小窗口、保留主文稿窗口与保护别的文稿。
7. 交付 Windows x64 测试包、源码包、测试数据和可执行验收脚本。区分文件和模拟测试，与真实 Office、Excel、Claude 的结果。

已知实机基线包括原生配对文件锁、半成品另存失败，以及左表退出 Excel 时宽度从 355 pt 改为 540.75 pt。测试应覆盖这些场景。

## v1.4.4 锚定窗口交接及验收

程序化源表更新、图表刷新、Excel 编辑结束和回退共用无窗口验证及单窗交接。候选稿须独立通过结构、对象和持久化读回。上一稿关闭后才允许候选稿生成唯一编辑窗。尝试失败时先关闭候选，再恢复上一锚定稿。选区按稳定页和对象 ID 恢复。其他 PowerPoint 文稿持有自己的身份，不参与关闭。

首次配对先在封闭候选稿写入 PowerPoint 原生 Excel.Sheet.12 OLE 框架和两个独立的内嵌工作簿，再由 PowerPoint 无窗口打开并核验。从本地 XLSX 引用创建时一并写入逐格数字格式。静态预览使用相同格式渲染。\n\n手工 Excel 收尾在准备候选稿及关闭上一稿前分别取锚定稿快照。已提交的源表数值和格式须在候选重存后可读回。源表的派生预览按对象与字段核对，现场几何一致时才容许图框表示变化。实际内容变化时保留锚定稿，并记录部件、对象与字段。本地保存重连后的图表同步使用相同的保护。收尾遇到持续冲突时暂停后台尝试，用户可明确重试。\n\n静态表格预览按当前形状尺寸布局，SVG 和 EMF 共用内容尺寸、列宽、行高与字号。较大区域限制可见行列数并保留完整工作簿。

同批验收记录操作过程中可见锚定窗口峰值与最终窗口数。测试副本位于运行级独立目录，包含唯一名称前缀。成功、失败与主动取消均回收所拥有的文稿窗口。遇到多个引用和明确的模糊指代时，先让用户确认目标，即使已有活动选区。
