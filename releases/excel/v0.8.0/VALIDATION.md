# Excel CC Sidecar 架构升级验证（开发中，未发布）

## PR 前 Windows 实机复测

Excel CC Sidecar 0.7.4，Windows 11 与 Office 16，使用合成工作簿。D 为桌面证据，D + L 为真实模型参与的桌面证据，模型仅用 **DeepSeek 4 Flash**。下表按实测提交保留复测结果。

| 实测提交 | 场景 | 结果 | 实际观察 | 证据 |
| --- | --- | --- | --- | --- |
| `2e29057`、`cd4ddf5` | Phase 1B 窗口贴合与提示 | 通过 | 从 Notepad 切回 Excel 后，侧栏恢复正确的窗口层叠顺序。CLI 未登录显示中文恢复引导，英文页脚显示 `Contact: Milo Zhuang`。 | D |
| `cd4ddf5` | Phase 1B P1B-03 初次图表核对 | 失败 | 改用正确图名后，先前的错图名失败仍留在复核结论中。 | D + L |
| `70f2979` | Phase 1B P1B-03 修复复测 | 通过 | 在相同工作表和范围内用正确图名复核后，已纠正的失败项消解。仍未找到图表时保留失败并显示中文错误。 | D + L |
| `2e29057`、`cd4ddf5` | Phase 2 选区与引用 | 通过 | 底部选区胶囊显示当前范围，发送被接受后清空本轮引用。 | D |
| `cd4ddf5` | Phase 3 上手引导 | 通过 | 三步引导和场景卡通过桌面复核。 | D |
| `cd4ddf5` | Windows 冒烟脚本 | 通过 | `excel-smoke.ps1`、`anchor-rot-smoke.ps1`、`anchor-smoke.ps1`、`hidden-smoke.ps1`、`advanced-smoke.ps1` 均通过。 | D |
| `cd4ddf5` | `excel-smoke.ps1 -IncludeVba` | 阻塞 | Office 信任中心默认策略阻止访问 VBA 项目，保留原策略，未改注册表。 | D |

上述实机复测的 Office 崩溃数为 0。下方保留前序批次的结果和独立验收条件。

## Windows 第 5 轮与收口复测

实机基线为 `review-project-architecture` 分支的 `d8aa493`，应用版本 0.7.4。测试在 Windows 11 与 Office 16 上使用合成工作簿。Excel 五项实机脚本均未调用模型。同批 PowerPoint 视觉评审限于 **DeepSeek 4 Flash**，其 L 证据见 PowerPoint 验收记录。证据标记为 M（模拟）、F（文件）、D（桌面）、L（真实模型）。

| 场景 | 结果 | 观察与差异 | 证据 |
| --- | --- | --- | --- |
| 零 COM Sink 实机回归 | 通过 | `scripts/excel-smoke.ps1`、`scripts/anchor-rot-smoke.ps1`、`scripts/anchor-smoke.ps1`、`scripts/hidden-smoke.ps1`、`scripts/advanced-smoke.ps1` 全部退出 0，stderr 为空，新增 `EXCEL.EXE` 崩溃为 0。 | D |
| ROT 撤销与退出 | 通过，原有非致命警告 | `anchor-rot-smoke.ps1` 两次均通过全部断言，桥接退出 0。清理阶段两次收到 stdout EOF 等待警告，管道仍被派生的 Excel 持有。 | D |
| 收口改动 | 通过 | 导入改用 ShellExecute 启动已解析的 Excel 程序。ROT 冒烟核对撤销回执和进程退出码后释放句柄。模拟子进程持有 stdout 时仍能核对退出，错误绑定、非零退出码和失败撤销均被拒绝。 | M |
| 收口离线矩阵 | 通过 | 根测试 11 项、BridgeChecks、49 工具 MCP、Named Pipe 冒烟、前端 55 项、生产构建和浏览器交互通过。Excel Core COM 守卫及自测通过。Rust Windows GNU 目标含测试代码的交叉检查通过，交叉检查禁用了打包用的可执行文件注入。全部 17 个 PowerShell 脚本通过语法检查。 | M、F |
| 收口版本实机复跑 | 未执行 | 待复跑 `scripts/anchor-rot-smoke.ps1`，核对两个 ROT 所有者正常撤销、退出 0 且没有 stdout EOF 等待警告。 | D 待补 |

`-IncludeVba`、Linux 专用环境、部分故障注入子项及完整 Windows 原生构建和打包均未纳入本轮实机结论。

## 前序离线验收

2027 年 1 月 1 日　·　在 macOS 上用 .NET 8、Node 24 与 Rust 1.101 做离线验证，未接触桌面 Excel、Claude Code 或 Windows

**范围。** 解耦核心层中的业务样例、清除 PTY 与 xterm 残留、划分并守卫 COM-free 边界、新增单长驻 STA Host 与仅限当前用户的命名管道。全部 49 个 MCP 工具的名称与参数校验不变，旧的 `--mcp` 路径保留。不涉及 `powerpoint/` 与 `releases/`。

## 实测结果

| 项目 | 命令 | 结果 |
| --- | --- | --- |
| 根目录测试 | `python3 -B -m unittest discover -s tests -v` | 11 项通过。根目录 AGENTS.md 中两条指向已移动文件的链接同步更新 |
| 桥接检查 | `bridge-win/checks` 下 `dotnet run -c Release`（`TMPDIR` 指向短路径临时目录） | 895 项通过：既有 854 项加新增 41 项 Host 检查。移动文件前后既有数量均为 854 |
| 主程序构建 | `dotnet build bridge-win/ExcelComBridge.csproj -c Release` | 0 警告，0 错误 |
| 旧 MCP 路径 | `node bridge-win/smoke.mjs <dll>` | 通过，49 个工具、通知、校验、无 Excel 时的隔离响应与 ping |
| Named Pipe 进程级冒烟 | `node scripts/host-pipe-smoke.mjs <dll>` | 通过：正常派发、过期 bindingId 被拒绝且不派发、`invalidate` 与 `bind` 撤销并重绑、Host stdin 关闭后退出并回收、孤立中继以 `closing` 报告并退出、非法管道名被拒绝 |
| COM 边界 | `python3 scripts/com-boundary.py` 与 `--self-test` | Core 31 个文件 2885 行无 COM 引用，16 条规则，无反向依赖。自测覆盖 31 个片段、310 种注释或字符串包装（应忽略）、31 处对真实 Core 代码的变异，全部被抓住 |
| 前端 | `npm test`、`npm run build`、`npm run test:ui` | 55 项通过（原 56，删除的 1 项是已移除 ConPTY 输入类的测试）。构建通过，产物中无 xterm。模拟 IPC 的界面测试通过 |
| Rust 交叉检查 | 合并后的整个 excel 目录，`cargo check --locked --tests --target x86_64-pc-windows-gnu` | 通过，无警告，`rustfmt --check` 干净。`Cargo.lock` 只删除了 PTY 相关包，没有版本升级 |
| Rust 原生测试 | 以路径引入 `chat.rs`、`turn_permission.rs`、`policy.rs`、`execution_log.rs` 的临时 crate | 51 项通过（基线 32 项，新增 19 项），2 项忽略（需要 Claude Code 与 Node）。macOS 上无法直接 `cargo test` 整个 crate，因为依赖 Windows 专有类型 |
| Rust 管道托管逻辑 | 同一临时 crate 引入 `pipe.rs` 及真实 `Host` 源码，`sh` 脚本代替桥接 | 12 项通过：就绪行解析、参数构造、超时、过早退出（旧桥接不支持 `--host`）、stdin 关闭后正常退出、忽略 stdin 的主机在宽限后被终止 |

## 行为变化与取舍

- **通用范围预检适用于全部写入工具。** 此前只有 `set_dashboard_filters` 的六个样例单元格受 Rust 预检约束，现在任何写入工具的目标单元格或范围都须被 `plan_task.write_targets` 覆盖。C# 侧的校验仍是最终依据。为避免与 C# 规则死锁，新建工作表上的目标不被要求列入，复制的源范围不计为写入目标。
- **提示词拆层。** 默认发送给模型的内容语义不变，顺序改为通用规则在前、随包看板场景在后。核心常量中不再含 `CBT_Live_Raw`、`build_live_dashboard` 与样例坐标。
- **Core 仍有一处耦合。** 四个 Core 文件使用 `Program.Json`，扫描器明确允许这一处。把序列化选项移入 Core 需要改 `Program.cs`，留待后续。
- **回退会话仍使用 `--mcp`。** `recovery.rs` 未改，回退产生的候选会话走旧路径，这是安全回退，不影响功能。
- **Host 等待。** 启动主机最多等 5 秒（正常远低于 1 秒），超时回退到 `--mcp`。结束会话时主机最多多等 1.5 秒。

## 待 Windows 桌面 Excel 实机验证

| 编号 | 项目 | 通过条件 |
| --- | --- | --- |
| H-01 | 真实 Windows 命名管道：`CurrentUserOnly` 的访问控制，管理员与普通用户权限不一致时的表现 | 同一用户的中继可连接，其他用户被拒绝 |
| H-02 | 主机 STA 上的真实 COM：`plan_task` 之后的读写、`get_active_context` 的 bindingId 与 ROT 锚点 | 与旧 `--mcp` 路径结果一致，无跨进程 COM 封送错误 |
| H-03 | 工作簿关闭、另存、更换后主机拒绝旧 bindingId，并提示重新选择 | 旧会话写入零副作用 |
| H-04 | Job Object 回收：结束侧栏后 Host、中继与 Claude 进程被回收，用户的 Excel 进程与工作簿不受影响 | 无遗留进程，Excel 保持打开 |
| H-05 | 回退与快照在 Host 路径下仍正常，连续回退后新锚点属于恢复副本 | 沿用 v0.7.2 的桌面回退步骤，结果一致 |
| H-06 | Host 启动失败或旧版桥接（无 `--host`）时回退到 `--mcp`，对话不受影响 | 日志出现 `host.fallback`，对话正常 |
| H-07 | 通用范围预检在真实会话中的表现：批量写入、图表、切片器与新建工作表流程无误拦 | 不出现无法通过的 needs_scope 循环 |
| H-08 | `npm run tauri build` 与便携包：不再包含 `pty-LICENSE.txt`，安装包能启动 | 构建通过，包内无 PTY 残留 |
| H-09 | Windows 上 `cargo test`，含新增的四个 `.cmd` 替身主机测试与 Job Object 测试 | 全部通过 |

---

# Excel CC Sidecar v0.7.4 界面检查

2026 年 12 月 31 日　·　Windows x64 免安装预发布版

1. 运行 `Excel CC Sidecar v0.7.4.exe`，确认标题只显示应用名。检查欢迎页、工作簿对话及设置页的右下角，切换界面语言后联系信息应保持不变。
2. 将窗口收窄至 280 像素，核对联系人和版本号完整可见，权限、发送和日志按钮仍可使用。
3. 核对仓库及安装包内的说明文件只介绍产品和使用方法，未附个人信息。

界面自动化使用模拟 IPC。桌面 Excel、Claude Code 及连续回退的实机验证范围沿用下方记录。

---

# Excel CC Sidecar v0.7.3 界面与署名验证

2026 年 12 月 31 日　·　Windows x64 免安装预发布版

本版从 Excel Live Sidecar 更名为 Excel CC Sidecar，保留原应用标识、偏好目录、语言设置键、MCP 服务名和工作簿绑定协议。下方历史版本记录保留原名。

- 构建与前端测试通过，`npm test` 共 56 项。模拟 IPC 的 Chromium 界面测试通过，覆盖欢迎页、已固定工作簿、选区、设置、回退和中英文切换。
- 界面测试核验网页与 Tauri 窗口标题均为 **Excel CC Sidecar**。欢迎页、Chat 和宽屏布局右下角常驻署名。最窄 280 像素时左侧缩为版本号，署名仍完整可见。
- 本地 .NET 8 桥接检查通过 854 项，MCP 协议测试识别 49 个工具。Windows MSVC 目标的 Rust 测试代码通过编译检查。

## Windows 桌面复核步骤

1. 完整解压便携包到新目录，运行 `Excel CC Sidecar v0.7.3.exe`。确认标题只含应用名，右下角显示当时的署名。
2. 导入样本并继续对话，滚动消息、切换中英文、打开设置和调整窗口宽度。确认名字没有被截断，仍可使用权限、发送和导出日志按钮。
3. 升级时核对原有偏好及语言设置。按下方 v0.7.2 的桌面步骤复核连续回退。界面模拟与桥接协议检查无法验证真实 Excel 和 Claude Code 的多窗口联动。

---

# Excel Live Sidecar v0.7.2 回退验证

**修复目标**　写入回退成功后，新锚点必须属于本轮快照生成的恢复副本。原件保持打开，之前的对话仍可继续。仅回退对话时工作簿身份不变。

## 本次自动化验证

- 前端构建通过，`npm test` 通过 56 项。Chromium 中用模拟 IPC 执行 `npm run test:ui`，覆盖旧窗口事件迟到、连续回退和恢复后发送。
- Windows MSVC 目标通过 `cargo check --tests --locked --target x86_64-pc-windows-msvc`。在 Linux 直接引用 binding、import、rewind、execution_log 模块运行的 28 项 Rust 测试通过，未在 Windows 执行完整 Rust 套件。
- .NET 8 的 BridgeChecks 通过 854 项检查。MCP 协议测试通过，确认注册 49 个工具，未使用真实 Excel。
- Windows x64 主程序经 GNU 目标交叉编译，启用 Tauri 内嵌前端。便携包同时包含 WebView2Loader.dll 及独立的 .NET 8 win-x64 桥接程序。

## 桌面验收步骤（待 Windows Excel 实测）

1. 导入样本副本 A，打开另一份同名工作簿 B。展开顶部固定信息记录 A 的路径和绑定 ID。启用 A 的会话放行。
2. 发送「把 Raw 第一行表头填充改为蓝色」。完成后再单独发送「把刚才的蓝色改为橙色」。在第二轮结束后切到 B，点「回退上轮 → 回退并固定副本」。
3. 确认恢复副本 C 在独立窗口中打开，表头为蓝色。A 仍为橙色，B 没有变化。C 的路径与回执一致，绑定 ID 和工作簿 ID 已更新，旧引用与临时许可清空。第一轮对话仍在，第二轮问题回到草稿。
4. 等选区监听就绪。只在 C 中选中表头，添加引用并只读询问颜色。回退只读问题，核实路径和绑定 ID 均未变。再次回退第一轮写入，确认得到新的恢复副本 D，表头回到原样。关闭 A、C 后继续在 D 提问。
5. 用一份新样本分别验证取消回退、打开恢复副本时关闭该副本、Claude 初始化失败、手动切换到 B。取消或失败时不得消耗原轮次或向错误文件发送操作。主动换文件应新开会话。
6. 导出脱敏日志，按轮次检查恢复绑定和随后一次发送的 ID。写入回退成功应看到 `rewind.rebound`，失败应有 `rewind.failed`。只读回退不生成新工作簿。

自动化覆盖了恢复副本身份、跨轮历史、延迟事件、连接中断、重复发送和界面状态。模拟通信和文件验证不能替代以上桌面验收。

---

# Excel Live Sidecar v0.7.1 测试记录

2026 年 12 月 31 日　·　Windows x64 免安装测试版

本次优先解决 v0.7.0 无法固定工作簿的问题，并增加中英文切换。已完成交叉编译、可移植测试、界面模拟和压缩包校验。**发布阻断项仍需 Windows 桌面 Excel 实测。** 现有结果不能证明实际绑定、看板、审批次数或回退已经通过。

## 先验证固定，再测看板

1. 确认来源可信、组织允许运行未签名应用。右键 ZIP，打开「属性」，如有「解除锁定 / Unblock」则勾选并应用。全部解压到新的本机目录，保留 bin 和 resources。
2. 运行 Excel Live Sidecar v0.7.1.exe。默认中文。核对首页与设置的版本信息。点工具栏或设置里的 EN 可切到英文，点「中文」切回。设置保存在本机 WebView。系统控件、原始外部错误、工作簿内容、对话原文、偏好文本和离线教程保留原语言。
3. 点「＋」导入随包 CBT_Live_Raw.xlsx。应只打开一份新工作副本，顶部显示「已固定」、文件名和「副本」。先选 Raw 的 B2，确认 Chat 的预览随之更新。切换 Excel 窗口，检查固定文件名与预览仍指向这份副本。
4. 若显示「Excel 已打开，但固定失败」，展开卡片查看路径、进程、窗口、阶段和 HRESULT。先关闭 Excel 模态弹窗并退出单元格编辑。点「重试固定已有副本」，不要再次点「＋」。原件对应「重试固定所选原件」。重试不得新建副本或新开 Excel。关闭、另存或重开同路径文件后，必须拒绝接管替代实例。
5. 打开一份已保存的样本，用「连接」选择指定路径、进程和窗口。应显示「原件」。本入口会直接编辑所选文件，不提供副本放行。用另一个同名工作簿测试前台切换，确认不读写另一份。
6. 在练习副本的 Raw 表手动隐藏第 5、9 行及 C 列。重新诊断应有 2 行、1 列，三个地址都能看到。重复一次，再取消隐藏复查 0 行、0 列。失败范围应显示未知，不能计入 0。
7. 回到一份干净的工作副本，打开「副本权限」勾选「本次会话放行此副本的 Excel 操作」，点「完成」。选择「高级」，发送 Tutorial.html 首页唯一的综合看板指令。先等完成再动控件。此流程仍需记录实际耗时、弹窗和失败次数。

| W09 复核场景 | 样本基准 | 桌面验收位置 |
| --- | ---: | --- |
| UK、全部品类 | USD 6,594.24 | 联动计算 D10 |
| UK、腕表、支付单量 | 26 单 | 联动计算 H10 和右图第 9 个点 |
| 全站、全部品类 | USD 22,748.31 | 联动计算 D10 |

这些是原始样本和独立公式重算的参照值。未将它们记为桌面看板已通过。另测只固定 B3 后要求恢复站点和品类，需要先询问是否追加 E3。确认前两格应都不改变。

## 证据和修正

v0.7.0 的五次界面尝试都没有进入已固定状态。两份手动连接异常栈均在检查 Raw 之后失败，错误为 IRunningObjectTable.Register 的 0x80070057。导入入口的报错文本相同，未取得单独的导入调用栈。工作簿列表成功区分两份同名副本，文件完整性检查通过。故障发生时尚未发送模型请求。

旧版直接向运行对象表注册 Excel 进程提供的工作簿代理。这与跨进程代理用于表封送时可能返回 E_INVALIDARG 的已知限制相符。现场未对每个参数做隔离实验，尚不能确认唯一原因。参考 [Microsoft KB 148374 存档](https://ftp.zx.net.nz/pub/archive/ftp.microsoft.com/MISC/KB/en-us/148/374.HTM)、[对象注册](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-irunningobjecttable-register)和[绑定上下文参数](https://learn.microsoft.com/en-us/windows/win32/api/objidl/nf-objidl-ibindctx-registerobjectparam)。

v0.7.1 用桥接 STA 本地创建的 IBindCtx 保存 Workbook，运行对象表只注册该上下文。仍使用 ItemMoniker 和标志 1。注册后读回参数，在同一 STA 比较 IUnknown，再通过独立只读桥接进程执行监听器和 MCP 使用的连接检查。核对完成后才发布绑定。校验不通过时不退回前台工作簿。重试仅向持有原工作簿的同一桥接进程发命令，核对身份并重新诊断。退出时先使存活标志失效，随后撤销注册并释放引用。

## 实际运行的测试

| 项目 | 结果和边界 |
| --- | --- |
| 构建及归档 | 两份 EXE 均为 Windows x64 PE。ZIP 7 个成员经过解压、CRC 和逐文件校验。主程序版本信息与桥接托管程序集均包含当时的署名。未签名 |
| C# | 854 项检查通过，其中 73 项覆盖注册、读回、错误、身份不符、撤销和重试。注册接口使用替身，不模拟 Windows 对象封送本身 |
| Rust | 61 项可移植测试通过，包含原进程重试、旧令牌、原件与副本隔离、日志字段筛选。Windows 目标 Clippy 无警告，测试程序交叉编译通过 |
| 前端 | 52 项单元测试通过。Chromium 加载生产构建，模拟 Tauri 通信验证中文默认、切换和重载、草稿、权限、重试、样式、引用和回退界面。设置页另测 300 至 420 像素宽度 |
| v0.7.0 证据回放 | 将 report.jsonl 中实际 findings、visibility、issues、partial 和 failures 输入模拟诊断回包。重复显示 Raw!5:5、Raw!9:9 和 Raw!C:C。追问包含两个隐藏行范围和 C 列。独立诊断计数 2 和 1 来自原实测 |
| Claude Code | 从发布包解出 ExcelComBridge.dll，与构建文件逐字节一致。用本机 CLR 跑协议测试，Claude Code 2.1.358 返回 auto 和连接成功，识别 v0.7.1 的 49 个工具。权限流程使用模拟模型和 Excel 工具响应 |
| 公式 | HyperFormula 3.1.0 独立计算 82 组、13,642 项断言通过。72 个看板公式、131 个计算表公式。约 0.84 秒，不计模型和 Excel |
| 教程 | 22 个页面、16 张模拟界面示例。1366、390、320 像素检查通过，复制指令、打印、示例筛选及内嵌 Raw 下载一致性通过 |

## 日志和 Windows 复测

底部「导出日志」保存 JSONL。重点查看 binding.failed 的 stage 和 hresult，以及 binding.retry、binding.verified、binding.closed。register 代表注册，readback 代表取回，identity 代表对象比对，probe 代表独立进程校验。readback 与 identityMatched 均为 true 且结果为 ready 才应出现已固定。正常撤销检查 revoked 和 cleanupHresult。若出现 binding.cleanup_unconfirmed，请保留该记录。此批日志不包含原始路径与工作簿名，分享完整日志前仍应检查敏感信息。

开发者可在 Windows 解压源码并构建，或把下面的 -Bridge 路径改为便携包 bin 目录内的 ExcelComBridge.exe。第一个脚本仅用临时样本副本，检查导入、直接连接、独立身份读回、两个注册分别撤销和过期 ID 拒绝。第二个脚本使用隔离测试工作簿验证同名和跨窗口读写。运行时无需向 Claude 发送提问。

```powershell
powershell.exe -NoProfile -STA -File .\scripts\anchor-rot-smoke.ps1 -Bridge .\artifacts\ExcelComBridge.exe
powershell.exe -NoProfile -STA -File .\scripts\anchor-smoke.ps1 -Bridge .\artifacts\ExcelComBridge.exe
```

## 文件校验

- Excel-Live-Sidecar-v0.7.1-Windows-x64.zip 共 34,817,396 字节。
- SHA-256 为 `457083c715af796176e119aea53df880a6f1bd992b5bce6253ea1af44c1eeb0a`。
- 原始样本仍为 144 行、12 列、12 周。没有随包分发实测用户日志、原始机器路径或隐藏样例中的用户元数据。
