# 📋 Coding Agent 开发指令书：Excel CC Sidecar (Tauri v2 + Windows COM)

## 0. 架构修订（当前实现，优先于下文历史设计）

下文是最初的设计指令书，其中的 ConPTY、`tauri-plugin-pty` 与 `@xterm/xterm` 方案已经停用并从代码中移除。当前对话通过 Claude Code 的 stream-json stdio 会话运行，审批由宿主经 `--permission-prompt-tool stdio` 处理。

1. **核心与样例解耦。** `turn_permission.rs` 的范围预检不再写死看板样例单元格，而是从写入工具的入参通用提取单元格或范围（A1 键、`range`、`start_cell`、`dest_range` 等，含数组一层），并要求被 `plan_task.write_targets` 覆盖。`chat.rs` 拆为通用核心 `CORE_PROMPT` 与可选场景 `scenario.rs`（随包看板样例和 `excel-dashboard-polish` 技能），由 `prompt(&[Scenario])` 组合，默认仍加载随包场景，`prompt(&[])` 只含通用规则。
2. **COM-free 边界。** `bridge-win/Core/` 只放不依赖 COM 的纯逻辑：范围校验、计划解析与声明目标、批次规约、工具目录与参数校验、绑定令牌、回执脱敏等。COM 相关代码留在 `bridge-win/` 根目录（`ExcelComClient`、`Com`、`WorkbookAnchor` 及其 `*.Com.cs` 部分）。需要 COM 的少量环节通过 `partial` 方法挂接，缺实现是编译错误。`scripts/com-boundary.py` 逐文件扫描 Core，发现 COM 引用或反向依赖即失败，`--self-test` 用变异证明扫描器有效。
3. **单长驻 STA Host 与命名管道。** `ExcelComBridge.exe --host --pipe <name>` 由一个长驻 STA 线程串行执行全部 MCP 调用，通道是仅限当前用户（CurrentUserOnly）的命名管道。`--mcp --pipe <name>` 是不含 COM 的薄中继，每条请求携带 bindingId。主机在请求到达时以及在 STA 上执行前各校验一次，过期或被撤销的 bindingId 不会被派发。主机 stdin 关闭即退出，stdin 还接受 `{"op":"bind"|"invalidate"}`。不带 `--pipe` 的 `--mcp` 路径保持不变。Rust 侧 `bridge_manager.rs` 托管主机并把它纳入既有 Job Object，等待 `host_ready` 成功才让 Claude 的 MCP 配置使用管道，否则回退到 `--mcp`。回退（rewind）产生的会话目前仍使用 `--mcp`。

---

## 1. 项目目标与核心架构

构建一个面向 Windows 平台的原生 **Excel CC Sidecar 桌面应用**，实现以下四大核心体验：

1. **原生侧边栏吸附**：自动追踪系统当前活跃的 `Microsoft Excel` 窗口位置与大小，毫秒级紧贴其右侧边缘（支持一键将 Excel 缩放至屏幕左侧 68%，Sidecar 占据右侧 32%）。
2. **反向选区实时感知**：通过只读探针感知 Excel 选区。用户结束框选或移动光标后，Sidecar 顶部胶囊栏显示当前选区（如 `@Sheet1!B2:D10`），点击或按快捷键即可注入提问。
3. **调用用户本地 Agent**：通过 Tauri 伪终端（ConPTY）在侧边栏内嵌运行用户本机已安装的 `claude`（Claude Code CLI），无缝继承用户本地登录态、环境变量与权限。
4. **所见即所得微异步操作**：内置轻量级 C# COM Bridge，同时充当 **MCP Server** 供 Claude Code 调用，直接读写内存中打开的 Excel 实例（无需关闭文件，支持分步微异步写入公式、值、样式、工作簿解析诊断、从数据重构报表以及 VBA 宏管理）。

---

## 2. 项目目录结构规范

```text
excel-cc-sidecar/
├── SPEC.md                              # 本架构开发规格书
├── AGENT_WORKFLOW_SPEC.md               # 内置注入给 Claude Code 的 Excel 业务与操作规范
├── src/                                 # [前端] React + TypeScript + Tailwind + xterm.js
│   ├── components/
│   │   ├── SelectionCapsule.tsx         # 顶部实时选区感知胶囊 (@Sheet!Range + 行列预览 + 一键引用)
│   │   ├── TerminalPane.tsx             # xterm.js 终端渲染组件，连接本地 claude PTY 流
│   │   └── Toolbar.tsx                  # 窗口吸附开关、自动跟随引用开关、置顶按钮
│   ├── App.tsx                          # 侧边栏主布局
│   └── main.tsx
├── src-tauri/                           # [Tauri 后端] Rust (窗口吸附 + Sidecar 进程管理 + PTY)
│   ├── src/
│   │   ├── main.rs
│   │   ├── lib.rs                       # 注册 Tauri Commands 与 Event 转发
│   │   ├── window_dock.rs               # Win32 API: SetWinEventHook 监听 EXCEL.EXE 窗口移动/缩放并吸附
│   │   └── bridge_manager.rs            # 启动并管理内置的 excel-com-bridge.exe 子进程
│   ├── binaries/                        # 存放编译后的 C# Sidecar 二进制文件
│   │   └── excel-com-bridge-x86_64-pc-windows-msvc.exe
│   ├── resources/
│   │   └── AGENT_WORKFLOW_SPEC.md       # 随包分发的 Agent 行为与 Excel 业务指令集
│   ├── capabilities/
│   │   └── default.json                 # Tauri v2 权限配置 (shell, pty, window)
│   └── tauri.conf.json                  # 配置 bundle.externalBin 与 resources
└── bridge-win/                          # [COM 核心引擎] C# (.NET 8) 独立进程
    ├── ExcelComBridge.csproj            # 配置 PublishSingleFile=true / SelfContained=true
    ├── Program.cs                       # 双模式入口: `--watch` (选区监听模式) & `--mcp` (MCP Stdio Server模式)
    ├── ExcelComClient.cs                # 挂载 Active Excel COM 实例，处理读写/公式/解析/诊断/VBA操作
    ├── SelectionWatcher.cs              # 自适应只读探测选区，通过 stdout 输出 JSON 事件
    └── McpStdioServer.cs                # 实现标准 MCP JSON-RPC 2.0 协议 (stdio)，暴露全部 Excel 实时工具
```

---

## 3. 核心模块通信与技术规范

### 模块 A：`bridge-win` (C# Excel COM 引擎)
为避免两个进程同时抢占 COM 线程，统一由 `excel-com-bridge.exe` 负责与 Excel 交互，支持两种运行参数：

1. **模式一：`excel-com-bridge.exe --watch`（由 Tauri 主进程启动）**
   * 启动专属 STA（Single-Threaded Apartment）线程，循环检测并绑定当前运行的 Excel 实例（兼容多窗口及重连）。
   * 采用零 COM Sink 架构。通过 `Selection` 和 `ActiveChart` 只读探测区域、图表、原生系列和数据点。目标 `XLMAIN` 须可响应且未最小化，鼠标左键已松开，Excel 报告 `Ready`。
   * 前台或状态刚变化时每 225 ms 探测，后台稳定后每 700 ms 探测。连续两次确认图表焦点后才发布，每次探测释放临时 COM 对象。退出时由原 STA 排空，并回执 ROT 撤销结果。
   * 选区变更时向 `stdout` 输出单行 JSON：
     ```json
     {"event":"selection_changed","workbook":"Q3报表.xlsx","sheet":"销售明细","address":"B2:E15","rows":14,"cols":4,"preview":[["大区","销售额"],["华东","12000"]]}
     ```

2. **模式二：`excel-com-bridge.exe --mcp`（由 Claude Code 通过 `--mcp-config` 自动拉起）**
   * 实现标准 **MCP (Model Context Protocol) over stdio**（处理 `initialize`、`tools/list`、`tools/call`）。
   * 必须暴露以下五大类核心工具（支持微异步分步调用）：
     * **基础实时读写与格式化**：
       * `get_active_context`：获取当前激活的工作簿名、工作表名、所有 Sheet 列表及当前鼠标选区数据。
       * `read_range(sheet, range)`：读取指定区域的二维值（`Value2`）与公式（`Formula`）。
       * `write_range(sheet, start_cell, values, is_formula)`：直接向内存中的 Excel 单元格批量写入值或公式（屏幕实时跳动刷新）。
       * `format_range(sheet, range, bg_color_hex, font_bold, number_format)`：实时修改单元格背景色、加粗或数字格式（如千分位 `#,##0.00`）。
     * **工作簿全量解析与梳理**：
       * `inspect_workbook_structure()`：遍历所有 Sheet、已用区域（`UsedRange`）、命名区域（`Names`）、超级表（`ListObjects`）、数据透视表（`PivotTables`）及跨表公式依赖链路。
     * **公式与数据健康诊断**：
       * `diagnose_workbook(sheet?)`：扫描并定位所有错误值单元格（`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`）、循环引用、硬编码覆盖公式的异常单元格、隐藏行列及断链外部引用。
     * **工作表重构与新建（从数据重新生成）**：
       * `manage_sheet(action, sheet_name, target_sheet?)`：支持 `create`（新建）、`duplicate`（安全备份副本）、`rename`（重命名）、`move`（调整顺序）。
       * `create_pivot_or_table(source_sheet, source_range, dest_sheet, dest_cell, table_name)`：将清洗后的明细数据一键转换为结构化 Excel Table 或生成汇总视图。
     * **VBA 宏读取、注入与执行**：
       * `vba_list_modules()`：读取当前工作簿 `VBProject.VBComponents` 中的所有标准模块、类模块与工作表事件代码（需友好捕获“信任对 VBA 工程对象模型的访问”未开启时的权限异常并给出明确提示）。
       * `vba_upsert_module(module_name, code, module_type)`：向工作簿动态写入或更新 VBA 宏代码。
       * `vba_run_macro(macro_name, args?)`：通过 `Application.Run` 实时触发执行指定宏过程。

### 模块 B：`src-tauri` (Rust 窗口吸附与进程编排)
1. **Win32 窗口吸附 (`window_dock.rs`)**：
   * 使用 `windows` crate 查找类名为 `XLMAIN` 的前台/最近激活 Excel 窗口句柄（`HWND`）。
   * 注册 `SetWinEventHook` 监听 `EVENT_OBJECT_LOCATIONCHANGE` 和 `EVENT_SYSTEM_FOREGROUND`。
   * 当 Excel 窗口位置变化时，通过 `GetWindowRect` 计算其右边缘坐标 `(rect.right, rect.top)`，调用 `SetWindowPos` 将 Tauri 窗口紧贴放置于右侧（默认宽度 `420px`，高度与 Excel 一致）。
   * 提供 `snap_layout` Tauri Command：一键将 Excel 窗口调整为屏幕左侧 68%，Sidecar 自动占据右侧 32%。

2. **动态注入 MCP 与工作流规范并拉起本地 Claude Code**：
   * 应用启动时，在系统临时目录生成动态 `mcp.json`（指向 Tauri 解包后的 `excel-com-bridge.exe --mcp` 绝对路径）。
   * 使用 `tauri-plugin-pty` 创建 ConPTY 会话，同时通过 `--append-system-prompt` 注入随包分发的 `AGENT_WORKFLOW_SPEC.md` 内容，自动执行命令拉起用户本地代理：
     ```bash
     claude --mcp-config "<TEMP_DIR>\excel-sidecar-mcp.json" --allowedTools "mcp__excel-live__*" --append-system-prompt "<CONTENT_OF_AGENT_WORKFLOW_SPEC>"
     ```

### 模块 C：`src` (React + xterm.js 侧边栏交互)
1. **反向引用胶囊 (`SelectionCapsule.tsx`)**：
   * 监听 Tauri 后端转发的 `selection_changed` 事件，顶部实时渲染绿色胶囊：`📊 销售明细!B2:E15 (14×4)`。
   * **一键引用（或快捷键 `Alt+L`）**：向 PTY 终端自动写入 `@销售明细!B2:E15 `，用户直接接续输入自然语言指令即可。
   * **自动跟随开关（Auto-Attach）**：开启后，用户每次在终端按回车发送指令前，自动在提示词上下文中附带当前选区坐标。

---

## 4. 给 Coding Agent 的执行顺序提示

请按以下 4 个阶段逐步生成并验证代码：

1. **第一步**：初始化 `bridge-win` C# 项目，完成 `ExcelComClient.cs`（含读写、解析、诊断与 VBA COM 封装）、`SelectionWatcher.cs` 和 `McpStdioServer.cs`，确保可独立编译为单文件 `.exe`。
2. **第二步**：初始化 Tauri v2 + React + TypeScript 项目，安装 `tauri-plugin-pty` 与 `@xterm/xterm`，配置 `tauri.conf.json` 的 `externalBin` 与 `resources/AGENT_WORKFLOW_SPEC.md`。
3. **第三步**：实现 `src-tauri/src/window_dock.rs` 的 Win32 `XLMAIN` 窗口追踪与侧边吸附逻辑。
4. **第四步**：完成前端 `SelectionCapsule.tsx` 与 `TerminalPane.tsx` 联调，编写一键构建脚本（先 `dotnet publish` 拷贝产物到 `src-tauri/binaries/`，再执行 `npm run tauri build` 输出最终安装包）。
