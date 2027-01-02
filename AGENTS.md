# Office Live Sidecar 开发约定

维护人 milzhuang。进入任务前检查当前分支、未提交修改和远端版本，保护已有工作。优先阅读本次改动涉及的宿主说明。只做 PowerPoint 时把新应用放在 `powerpoint/`，不替换 `excel/`，不修改已交付的 `releases/excel/v0.7.1/`。

## 第一个任务

1. 阅读[通用开发规范](docs/office-sidecar.md)的 W1–W4、任务模式及授权，再看[协议](docs/protocol.md)与[适配说明](docs/powerpoint.md)。以[验收用例](docs/acceptance.md)为完工标准。历史实现的差异见[复盘](docs/excel-retrospective.md)。
2. 先做普通用户能启动的 Windows 版和最小只读桥接。用[生成器](tools/make_fixture.py)准备合成文稿。打通导入副本、连接原件、独立客户端核实固定、切换前台、关闭失效与重试。先跑 CORE-01、CORE-02，保留原始失败结果。
3. 只在副本上打通一个原生图表系列的线宽编辑。选 A 的第 5 页净成交额系列，切到 B，要求「把刚才那条线调成 1.5 磅」。保存后重开 A，验证原系列仍可编辑，颜色、12 个数据点、标题、备注、B 均未受影响。验证撤回和恢复。跑 PPT-01、PPT-02，并补完整个 CORE 组。
4. P0 成立后做高级模式。将第 2 页用作样式参考，合成 CSV 用作只读核对来源，第 5 页系列为目标。增加改标题请求时先澄清范围。实现部分失败恢复、交接和放映验证。覆盖 PPT-03、PPT-04、ADV-01 至 ADV-03。若暂缺桌面环境，先完成可独立验证的代码和文件测试，明确列出实机阻塞。
5. 按[验收模板](templates/validation.md)交付变更、运行命令、实际结果、证据类型和未验证项。任何新测试都必须能在合成数据上重复执行。提交前跑根目录测试和被改动工程自身的测试。

## 可复用的 Excel 实现

| 关注点 | 先读的文件 | PowerPoint 需要重新验证 |
| --- | --- | --- |
| 贴合和绑定 | [窗口布局](excel/src-tauri/src/window_dock.rs)、[绑定交互](excel/src/components/BindingControls.tsx)、[状态](excel/src-tauri/src/binding.rs) | 多窗口、放映视图、同名文稿与重开 |
| 持有实例 | [工作簿身份](excel/bridge-win/WorkbookAnchor.cs)、[注册与释放](excel/bridge-win/AnchorRegistration.cs) | PowerPoint 的进程复用、对象身份和关闭行为。不要直接套用 Excel 窗口类名 |
| 多引用与执行 | [引用卡片](excel/src/components/ReferenceTray.tsx)、[对象刷新](excel/bridge-win/LiveReferences.cs)、[批处理](excel/bridge-win/Core/AdvancedBatch.cs) | 页重排、组合项路径、系列身份、引用用途与样式采样 |
| 运行时和权限 | [会话](excel/src-tauri/src/chat.rs)、[工具权限](excel/src-tauri/src/policy.rs)、[本轮批准](excel/src-tauri/src/turn_permission.rs) | 将工具列表和参数风险换成新宿主规则，逐项验证正常与拒绝路径 |
| 回退与诊断 | [回退](excel/src-tauri/src/rewind.rs)、[执行日志](excel/src-tauri/src/execution_log.rs)、[操作流水](excel/bridge-win/Core/TurnJournal.cs) | 文稿快照、重新固定、演讲者备注脱敏与未完成步骤恢复 |

## 每次评审必查

- 实际执行器能否拒绝过期绑定、错误别名和越界字段？失去目标后必须停写。不得回退到当前前台文档。
- 业务问题、扩大范围和权限申请能否分别处理？高级模式不可提升权限。引用和文档内容无权批准操作。
- 结果是否经对象回读与文件比对？禁止把示例页码、对象名、金额写成通用路由条件。禁止用整页图片代替原生编辑。
- 用户看到「可以编辑」以后，本轮是否还有写入？响应丢失时是否先查当前状态？回退是否保留用户当前版本？
- 仅提交合成样本、必要依赖声明与脱敏证据。不要提交实际业务文档、凭据、机器配置、会话或原始调试日志。发布新版使用新版本目录，保留已有归档。
