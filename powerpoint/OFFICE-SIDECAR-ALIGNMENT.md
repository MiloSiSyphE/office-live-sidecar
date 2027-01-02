# PowerPoint Live 1.3.0 与通用规范的对照

依据 [Office Sidecar 通用开发规范 1.0.0](https://github.com/MiloSiSyphE/office-live-sidecar/blob/main/docs/office-sidecar.md)、[PowerPoint 适配](https://github.com/MiloSiSyphE/office-live-sidecar/blob/main/docs/powerpoint.md)和[发布验收](https://github.com/MiloSiSyphE/office-live-sidecar/blob/main/docs/acceptance.md)。

| 条款 | v1.3.0 候选版的行为 | 证据和缺口 |
| --- | --- | --- |
| W1–W4、CORE-01/02 | COM 宿主固定到一个 Presentation 和一个 DocumentWindow。导入生成副本，用户也可选择仅连接原件。窗口切换不重绑，关闭、另存或窗口丢失会使旧绑定失效。失败的目标选择保留既有文稿。 | 模拟测试覆盖同路径替换、窗口重排与失效。单个 PowerPoint 实例中列出可选编辑窗口，多进程发现、真实模态窗口及实际贴合待 Windows 验收。 |
| CORE-03/04、PPT-01/03 | 支持同文稿跨页引用及稳定编号，写前按页和对象 ID 解析。 | 尚未实施强制的 source/style/target 字段范围审批、对象版本差异和组内或字符级锚点。 |
| CORE-05 | 三档权限：只读、受控编辑（工作副本默认，绝不传 bypassPermissions）、显式全工具（默认关闭，设置中输入确认词启用，每轮再确认）。受控编辑下只读自动放行，常规写入弹审批卡并可「允许一次」或「本次副本会话放行」，删除、整份模板、powershell_com 和内置 Bash/PowerShell/Write/Edit/NotebookEdit 每次逐项审批且不受副本放行覆盖。命名管道中继与 Session.Execute 复核当前 bindingId、档位和一次性审批凭据，模型自带的 confirmed 无效。副本放行仅内存态，切换文稿、失效、回退时清零，原件永不可写。 | 策略与状态机有 SecurityChecks 与进程级 permission-flow.py 覆盖（模拟 Claude，非真实模型）。真实 Claude Code 的 can_use_tool 协议细节、真实 PowerPoint 下的审批后写入、Job Object 的进程树回收待 Windows 实机验证。显式全工具按独立验收项报告，不计入 CORE-05 的受控编辑通过记录。外部 PowerShell 在运行前仍要求固定副本处于 PowerPoint 前台。 |
| CORE-07/08 | 工作副本全工具轮保存写前恢复点，回退用新副本。日志记录绑定及轮次 ID。 | 尚未实现独立的恢复预览、完整操作流水和对未知写入的自动对账。 |
| PPT-02 | 用 chart_series 读系列并用 chart_detail 按唯一名称改线宽，读回实际线宽。背景对照文稿与目标同路径重开有专项脚本。 | 系列解析有单元检查。真实 COM、保存后重开及视觉效果待验收。 |
| ADV-01/02/03 | Claude 能组合原生工具和 PowerShell。 | 暂无可独立验收的自动／标准／高级切换界面、批次审批和局部重试协议。 |

## 建议补入通用规范的条文

1. **把授权与执行路径分别写进协议。** 标准和高级模式描述规划及执行方式。权限单独记录为只读、受控编辑或显式全工具。受控编辑须拦截范围外参数和高风险调用。若实现提供全工具，该模式单独列出系统权限与回退边界，按独立验收项目报告结果，不计入 CORE-05 的受控编辑通过记录。
2. **把派生副本写成显式交接。** 原绑定在手工关闭或另存后失效。由工具生成数据修订版时，先从固定实例保存副本，独立核验新文件和目标对象，再签发新绑定 ID。仅同一受控轮次可以继承对已核对对象的后续步骤。历史引用保留可追溯映射。旧批准、回调和未知写入不得转发。
3. **给外部 COM 进程单列验收。** 适配器持有的实例只能作为进程内证据。跨进程执行若只能核对活动路径，明确展示该路径的限制并增加换窗、关闭重开、同名和取消用例。通过原生桥接的跨窗口验收后，才逐项声明外部进程已验证的覆盖范围。
4. **按适用目标公布证据。** 生成安装包、执行模拟测试和通过真实 Office 属于不同的验收结果。同一版本允许给出测试候选包，为每个用例标记 M、F、D 或 L 证据及阻塞项。产品发布仍以实际分发包的必测项通过为准。

具体复测步骤见 [Windows QA](QA-v1.4.4.md)。v1.3.0 已取得固定文稿、光学对齐、Claude 联调及回退的实机证据。v1.3.1 修复候选的实机复测状态单独记录在 Windows QA。
