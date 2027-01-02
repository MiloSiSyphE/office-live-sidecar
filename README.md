# Office Live Sidecar

当前源码为 Excel CC Sidecar v0.8.0 和 PowerPoint Live v2.1.0，待打包。下方下载链接指向已归档的 Windows 测试包。Office 开发规范版本为 1.0.0。

在桌面 Office 里选中对象，在右侧 Chat 里告诉 Agent 要改什么。Excel 和 PowerPoint 均提供 Windows 便携测试包、源码与合成练习数据。

## 下载 Excel CC Sidecar

Excel Live Sidecar 自 v0.7.3 起更名为 Excel CC Sidecar。详见[更新日志](CHANGELOG.md)和 [GitHub 预发布页](https://github.com/MiloSiSyphE/office-live-sidecar/releases/tag/excel-v0.7.4)。

| 需要什么 | 从这里开始 |
| --- | --- |
| Windows x64 免安装测试版 | [直接下载 Windows ZIP](https://github.com/MiloSiSyphE/office-live-sidecar/releases/download/excel-v0.7.4/Excel-CC-Sidecar-v0.7.4-Windows-x64.zip) · 含主程序、COM Bridge、教程及 144 条模拟直播数据 |
| 阅读、修改与构建 | [Excel 源码 ZIP](https://github.com/MiloSiSyphE/office-live-sidecar/releases/download/excel-v0.7.4/Excel-CC-Sidecar-v0.7.4-source.zip) · [浏览源码](excel/) · [构建与使用说明](excel/README.md) |
| 核对交付内容 | [两份 ZIP 的 SHA-256](releases/excel/v0.7.4/SHA256SUMS) · [验证记录与待测项](excel/VALIDATION.md) · [历史版本](releases/excel/) |

也可在[仓库归档目录](releases/excel/v0.7.4/)打开 ZIP，点 **Download raw file**。GitHub 自动生成的 Source code 包含整个 Office 仓库，单独构建 Excel 请选文件名以 `-source.zip` 结尾的压缩包。

**操作的是哪份工作簿？** 点「＋」或拖入文件会先创建工作副本，后续各轮沿用这份副本。选择「连接已打开的工作簿 → 连接原件」会直接修改所选工作簿。展开「已固定」可以核对实际路径。写入回退后，原工作簿保留，继续操作的是恢复副本。

### 第一次体验高级模式

1. 准备 Windows x64、桌面 Excel、WebView2 和已登录的本机 Claude Code。此版为未签名测试包。先核对来源和散列。若组织允许，解压前右键下载的 ZIP，在「属性 → 常规」勾选「解除锁定 / Unblock」。没有该选项可继续。使用普通用户权限。
2. 将便携包完整解压到新目录，保留 `bin`、`resources` 和主程序旁的 `WebView2Loader.dll`。打开 `Tutorial.html`，运行 `Excel CC Sidecar v0.7.4.exe`。点「＋」导入随包的 `CBT_Live_Raw.xlsx`，确认已固定工作副本。
3. 在 Chat 里选择「高级」，发送下面的指令。若要减少测试中的重复确认，可单独为本次会话的这个副本开启放行。保留高风险操作的确认。

> 用 Raw 全部明细做一页直播经营看板，保留原表。新建「直播看板」和「联动计算」，让站点、品类、观察周、基期周和主指标可选，退款率预警线可调。展示两张联动图、卖家排名和站点品类矩阵。统一样式，横向单页打印，完成后核对公式、图表和四项差额。

等应用提示可以筛选，再切换主指标。全站、全部品类的 W09 净成交额应为 **22,748.31 美元**。若固定失败，先退出单元格编辑并关闭模态对话框，点「重试固定已有副本」。保留失败阶段与日志，不要重复导入。

## 下载 PowerPoint Live

归档的 PowerPoint Live v1.4.4 支持固定工作副本、跨页引用、光学对齐，以及可双击的嵌入 Excel 源表和原生图表配对。PR 前的 Windows 复测见 [QA-v2.1.md](powerpoint/QA-v2.1.md)。

| 需要什么 | 从这里开始 |
| --- | --- |
| Windows x64 免安装复测版 | [下载 Windows ZIP](https://github.com/MiloSiSyphE/office-live-sidecar/raw/refs/heads/main/releases/powerpoint/v1.4.4/PowerPoint-Live-v1.4.4-Windows-x64.zip) · 解压后运行 PowerPointLive.exe |
| 阅读、修改与构建 | [源码 ZIP](https://github.com/MiloSiSyphE/office-live-sidecar/raw/refs/heads/main/releases/powerpoint/v1.4.4/PowerPoint-Live-v1.4.4-source.zip) · [浏览源码与使用说明](powerpoint/) |
| 核验与复测 | [SHA-256](releases/powerpoint/v1.4.4/SHA256SUMS) · [当前验证记录](releases/powerpoint/v1.4.4/VALIDATION.md) · [Windows 真机步骤](powerpoint/QA-v1.4.4.md) |

## 给下一位开发者

| 要做的事 | 对应资料 |
| --- | --- |
| 看 Excel 的授权、卡顿、固定失败与高级模式实测 | [开发复盘](docs/excel-retrospective.md) · [原应用工作流](excel/AGENT_WORKFLOW_SPEC.md) |
| 实现任一 Office 宿主 | [通用规范](docs/office-sidecar.md) · [执行协议](docs/protocol.md) · [示例计划](examples/plan.json) |
| 开发或复测 PowerPoint | [PowerPoint 源码](powerpoint/) · [Agent 入口](AGENTS.md) · [宿主适配要求](docs/powerpoint.md) · [样例数据](examples/weekly.csv) |
| 做发布判断 | [15 项验收用例](docs/acceptance.md) · [可复制的验证记录](templates/validation.md) |

**可以直接发给开发 Agent**

> 先同步 main 并阅读 AGENTS.md。从 powerpoint/ 构建测试版并核对 P0 闭环。固定文稿 A 后切到 B，验证只改 A 的目标系列线宽，并完成回读和恢复。先跑 CORE-01、CORE-02，再做 PPT-01、PPT-02。复用已有能力，保护 Excel 版。按模板列出证据与未验证项。

### 在本地验证

从根目录运行以下命令。Python 依赖只供 PowerPoint 样本生成与测试使用。未安装时相应测试会跳过。为生成的文稿选一个空闲文件名。

```sh
python -m pip install python-pptx==1.0.2
python -B -m unittest discover -s tests -v
python tools/make_fixture.py A.pptx
```

本地测试核对归档、文档、计划、数据和生成文件的结构。Windows 桌面 COM、真实模型会话与放映效果需要按验收表单独验证。Excel 版构建请在 `excel/` 下按[原工程说明](excel/README.md)运行 `./build.ps1 -PortableOnly`。原工程的 Windows 工作流保留在子目录，当前仓库根目录未启用该工作流。

PowerPoint 版在 Windows x64 开发者 PowerShell 中进入 `powerpoint/` 运行 `.\build.ps1`。Linux 下可按[PowerPoint 构建说明](powerpoint/SPEC.md#构建)交叉编译 Windows x64 便携程序。
