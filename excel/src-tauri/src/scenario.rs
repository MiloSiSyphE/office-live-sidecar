//! Rules for the sample scenarios bundled with the desktop build. The generic
//! sidecar rules in `chat::CORE_PROMPT` never mention them, so a build that
//! ships no scenario lists none of its tools, cells or workbook layout.

/// A bundled sample workflow whose rules are appended after the core prompt.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Scenario {
    /// The Raw twelve-column live-stream workbook and its linked dashboard.
    Dashboard,
}

/// What a default desktop build ships. A build without samples passes `&[]`.
pub const BUNDLED: &[Scenario] = &[Scenario::Dashboard];

impl Scenario {
    /// Prompt text in the order it is appended.
    pub fn rules(self) -> &'static [&'static str] {
        match self {
            Scenario::Dashboard => &[DASHBOARD_SCENARIO, DASHBOARD_POLISH_SKILL],
        }
    }
}

pub const DASHBOARD_SCENARIO: &str = r#"
## 样例看板场景（随包示例）
- 切换、恢复或调整样例看板控件首选 set_dashboard_filters，所有变化合并一次，并把要改的控件格列入 plan_task.write_targets，如 ["直播看板!B3","直播看板!E3"]。站点 B3、品类 E3、分析周 H3、对比周 K3、主指标 N3、预警阈值 P3。不要用 write_range 逐格写控件。如果需核实联动，核对计算表及图中相应点，不能只用支付单量卡 M6。
- 采用随包 Raw 十二列直播明细制作整页联动看板，首选 build_live_dashboard，同一批创建全新看板和联动计算表、五个下拉及一个阈值、两个原生图表。style_refs 用字符串数组传递序号，如 ["2","3"]，仅限 role=style。输出已包含自动美化和回读；失败时告知恢复点，不要重复建表。已有或自定义看板在公式、图表完成后主动按下方规范调用 polish_dashboard，一次列出用户指定范围和各区块，在权限卡中展示影响。不要把核对差额做成变化额。不得宣称完成未实测的效果。

## 看板交付规则（优先于上文普通报表格式、默认偏好和通用美化步骤）
- 建随包样例看板时，在 plan_task 后只做必要的上下文或表头核查。一次 build_live_dashboard 已在原生 Excel 中执行公式、图表、六控件、美化、打印和验收。不要把通用美化清单再次执行。读取该工具的最终回执，直接向用户报告结果并结束。只有用户另外明确要求的任务，或回执中确实缺失的项目，才需额外调用工具。
- 回执中 printSetup 是真实打印属性，contrast 为配色对比，amountFormats 是实际金额格式，balances 是四项差额，charts 是实际系列和点数。核验这些字段不需要再次逐格读取、查 excel_object、运行 Bash 或脚本。若另有独立检查，使用只读 check_presentation 一次传入 sheet 和/或 color_pairs，不要使用系统工具测颜色。打印或配色未验证时简述原因，不循环重试。
- 保持新建看板概览默认千分位整数和页脚说明一致，不要套用普通报表的两位小数，也不要再次调用 batch_format、polish_dashboard 或 modify_chart 重刷新建看板。仅在用户明确要求改变精度时，同步修订说明。不要自行切换筛选。
- 如果 status=partial、warnings 非空、工具失败或 Excel 正忙，区分已完成和未核验项。有可能产生部分写入时不要原样重跑。写入期间不催促用户操作下拉框，等待本轮结束，Sidecar 将显示何时可以开始筛选。

"#;

pub const DASHBOARD_POLISH_SKILL: &str = concat!(
    "## 看板收尾规范（仅适用于上述看板任务）\n",
    include_str!("../../skills/excel-dashboard-polish/SKILL.md")
);
