//! Application-owned approval. Never derive expanded scope from the text of
//! the user's prompt, CLI permission suggestions, or a model-supplied flag.
use super::{policy, Answers, Session};
use serde_json::{json, Value};
use std::{borrow::Cow, fs, path::Path};

const CLARIFY:&str="请先在 plan_task.write_targets 中完整声明本轮所有既有单元格目标。如果返回 needs_scope，先按返回的原文发起 AskUserQuestion。确认前不能写入。";
fn read(dir: &Path, name: &str) -> Option<Value> {
    let f = dir.join(name);
    let meta = fs::symlink_metadata(&f).ok()?;
    if !meta.is_file() || meta.len() > 1_048_576 {
        return None;
    }
    serde_json::from_slice(&fs::read(f).ok()?).ok()
}
fn pending(dir: &Path) -> Result<Option<Value>, String> {
    let Some(scope) = read(dir, "scope-request.json") else {
        return if dir.join("scope-request.json").try_exists().unwrap_or(true) {
            Err(CLARIFY.into())
        } else {
            Ok(None)
        };
    };
    let token = scope["requestId"]
        .as_str()
        .filter(|s| s.len() == 32 && s.bytes().all(|b| b.is_ascii_hexdigit()))
        .ok_or(CLARIFY)?;
    if read(dir, "scope-approved.json").is_some_and(|a| a["requestId"] == token) {
        return Ok(None);
    }
    let req = read(dir, "sidecar-request.json").ok_or(CLARIFY)?;
    let targets = scope["missingTargets"]
        .as_array()
        .filter(|a| !a.is_empty())
        .ok_or(CLARIFY)?
        .iter()
        .map(|v| v.as_str().ok_or(CLARIFY))
        .collect::<Result<Vec<_>, _>>()?;
    let question = format!("确认追加修改范围{}", targets.join("、"));
    let label = if targets.len() == 1 {
        format!(
            "追加 {} 并继续",
            targets[0].rsplit_once('!').ok_or(CLARIFY)?.1
        )
    } else {
        format!("追加 {} 处并继续", targets.len())
    };
    if !req["workbookId"].is_string()
        || req["workbookId"] != scope["workbookId"]
        || scope["expectedQuestion"] != question
        || scope["expectedLabel"] != label
    {
        return Err(CLARIFY.into());
    }
    Ok(Some(scope))
}
fn question_matches(scope: &Value, request: &Value) -> bool {
    let all = &request["input"]["questions"];
    let q = &all[0];
    all.as_array().is_some_and(|a| a.len() == 1)
        && q["question"] == scope["expectedQuestion"]
        && q["multiSelect"] != true
        && q["options"].as_array().is_some_and(|a| {
            a.len() == 2 && a[0]["label"] == scope["expectedLabel"] && a[1]["label"] == "取消本轮"
        })
}
fn store_answer(dir: &Path, scope: &Value, answers: &Answers) -> Result<(), String> {
    let q = scope["expectedQuestion"].as_str().ok_or(CLARIFY)?;
    if answers.len() != 1 || answers.get(q).is_none_or(|a| scope["expectedLabel"] != *a) {
        return Ok(());
    }
    let token = json!({"requestId":scope["requestId"]});
    let mut tmp = tempfile::NamedTempFile::new_in(dir).map_err(|e| e.to_string())?;
    serde_json::to_writer(tmp.as_file_mut(), &token).map_err(|e| e.to_string())?;
    tmp.persist(dir.join("scope-approved.json"))
        .map_err(|e| e.to_string())?;
    Ok(())
}
fn writes(name: &str) -> bool {
    matches!(
        name,
        "advanced_batch"
            | "set_dashboard_filters"
            | "build_live_dashboard"
            | "polish_dashboard"
            | "manage_sheet"
            | "write_range"
            | "format_range"
            | "batch_write"
            | "batch_format"
            | "modify_pivot"
            | "create_pivot_or_table"
            | "create_chart"
            | "modify_chart"
            | "edit_range"
            | "sort_range"
            | "modify_table"
            | "manage_name"
            | "edit_validation"
            | "conditional_format"
            | "recalculate"
            | "modify_shape"
            | "filter_range"
            | "worksheet_view"
            | "sheet_layout"
            | "filter_slicer"
            | "create_slicer"
            | "excel_object"
            | "vba_upsert_module"
            | "vba_run_macro"
    )
}
/// An A1 rectangle, 1-based and normalised so that `c1 <= c2` and `r1 <= r2`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct Rect {
    c1: u32,
    r1: u32,
    c2: u32,
    r2: u32,
}
impl Rect {
    fn cell((c, r): (u32, u32)) -> Self {
        Rect {
            c1: c,
            r1: r,
            c2: c,
            r2: r,
        }
    }
    fn contains(self, inner: Rect) -> bool {
        self.c1 <= inner.c1 && self.r1 <= inner.r1 && self.c2 >= inner.c2 && self.r2 >= inner.r2
    }
}
/// A sheet name and the rectangle a call names on it.
type Target<'a> = (Cow<'a, str>, Rect);
/// Fields holding an A1 cell or range that a write call may change. Read-only
/// source fields such as `source_range` are deliberately absent.
const ADDRESS_FIELDS: [&str; 8] = [
    "range",
    "address",
    "cell",
    "start_cell",
    "target",
    "dest_range",
    "dest_cell",
    "start",
];

/// `B3` or `$B$3`: one to three letters and a row inside Excel's grid.
fn a1_cell(text: &str) -> Option<(u32, u32)> {
    let b = text.strip_prefix('$').unwrap_or(text).as_bytes();
    let letters = b.iter().take_while(|c| c.is_ascii_alphabetic()).count();
    let rows = &b[letters..];
    let rows = rows.strip_prefix(b"$").unwrap_or(rows);
    if !(1..=3).contains(&letters)
        || !(1..=7).contains(&rows.len())
        || !rows.iter().all(u8::is_ascii_digit)
    {
        return None;
    }
    let col = b[..letters].iter().fold(0, |n, c| {
        n * 26 + u32::from(c.to_ascii_uppercase() - b'A' + 1)
    });
    let row = rows.iter().fold(0, |n, c| n * 10 + u32::from(c - b'0'));
    ((1..=16_384).contains(&col) && (1..=1_048_576).contains(&row)).then_some((col, row))
}
/// `B3` or `B3:D9`. Whole rows and columns are not cell targets.
fn a1_area(text: &str) -> Option<Rect> {
    let (a, b) = match text.split_once(':') {
        Some((a, b)) => (a1_cell(a)?, a1_cell(b)?),
        None => (a1_cell(text)?, a1_cell(text)?),
    };
    Some(Rect {
        c1: a.0.min(b.0),
        r1: a.1.min(b.1),
        c2: a.0.max(b.0),
        r2: a.1.max(b.1),
    })
}
/// `Sheet!B3`, `'Q3''s 销售'!B3:C4` or a bare area, whose sheet is `None`.
/// `None` when the area is not plain A1.
fn qualified(text: &str) -> Option<(Option<Cow<'_, str>>, Rect)> {
    let Some(quoted) = text.strip_prefix('\'') else {
        return match text.rsplit_once('!') {
            Some(("", _)) => None,
            Some((sheet, area)) => Some((Some(sheet.into()), a1_area(area)?)),
            None => Some((None, a1_area(text)?)),
        };
    };
    let mut chars = quoted.char_indices().peekable();
    let end = loop {
        match chars.next()? {
            (i, '\'') if chars.next_if(|&(_, c)| c == '\'').is_none() => break i,
            _ => (),
        }
    };
    let name = &quoted[..end];
    let area = a1_area(quoted[end + 1..].strip_prefix('!')?)?;
    Some((Some(name.replace("''", "'").into()), area))
}
/// The cells and ranges a write call names in its own input, without knowing
/// the tool. Three shapes count: a key that is itself an A1 cell (the value is
/// what goes there), a string field listed in `ADDRESS_FIELDS`, and either of
/// those in the objects of one level of array such as `blocks`, `formats` or
/// `steps`. A field that is absent or is not plain A1 is not a target: the
/// bridge, not this pre-check, is the authority on it. `dest_*` fields use
/// `dest_sheet` when present. A target whose sheet is unknown is an error
/// because no declaration could cover it.
fn declared_cells(input: &Value) -> Result<Vec<Target<'_>>, String> {
    fn scan<'a>(
        node: &'a Value,
        inherited: Option<&'a str>,
        nested: bool,
        out: &mut Vec<Target<'a>>,
    ) -> Result<(), String> {
        let Some(map) = node.as_object() else {
            return Ok(());
        };
        let text = |key: &str| map.get(key).and_then(Value::as_str);
        let sheet = text("sheet").or(inherited);
        let dest = text("dest_sheet").or(sheet);
        // A copy names its source in `range` and its destination in
        // `dest_cell`. Only the destination changes.
        let copy = text("dest_cell").is_some();
        for (key, value) in map {
            let found = if let Some(cell) = a1_cell(key) {
                Some((sheet, None, Rect::cell(cell)))
            } else if let Some(raw) = value.as_str() {
                let field = ADDRESS_FIELDS.contains(&key.as_str()) && !(copy && key == "range");
                let home = if key.starts_with("dest_") {
                    dest
                } else {
                    sheet
                };
                qualified(raw)
                    .filter(|_| field)
                    .map(|(name, area)| (home, name, area))
            } else {
                for item in value.as_array().filter(|_| nested).into_iter().flatten() {
                    scan(item, sheet, false, out)?;
                }
                None
            };
            if let Some((fallback, name, area)) = found {
                let name = name.or(fallback.map(Cow::Borrowed)).ok_or(CLARIFY)?;
                out.push((name, area));
            }
        }
        Ok(())
    }
    let mut out = Vec::new();
    scan(input, None, true, &mut out)?;
    Ok(out)
}
fn preflight(dir: &Path, input: &Value) -> Result<(), String> {
    if pending(dir)?.is_some() {
        return Err(CLARIFY.into());
    }
    let req = read(dir, "sidecar-request.json").ok_or(CLARIFY)?;
    let plan = read(dir, "sidecar-plan.json").ok_or(CLARIFY)?;
    let Some(pins) = req["references"].as_array().filter(|a| !a.is_empty()) else {
        return Ok(());
    };
    let plan = plan["write_targets"].as_array().ok_or(CLARIFY)?;
    let declared = declared_cells(input)?;
    // Only a sheet with a pinned reference is judged here. Any other sheet was
    // created this turn or is unbound, and the bridge tells which. References
    // that name no sheet at all leave nothing to exempt.
    let sheets = || pins.iter().filter_map(|r| r["selection"]["sheet"].as_str());
    let pinned =
        |name: &str| sheets().next().is_none() || sheets().any(|s| s.eq_ignore_ascii_case(name));
    let covers: Vec<_> = plan
        .iter()
        .filter_map(|v| match qualified(v.as_str()?)? {
            (Some(sheet), area) => Some((sheet, area)),
            _ => None,
        })
        .collect();
    let uncovered = declared.iter().any(|(sheet, area)| {
        pinned(sheet)
            && !covers
                .iter()
                .any(|(s, a)| s.eq_ignore_ascii_case(sheet) && a.contains(*area))
    });
    if uncovered {
        return Err(CLARIFY.into());
    }
    Ok(())
}
impl Session {
    pub(super) fn confirm_answer(
        &self,
        key: &str,
        request: &Value,
        answers: &Answers,
    ) -> Result<(), String> {
        if let Some(dir) = &self.turn {
            if let Some(scope) = pending(dir)? {
                if !question_matches(&scope, request)
                    || self
                        .scope_keys
                        .get(key)
                        .is_none_or(|id| scope["requestId"] != *id)
                {
                    return Err("确认范围已更改，请重新核对。".into());
                }
                store_answer(dir, &scope, answers)?;
            } else if self.scope_keys.contains_key(key) {
                return Err("确认已失效。".into());
            }
        }
        Ok(())
    }
    // true means the control frame was consumed here, so the UI must never
    // receive a second card for this same call.
    pub(super) fn route(&mut self, data: &Value) -> Result<bool, String> {
        let Some(dir) = self.turn.as_ref() else {
            return Ok(false);
        };
        if data["type"] != "control_request"
            || data["request"]["subtype"] != "can_use_tool"
            || self.interrupt.is_some()
        {
            return Ok(false);
        }
        let key = data["request_id"].as_str().ok_or(CLARIFY)?;
        let request = &data["request"];
        let full = request["tool_name"].as_str().unwrap_or("");
        let input = &request["input"];
        let deny = |reason: &str| {
            self.enqueue(json!({"type":"control_response","response":{"subtype":"success","request_id":key,"response":{"behavior":"deny","message":reason}}}))
        };
        if full == "AskUserQuestion" {
            match pending(dir) {
                Ok(Some(scope)) if question_matches(&scope, request) => {
                    self.scope_keys.insert(
                        key.into(),
                        scope["requestId"].as_str().ok_or(CLARIFY)?.into(),
                    );
                }
                Ok(None) => (),
                _ => {
                    deny("请重新读取 plan_task 的 needs_scope 结果，逐字使用 expectedQuestion、expectedLabel 和第二项「取消本轮」。")?;
                    self.pending.remove(key);
                    return Ok(true);
                }
            }
            return Ok(false);
        }
        let Some(name) = full.strip_prefix("mcp__excel-live__") else {
            return Ok(false);
        };
        if name == "vba_list_modules" {
            let req = read(dir, "sidecar-request.json");
            let state = read(dir, "vba-status.json");
            let bound = state.as_ref().filter(|v| {
                v["workbookId"].is_string()
                    && req
                        .as_ref()
                        .is_some_and(|r| r["workbookId"] == v["workbookId"])
            });
            if !bound.is_some_and(|v| v["hasVbProject"] == true) {
                deny(if bound.is_some_and(|v| v["hasVbProject"] == false) {
                    "no_project，当前工作簿没有 VBA 工程，不读取源码。"
                } else {
                    "请先调用 vba_project_status，确认存在 VBA 工程后再请求源码。"
                })?;
                self.pending.remove(key);
                return Ok(true);
            }
        }
        if writes(name)
            && !(name == "excel_object"
                && matches!(input["action"].as_str(), Some("get" | "capabilities")))
        {
            if let Err(message) = preflight(dir, input) {
                deny(&message)?;
                self.pending.remove(key);
                crate::execution_log::record("permission.preflight_block", json!({"id":self.id}));
                return Ok(true);
            }
        }
        if self.busy && self.copy_access && policy::copy_permitted(full, input) {
            self.respond(key, true, None, "once")?;
            crate::execution_log::record("permission.copy_allow", json!({"id":self.id}));
            return Ok(true);
        }
        Ok(false)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn cells(input: Value) -> Vec<(String, Rect)> {
        declared_cells(&input)
            .unwrap()
            .into_iter()
            .map(|(s, r)| (s.into_owned(), r))
            .collect()
    }
    fn at(sheet: &str, a1: &str) -> (String, Rect) {
        (sheet.into(), a1_area(a1).unwrap())
    }
    fn turn(refs: Value, write_targets: Value) -> tempfile::TempDir {
        let dir = tempfile::tempdir().unwrap();
        let req = json!({"references":refs,"workbookId":"w"});
        fs::write(dir.path().join("sidecar-request.json"), req.to_string()).unwrap();
        let plan = json!({"write_targets":write_targets});
        fs::write(dir.path().join("sidecar-plan.json"), plan.to_string()).unwrap();
        dir
    }
    fn pins(sheet: &str) -> Value {
        json!([{"selection":{"sheet":sheet},"role":"target"}])
    }
    fn allowed(dir: &tempfile::TempDir, input: Value) -> bool {
        preflight(dir.path(), &input).is_ok()
    }

    #[test]
    fn a1_cells_are_strict() {
        assert_eq!(a1_cell("B3"), Some((2, 3)));
        assert_eq!(a1_cell("$b$3"), Some((2, 3)));
        assert_eq!(a1_cell("XFD1048576"), Some((16_384, 1_048_576)));
        for bad in [
            "",
            "A",
            "3",
            "A0",
            "XFE1",
            "ABCD1",
            "A1B",
            "A 1",
            "A1:B2",
            "$$A1",
            "A$$1",
            "A12345678",
            "B3 ",
            "ｂ3",
        ] {
            assert_eq!(a1_cell(bad), None, "{bad:?}");
        }
    }
    #[test]
    fn areas_are_normalised_and_qualifiers_parsed() {
        assert_eq!(a1_area("D9:B2"), a1_area("B2:D9"));
        assert!(a1_area("B2:D9").unwrap().contains(a1_area("C3").unwrap()));
        for bad in ["A:A", "1:1", "B2:", ":B2", "B2:C3:D4", "Sheet1"] {
            assert_eq!(a1_area(bad), None, "{bad:?}");
        }
        let (sheet, area) = qualified("Raw!B3").unwrap();
        assert_eq!(
            (sheet.as_deref(), area),
            (Some("Raw"), a1_area("B3").unwrap())
        );
        let (sheet, _) = qualified("'Q3''s 销售'!B2:C3").unwrap();
        assert_eq!(sheet.as_deref(), Some("Q3's 销售"));
        let (sheet, _) = qualified("Q3's 销售!B2").unwrap();
        assert_eq!(sheet.as_deref(), Some("Q3's 销售"));
        assert_eq!(qualified("B2").unwrap().0, None);
        for bad in [
            "!B2",
            "Raw!",
            "'Raw!B2",
            "'Raw'B2",
            "'Raw'x'!B2",
            "'Raw'!Z",
            "'a'!A1:",
        ] {
            assert!(qualified(bad).is_none(), "{bad:?}");
        }
    }
    #[test]
    fn extraction_covers_keys_fields_and_one_array_level() {
        assert_eq!(
            cells(json!({"sheet":"Raw","B3":"全站","p3":0.1,"note":"B9"})),
            [at("Raw", "B3"), at("Raw", "P3")]
        );
        assert_eq!(
            cells(json!({"sheet":"Raw","start_cell":"B2"})),
            [at("Raw", "B2")]
        );
        assert_eq!(
            cells(json!({"sheet":"Raw","range":"'Other 1'!A1:B2"})),
            [at("Other 1", "A1:B2")]
        );
        assert_eq!(
            cells(json!({"sheet":"Raw","blocks":[
                {"start_cell":"A1","values":[["B5"]]},{"start_cell":"F1","sheet":"Own"}]})),
            [at("Raw", "A1"), at("Own", "F1")]
        );
        assert_eq!(
            cells(
                json!({"sheet":"Raw","steps":[{"action":"row_height","range":"3:4"},{"range":"C3:D4"}]})
            ),
            [at("Raw", "C3:D4")]
        );
        // Only one array level, and only objects are searched.
        assert!(cells(json!({"sheet":"Raw","blocks":[[{"range":"A1"}],"B2",7,null]})).is_empty());
        assert_eq!(cells(json!({"sheet":"Raw","a":{"range":"A1"}})), []);
        // dest_* prefers dest_sheet. A copy's source is not a target.
        assert_eq!(
            cells(
                json!({"sheet":"Src","source_range":"A1:C9","dest_sheet":"Out","dest_range":"B4:K21"})
            ),
            [at("Out", "B4:K21")]
        );
        assert_eq!(
            cells(json!({"sheet":"Src","action":"copy","range":"A1:C3","dest_cell":"F1"})),
            [at("Src", "F1")]
        );
    }
    #[test]
    fn a_target_with_no_sheet_cannot_be_covered() {
        for input in [
            json!({"B3":1}),
            json!({"range":"A1"}),
            json!({"dest_range":"A1"}),
            json!({"blocks":[{"start_cell":"A1"}]}),
        ] {
            assert!(declared_cells(&input).is_err(), "{input}");
        }
    }
    #[test]
    fn garbage_is_not_a_target() {
        for input in [
            json!(null),
            json!("B3"),
            json!([{"range":"B3"}]),
            json!({"range":7,"start_cell":["A1"],"cell":null,"address":{"a":"A1"}}),
            json!({"range":"not a range","address":"A:A","start":"x!y!","target":"'"}),
            json!({"blocks":"A1","formats":{"range":"A1"},"steps":[1,"A1",[]]}),
            json!({"sheet":7,"range":"Raw!"}),
        ] {
            assert_eq!(declared_cells(&input).unwrap().len(), 0, "{input}");
        }
    }

    #[test]
    fn the_six_former_dashboard_cells_are_still_enforced() {
        let dir = turn(pins("直播看板"), json!(["直播看板!B3", "直播看板!E3"]));
        for (cell, ok) in [
            ("B3", true),
            ("E3", true),
            ("H3", false),
            ("K3", false),
            ("N3", false),
            ("P3", false),
        ] {
            let input = json!({"sheet":"直播看板", cell:"x"});
            assert_eq!(allowed(&dir, input), ok, "{cell}");
        }
        let all = json!({"sheet":"直播看板","B3":1,"E3":1,"H3":1,"K3":1,"N3":1,"P3":1});
        assert!(!allowed(&dir, all.clone()));
        let full = turn(
            pins("直播看板"),
            json!([
                "直播看板!B3",
                "直播看板!E3",
                "直播看板!H3",
                "直播看板!K3",
                "直播看板!N3",
                "直播看板!P3"
            ]),
        );
        assert!(allowed(&full, all));
        // The sheet was always required once a control was supplied.
        assert!(!allowed(&dir, json!({"B3":"x"})));
    }
    #[test]
    fn a_declared_range_covers_contained_cells_and_ranges_only() {
        let dir = turn(pins("Raw"), json!(["Raw!B2:D4"]));
        for (ok, input) in [
            (true, json!({"sheet":"Raw","start_cell":"B2"})),
            (true, json!({"sheet":"Raw","start_cell":"D4"})),
            (true, json!({"sheet":"Raw","range":"C3:D4"})),
            (true, json!({"sheet":"Raw","range":"B2:D4"})),
            (true, json!({"sheet":"Raw","C3":1,"D4":2})),
            (false, json!({"sheet":"Raw","start_cell":"A2"})),
            (false, json!({"sheet":"Raw","start_cell":"B5"})),
            (false, json!({"sheet":"Raw","range":"B2:E4"})),
            (false, json!({"sheet":"Raw","range":"A1:D4"})),
            (false, json!({"sheet":"Raw","range":"B2:D4","C3":1,"E5":2})),
        ] {
            assert_eq!(allowed(&dir, input.clone()), ok, "{input}");
        }
        // Another sheet with no pinned reference is the bridge's to judge.
        assert!(allowed(&dir, json!({"sheet":"Other","start_cell":"B2"})));
    }
    #[test]
    fn write_range_format_range_and_batches_are_checked() {
        let dir = turn(pins("Raw"), json!(["Raw!A1:C3", "raw!F1"]));
        assert!(allowed(
            &dir,
            json!({"sheet":"Raw","start_cell":"B2","values":[[1]]})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","start_cell":"B4","values":[[1]]})
        ));
        assert!(allowed(
            &dir,
            json!({"sheet":"Raw","range":"A1:C1","bold":true})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","range":"A1:C4","bold":true})
        ));
        assert!(allowed(
            &dir,
            json!({"sheet":"Raw","blocks":[{"start_cell":"A1","values":[[1]]},{"start_cell":"F1"}]})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","blocks":[{"start_cell":"A1"},{"start_cell":"G1"}]})
        ));
        assert!(allowed(
            &dir,
            json!({"sheet":"Raw","formats":[{"range":"A1:B2"},{"range":"C3"}]})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","formats":[{"range":"A1:B2"},{"range":"C3:D3"}]})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","steps":[{"action":"column_width","range":"D1:D2"}]})
        ));
        assert!(allowed(
            &dir,
            json!({"sheet":"Raw","steps":[{"action":"series_axis","chart":"c"}]})
        ));
    }
    #[test]
    fn qualified_quoted_and_case_folded_names_match() {
        let dir = turn(pins("Q3's 销售"), json!(["q3's 销售!A1:B2"]));
        assert!(allowed(&dir, json!({"range":"'Q3''s 销售'!B2"})));
        assert!(allowed(&dir, json!({"range":"'Q3''S 销售'!a1:b2"})));
        assert!(allowed(
            &dir,
            json!({"sheet":"Q3'S 销售","start_cell":"$A$1"})
        ));
        assert!(!allowed(&dir, json!({"range":"'Q3''s 销售'!C2"})));
        assert!(!allowed(
            &dir,
            json!({"sheet":"x","range":"'Q3''s 销售'!A3"})
        ));
        let quoted_plan = turn(pins("Raw"), json!(["'Raw'!B2"]));
        assert!(allowed(
            &quoted_plan,
            json!({"sheet":"RAW","start_cell":"b2"})
        ));
    }
    #[test]
    fn create_chart_style_destinations_use_the_destination_sheet() {
        let base = json!({"source_sheet":"Raw","source_range":"A1:C9","dest_sheet":"Raw","dest_range":"F2:K12"});
        assert!(!allowed(&turn(pins("Raw"), json!([])), base.clone()));
        assert!(allowed(&turn(pins("Raw"), json!(["Raw!F2:K12"])), base));
        // A fresh destination sheet is not pinned, and the source is never a target.
        let fresh = json!({"source_sheet":"Raw","source_range":"A1:C9","dest_sheet":"新报表","dest_range":"B4:K21"});
        assert!(allowed(&turn(pins("Raw"), json!([])), fresh));
    }
    #[test]
    fn a_copy_needs_only_its_destination_declared() {
        let dir = turn(pins("Raw"), json!(["Raw!H1"]));
        let copy = json!({"sheet":"Raw","action":"copy","range":"A1:C3","dest_cell":"H1"});
        assert!(allowed(&dir, copy));
        let far = json!({"sheet":"Raw","action":"copy","range":"A1:C3","dest_cell":"H9"});
        assert!(!allowed(&dir, far));
    }
    #[test]
    fn a_new_report_on_an_unpinned_sheet_is_left_to_the_bridge() {
        let dir = turn(pins("Raw"), json!([]));
        assert!(allowed(
            &dir,
            json!({"sheet":"新报表","blocks":[{"start_cell":"A1"}]})
        ));
        assert!(allowed(
            &dir,
            json!({"sheet":"新报表","formats":[{"range":"A1:E1"}]})
        ));
        assert!(!allowed(
            &dir,
            json!({"sheet":"Raw","blocks":[{"start_cell":"A1"}]})
        ));
        // References that name no sheet leave nothing to exempt.
        let blind = turn(json!([{}]), json!([]));
        assert!(!allowed(
            &blind,
            json!({"sheet":"新报表","start_cell":"A1"})
        ));
    }
    #[test]
    fn turns_without_references_are_unaffected() {
        for refs in [json!([]), json!(null)] {
            let dir = turn(refs, json!([]));
            assert!(allowed(
                &dir,
                json!({"sheet":"Raw","B3":1,"start_cell":"Z9"})
            ));
        }
        // Without a plan or a declared list the turn still fails closed, as before.
        let dir = turn(pins("Raw"), json!(null));
        assert!(!allowed(&dir, json!({"sheet":"Raw"})));
        let dir = turn(json!([]), json!(null));
        assert!(allowed(&dir, json!({"sheet":"Raw","B3":1})));
        fs::remove_file(dir.path().join("sidecar-plan.json")).unwrap();
        assert!(!allowed(&dir, json!({"sheet":"Raw"})));
    }
    #[test]
    fn garbage_input_never_blocks_a_declared_turn() {
        let dir = turn(pins("Raw"), json!([]));
        for input in [
            json!(null),
            json!("B3"),
            json!({"range":"x","blocks":[1,[2]]}),
            json!({"sheet":"Raw","steps":"A1"}),
        ] {
            assert!(allowed(&dir, input.clone()), "{input}");
        }
    }
    #[test]
    fn a_pending_scope_request_still_blocks_everything() {
        let dir = turn(pins("Raw"), json!(["Raw!A1"]));
        fs::write(dir.path().join("scope-request.json"), "{not json").unwrap();
        assert!(!allowed(&dir, json!({"sheet":"Raw","start_cell":"A1"})));
    }
}
