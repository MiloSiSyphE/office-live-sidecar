use std::{mem::size_of, ptr::null};
use windows_sys::Win32::{
    Foundation::HWND,
    System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED},
    UI::Controls::Dialogs::*,
};

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn label<'a>(english: bool, zh: &'a str, en: &'a str) -> &'a str {
    if english {
        en
    } else {
        zh
    }
}

fn pptx_filter(english: bool) -> &'static str {
    label(
        english,
        "PowerPoint 演示文稿 (*.pptx)\0*.pptx\0",
        "PowerPoint presentation (*.pptx)\0*.pptx\0",
    )
}

// Called in its own thread. The main UI keeps pumping messages for the dialog owner.
pub fn choose(owner: isize, kind: &str, english: bool) -> Result<Option<String>, String> {
    let tr = |zh, en| label(english, zh, en);
    let (ext, filter, basename) = match kind {
        "xlsx" => (
            "xlsx",
            tr(
                "Excel 工作簿 (*.xlsx)\0*.xlsx\0",
                "Excel workbook (*.xlsx)\0*.xlsx\0",
            ),
            "",
        ),
        "pptx" => ("pptx", pptx_filter(english), ""),
        "template" => (
            "pptx",
            tr(
                "PowerPoint 模板或演示文稿 (*.potx, *.pptx)\0*.potx;*.pptx\0",
                "PowerPoint template or presentation (*.potx, *.pptx)\0*.potx;*.pptx\0",
            ),
            "",
        ),
        "image" => (
            "png",
            tr(
                "图片 (*.png, *.jpg, *.jpeg)\0*.png;*.jpg;*.jpeg\0",
                "Image (*.png, *.jpg, *.jpeg)\0*.png;*.jpg;*.jpeg\0",
            ),
            "",
        ),
        "save_pptx" => (
            "pptx",
            pptx_filter(english),
            tr("演示文稿副本.pptx", "Presentation copy.pptx"),
        ),
        "save_pdf" => (
            "pdf",
            "PDF (*.pdf)\0*.pdf\0",
            tr("演示文稿.pdf", "Presentation.pdf"),
        ),
        "save_zip" => ("zip", "ZIP (*.zip)\0*.zip\0", "PowerPoint-Live-Logs.zip"),
        _ => return Err("不支持的文件类型".into()),
    };
    let save = !basename.is_empty();
    let mut buf = vec![0u16; 32768];
    for (unit, dst) in basename.encode_utf16().zip(buf.iter_mut()) {
        *dst = unit;
    }
    let filter = wide(filter);
    let default_ext = wide(ext);
    let title = wide(if save {
        tr("导出到新文件，请使用未占用的文件名", "Export to a new file")
    } else {
        tr("选择文件", "Choose a file")
    });
    let mut ofn = OPENFILENAMEW {
        hwndOwner: owner as HWND,
        lStructSize: size_of::<OPENFILENAMEW>() as u32,
        lpstrFilter: filter.as_ptr(),
        nFilterIndex: 1,
        lpstrFile: buf.as_mut_ptr(),
        nMaxFile: buf.len() as u32,
        lpstrDefExt: default_ext.as_ptr(),
        lpstrTitle: title.as_ptr(),
        Flags: OFN_EXPLORER
            | OFN_NOCHANGEDIR
            | OFN_PATHMUSTEXIST
            | OFN_HIDEREADONLY
            | OFN_DONTADDTORECENT
            | if save { 0 } else { OFN_FILEMUSTEXIST },
        ..Default::default()
    };
    // SAFETY: pointers to the filter, path buffer and extension stay live until
    // the modal API returns. CoUninitialize is paired on the same thread.
    let (ok, error) = unsafe {
        let initialized = CoInitializeEx(null(), COINIT_APARTMENTTHREADED as u32);
        let ok = if save {
            GetSaveFileNameW(&mut ofn)
        } else {
            GetOpenFileNameW(&mut ofn)
        };
        let error = CommDlgExtendedError();
        if initialized >= 0 {
            CoUninitialize();
        }
        (ok, error)
    };
    if ok == 0 {
        return if error == 0 {
            Ok(None)
        } else {
            Err(format!("文件对话框错误 0x{error:X}"))
        };
    }
    let end = buf.iter().position(|&i| i == 0).unwrap_or(buf.len());
    let path = String::from_utf16(&buf[..end]).map_err(|_| "文件路径编码无效")?;
    let extension = std::path::Path::new(&path)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    if extension != ext
        && !(kind == "template" && extension == "potx")
        && !(kind == "image" && matches!(extension.as_str(), "jpg" | "jpeg"))
    {
        return Err("请使用所选格式的文件扩展名。".into());
    }
    if save && std::path::Path::new(&path).exists() {
        return Err("文件已存在。请使用新文件名。".into());
    }
    Ok(Some(path))
}

const MANY_LIMIT: usize = 5;

// An OFN_EXPLORER multi-select buffer is `dir\0name\0name\0\0`. One pick is a single full path.
fn split_multi(buf: &[u16]) -> Result<Vec<String>, String> {
    let mut parts = Vec::new();
    for part in buf
        .split(|&unit| unit == 0)
        .take_while(|part| !part.is_empty())
    {
        parts.push(String::from_utf16(part).map_err(|_| "文件路径编码无效")?);
    }
    Ok(match parts.split_first() {
        Some((dir, names)) if !names.is_empty() => names
            .iter()
            .map(|name| format!("{}\\{}", dir.trim_end_matches('\\'), name))
            .collect(),
        _ => parts,
    })
}

// Same threading contract as `choose`. Returns an empty list when the user cancels.
pub fn choose_many(owner: isize, kind: &str, english: bool) -> Result<Vec<String>, String> {
    if kind != "pptx_multi" {
        return Err("不支持的文件类型".into());
    }
    let mut buf = vec![0u16; 65536];
    let filter = wide(pptx_filter(english));
    let default_ext = wide("pptx");
    let title = wide(label(
        english,
        "选择参考文稿（最多 5 份）",
        "Choose up to five reference decks",
    ));
    let mut ofn = OPENFILENAMEW {
        hwndOwner: owner as HWND,
        lStructSize: size_of::<OPENFILENAMEW>() as u32,
        lpstrFilter: filter.as_ptr(),
        nFilterIndex: 1,
        lpstrFile: buf.as_mut_ptr(),
        nMaxFile: buf.len() as u32,
        lpstrDefExt: default_ext.as_ptr(),
        lpstrTitle: title.as_ptr(),
        Flags: OFN_EXPLORER
            | OFN_ALLOWMULTISELECT
            | OFN_NOCHANGEDIR
            | OFN_PATHMUSTEXIST
            | OFN_FILEMUSTEXIST
            | OFN_HIDEREADONLY
            | OFN_DONTADDTORECENT,
        ..Default::default()
    };
    // SAFETY: as in `choose`, every pointer outlives the modal call and COM init is paired.
    let (ok, error) = unsafe {
        let initialized = CoInitializeEx(null(), COINIT_APARTMENTTHREADED as u32);
        let ok = GetOpenFileNameW(&mut ofn);
        let error = CommDlgExtendedError();
        if initialized >= 0 {
            CoUninitialize();
        }
        (ok, error)
    };
    if ok == 0 {
        return match error {
            0 => Ok(Vec::new()),
            FNERR_BUFFERTOOSMALL => Err("选择的文件过多或路径过长，请减少后重试。".into()),
            _ => Err(format!("文件对话框错误 0x{error:X}")),
        };
    }
    let paths = split_multi(&buf)?;
    if paths.len() > MANY_LIMIT {
        return Err(format!("最多选择 {MANY_LIMIT} 份文件。"));
    }
    let pptx = |path: &String| {
        std::path::Path::new(path)
            .extension()
            .and_then(|e| e.to_str())
            .is_some_and(|e| e.eq_ignore_ascii_case("pptx"))
    };
    if !paths.iter().all(pptx) {
        return Err("请使用所选格式的文件扩展名。".into());
    }
    Ok(paths)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn units(s: &str) -> Vec<u16> {
        let mut v: Vec<u16> = s.replace('|', "\0").encode_utf16().collect();
        v.resize(v.len() + 8, 0);
        v
    }

    #[test]
    fn multi_select_joins_directory_and_names() {
        let got = split_multi(&units("C:\\参考 稿|甲.pptx|b.pptx||")).unwrap();
        assert_eq!(got, ["C:\\参考 稿\\甲.pptx", "C:\\参考 稿\\b.pptx"]);
        assert_eq!(
            split_multi(&units("C:\\|a.pptx|b.pptx||")).unwrap(),
            ["C:\\a.pptx", "C:\\b.pptx"]
        );
    }

    #[test]
    fn single_pick_is_already_a_full_path() {
        assert_eq!(
            split_multi(&units("D:\\x\\a.pptx||")).unwrap(),
            ["D:\\x\\a.pptx"]
        );
        assert!(split_multi(&units("")).unwrap().is_empty());
    }
}
