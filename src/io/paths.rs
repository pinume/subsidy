use std::collections::{HashMap, HashSet};
use std::path::{Component, Path, PathBuf};

use crate::model::ProcessError;

pub(crate) const DETAIL_DIR: &str = "国补明细";
pub(crate) const REPORT_DIR: &str = "国补报表";

/// 去除首尾空白，并在结果首尾为成对单引号或双引号时去除该对引号。
fn normalize_raw_path(raw: &str) -> String {
    let trimmed = raw.trim();
    let unquoted = trimmed
        .strip_prefix('"')
        .and_then(|s| s.strip_suffix('"'))
        .or_else(|| {
            trimmed
                .strip_prefix('\'')
                .and_then(|s| s.strip_suffix('\''))
        })
        .unwrap_or(trimmed);
    unquoted.trim().to_string()
}

fn to_absolute_path(path: &Path) -> Result<PathBuf, ProcessError> {
    if path.is_absolute() {
        Ok(path.to_path_buf())
    } else {
        Ok(std::env::current_dir()?.join(path))
    }
}

/// 解析用户输入的源文件夹路径：去首尾空白与成对引号，相对路径以当前工作目录为基准
/// 解析为绝对路径，并确认该路径存在、是文件夹且可读取。
pub fn resolve_input_dir(raw: &str) -> Result<PathBuf, ProcessError> {
    let normalized = normalize_raw_path(raw);
    if normalized.is_empty() {
        return Err(ProcessError::InvalidPath {
            path: PathBuf::new(),
            reason: "路径为空".to_string(),
        });
    }

    let absolute = to_absolute_path(Path::new(&normalized))?;

    if !absolute.exists() {
        return Err(ProcessError::InvalidPath {
            path: absolute,
            reason: "路径不存在".to_string(),
        });
    }
    if !absolute.is_dir() {
        return Err(ProcessError::InvalidPath {
            path: absolute,
            reason: "不是文件夹".to_string(),
        });
    }
    std::fs::read_dir(&absolute).map_err(|source| ProcessError::InvalidPath {
        path: absolute.clone(),
        reason: format!("不可读取：{source}"),
    })?;

    validate_output_dir(&absolute)?;
    Ok(absolute)
}

pub(crate) fn excel_stem(name: &str) -> Option<&str> {
    let (stem, extension) = name.rsplit_once('.')?;
    (extension.eq_ignore_ascii_case("xlsx") || extension.eq_ignore_ascii_case("xls"))
        .then_some(stem)
}

fn is_xlsx_name(name: &str) -> bool {
    name.rsplit_once('.')
        .is_some_and(|(_, extension)| extension.eq_ignore_ascii_case("xlsx"))
}

pub(crate) fn find_excel_file(dir: &Path, stem: &str) -> Result<PathBuf, ProcessError> {
    list_excel_files(dir)?
        .into_iter()
        .find(|path| {
            path.file_name()
                .and_then(|name| name.to_str())
                .and_then(excel_stem)
                == Some(stem)
        })
        .ok_or_else(|| ProcessError::NoInput {
            pattern: format!("{stem}.xlsx 或 {stem}.xls"),
        })
}

/// 在输入目录直接查找可选 CSV 文件（不区分 `.csv` 扩展名大小写）；不存在时返回 `Ok(None)`，
/// 存在同主名大小写重复文件时返回结构异常。
pub(crate) fn find_optional_csv_file(
    dir: &Path,
    stem: &str,
) -> Result<Option<PathBuf>, ProcessError> {
    let mut matches: Vec<(String, PathBuf)> = Vec::new();
    for entry in std::fs::read_dir(dir)? {
        #[cfg(test)]
        super::publisher::fault("directory-entry")?;
        let path = entry?.path();
        let Some(name) = path.file_name().and_then(|n| n.to_str()) else {
            continue;
        };
        if name.starts_with("~$") || !path.is_file() {
            continue;
        }
        let Some((file_stem, ext)) = name.rsplit_once('.') else {
            continue;
        };
        if file_stem == stem && ext.eq_ignore_ascii_case("csv") {
            matches.push((name.to_string(), path));
        }
    }
    matches.sort_by(|a, b| a.0.cmp(&b.0));
    if matches.len() > 1 {
        return Err(ProcessError::Structure {
            file: matches[1].0.clone(),
            sheet: String::new(),
            detail: format!(
                "存在同主名同格式的大小写重复文件：{} 与 {}",
                matches[0].0, matches[1].0
            ),
        });
    }
    Ok(matches.into_iter().next().map(|(_, path)| path))
}

struct ExcelEntry {
    stem: String,
    is_xlsx: bool,
    name: String,
    path: PathBuf,
}

/// 列出输入目录直接包含的 Excel 文件，排除临时文件，同名时优先取 .xlsx（不区分扩展名大小写）；
/// 大小写敏感文件系统上同主名同格式存在多个大小写变体（如 `foo.xlsx` 与 `foo.XLSX`）时报结构异常。
pub(crate) fn list_excel_files(dir: &Path) -> Result<Vec<PathBuf>, ProcessError> {
    let mut entries = Vec::new();
    let mut xlsx_stems = HashSet::new();
    for entry in std::fs::read_dir(dir)? {
        #[cfg(test)]
        super::publisher::fault("directory-entry")?;
        let path = entry?.path();
        let Some(name) = path.file_name().and_then(|n| n.to_str()) else {
            continue;
        };
        if name.starts_with("~$") || !path.is_file() {
            continue;
        }
        let Some(stem) = excel_stem(name) else {
            continue;
        };
        let is_xlsx = is_xlsx_name(name);
        if is_xlsx {
            xlsx_stems.insert(stem.to_string());
        }
        entries.push(ExcelEntry {
            stem: stem.to_string(),
            is_xlsx,
            name: name.to_string(),
            path,
        });
    }
    entries.sort_by(|a, b| a.name.cmp(&b.name));
    let mut seen_by_stem: HashMap<String, String> = HashMap::new();
    let mut files = Vec::new();
    for entry in entries {
        if !entry.is_xlsx && xlsx_stems.contains(&entry.stem) {
            continue;
        }
        if let Some(first) = seen_by_stem.insert(entry.stem, entry.name.clone()) {
            return Err(ProcessError::Structure {
                file: entry.name.clone(),
                sheet: String::new(),
                detail: format!(
                    "存在同主名同格式的大小写重复文件：{first} 与 {}",
                    entry.name
                ),
            });
        }
        files.push(entry.path);
    }
    Ok(files)
}

/// 计算源目录的父目录：相对路径补齐工作目录，末尾为 `.` 或 `..` 时按真实目录归约，
/// 避免 `Path::parent()` 词法弹出导致输出目录落回源目录或单段路径无法 `canonicalize("")`。
pub(crate) fn sibling_output_dir(input_dir: &Path, folder: &str) -> Result<PathBuf, ProcessError> {
    let absolute = to_absolute_path(input_dir)?;
    let normalized = match absolute.components().next_back() {
        Some(Component::CurDir | Component::ParentDir) => std::fs::canonicalize(&absolute)?,
        _ => absolute,
    };
    let parent = normalized
        .parent()
        .ok_or_else(|| ProcessError::InvalidPath {
            path: input_dir.to_path_buf(),
            reason: "无法确定父目录".to_string(),
        })?;
    Ok(parent.join(folder))
}

/// 在创建输出目录前比较真实路径，避免覆盖源数据（包括符号链接）。
pub fn validate_output_dir(input_dir: &Path) -> Result<(), ProcessError> {
    let input = std::fs::canonicalize(input_dir)?;
    let cleaned = sibling_output_dir(input_dir, DETAIL_DIR)?;
    let reports = sibling_output_dir(input_dir, REPORT_DIR)?;
    let real_cleaned = resolve_output_dir(&cleaned)?;
    let real_reports = resolve_output_dir(&reports)?;
    for (output, real_output) in [(&cleaned, &real_cleaned), (&reports, &real_reports)] {
        if real_output.starts_with(&input) || input.starts_with(real_output) {
            return Err(ProcessError::InvalidPath {
                path: output.clone(),
                reason: "输出目录与源目录重叠，拒绝处理以保护源数据".to_string(),
            });
        }
    }
    if real_cleaned.starts_with(&real_reports) || real_reports.starts_with(&real_cleaned) {
        return Err(ProcessError::InvalidPath {
            path: reports,
            reason: "两个输出目录重叠，拒绝处理以保护源数据".to_string(),
        });
    }
    Ok(())
}

fn resolve_output_dir(output: &Path) -> Result<PathBuf, ProcessError> {
    let real_output = match std::fs::canonicalize(output) {
        Ok(path) => path,
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => {
            // 已存在但失效的符号链接不能按普通待创建目录处理。
            if std::fs::symlink_metadata(output).is_ok() {
                return Err(error.into());
            }
            std::fs::canonicalize(output.parent().expect("output has parent"))?
                .join(output.file_name().expect("output has filename"))
        }
        Err(error) => return Err(error.into()),
    };
    if real_output.exists() && !real_output.is_dir() {
        return Err(ProcessError::InvalidPath {
            path: output.to_path_buf(),
            reason: "输出路径不是文件夹".to_string(),
        });
    }
    Ok(real_output)
}

/// 计算并确保`输入目录`的父目录下的`输出目录`（`国补明细/`）存在。
pub fn ensure_output_dir(input_dir: &Path) -> Result<PathBuf, ProcessError> {
    let output_dir = sibling_output_dir(input_dir, DETAIL_DIR)?;
    validate_output_dir(input_dir)?;
    std::fs::create_dir_all(&output_dir)?;
    Ok(output_dir)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::test_support::unique_temp_path;

    fn scratch_dir(label: &str) -> PathBuf {
        let dir = unique_temp_path(&format!("paths-test-{label}"));
        std::fs::create_dir_all(&dir).unwrap();
        dir
    }

    #[test]
    fn normalize_trims_whitespace() {
        assert_eq!(normalize_raw_path("  /a/b  "), "/a/b");
    }

    #[test]
    fn normalize_strips_matching_single_quotes() {
        assert_eq!(normalize_raw_path("'/a/b'"), "/a/b");
    }

    #[test]
    fn normalize_strips_matching_double_quotes() {
        assert_eq!(normalize_raw_path("  \"/a/b\"  "), "/a/b");
    }

    #[test]
    fn normalize_keeps_unmatched_quote() {
        assert_eq!(normalize_raw_path("'/a/b"), "'/a/b");
    }

    #[test]
    fn resolve_input_dir_rejects_empty_input() {
        let error = resolve_input_dir("   ").unwrap_err();
        assert!(matches!(error, ProcessError::InvalidPath { .. }));
    }

    #[test]
    fn resolve_input_dir_rejects_missing_path() {
        let dir = scratch_dir("missing-base");
        let missing = dir.join("does-not-exist");
        let error = resolve_input_dir(missing.to_str().unwrap()).unwrap_err();
        assert!(matches!(error, ProcessError::InvalidPath { .. }));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn resolve_input_dir_rejects_file_path() {
        let dir = scratch_dir("file-not-dir");
        let file = dir.join("file.txt");
        std::fs::write(&file, b"x").unwrap();
        let error = resolve_input_dir(file.to_str().unwrap()).unwrap_err();
        assert!(matches!(error, ProcessError::InvalidPath { .. }));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn resolve_input_dir_accepts_quoted_absolute_dir() {
        let dir = scratch_dir("ok-dir");
        let quoted = format!("  \"{}\"  ", dir.display());
        let resolved = resolve_input_dir(&quoted).unwrap();
        assert_eq!(resolved, dir);
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn excel_discovery_accepts_both_formats_and_prefers_xlsx() {
        let dir = scratch_dir("list-excel");
        std::fs::write(dir.join("发票_20260914.xlsx"), b"x").unwrap();
        std::fs::write(dir.join("~$发票_20260914.xlsx"), b"x").unwrap();
        std::fs::write(dir.join("说明.txt"), b"x").unwrap();
        std::fs::create_dir(dir.join("子目录.xlsx")).unwrap();

        std::fs::write(dir.join("发票_20260914.xls"), b"x").unwrap();
        std::fs::write(dir.join("发票_20260915.xls"), b"x").unwrap();
        std::fs::write(dir.join("~$发票_20260915.xls"), b"x").unwrap();
        std::fs::write(dir.join("收款单统计.XLS"), b"x").unwrap();
        std::fs::write(dir.join("发票_20260916.XLSX"), b"x").unwrap();
        std::fs::write(dir.join("发票_20260916.xls"), b"x").unwrap();

        let mut files: Vec<String> = list_excel_files(&dir)
            .unwrap()
            .into_iter()
            .map(|p| p.file_name().unwrap().to_string_lossy().into_owned())
            .collect();
        files.sort();

        assert_eq!(
            files,
            [
                "发票_20260914.xlsx",
                "发票_20260915.xls",
                "发票_20260916.XLSX",
                "收款单统计.XLS",
            ]
        );
        assert_eq!(
            find_excel_file(&dir, "发票_20260914").unwrap(),
            dir.join("发票_20260914.xlsx")
        );
        assert_eq!(
            find_excel_file(&dir, "发票_20260915").unwrap(),
            dir.join("发票_20260915.xls")
        );
        assert_eq!(
            find_excel_file(&dir, "发票_20260916").unwrap(),
            dir.join("发票_20260916.XLSX")
        );
        assert_eq!(
            find_excel_file(&dir, "收款单统计").unwrap(),
            dir.join("收款单统计.XLS")
        );
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn rejects_same_stem_duplicate_case_extensions() {
        for pair in [
            ("收款单统计.xlsx", "收款单统计.XLSX"),
            ("收款单统计.xls", "收款单统计.XLS"),
        ] {
            let dir = scratch_dir("dup-case-ext");
            std::fs::write(dir.join(pair.0), b"x").unwrap();
            std::fs::write(dir.join(pair.1), b"x").unwrap();
            let error = find_excel_file(&dir, "收款单统计").unwrap_err();
            assert!(matches!(error, ProcessError::Structure { .. }), "{error}");
            assert!(error.to_string().contains("大小写重复"), "{error}");
            std::fs::remove_dir_all(&dir).unwrap();
        }
    }

    #[test]
    fn resolves_parent_dir_when_input_ends_with_dotdot() {
        let base = scratch_dir("dotdot-base");
        let raw = base.join("raw");
        let sub = raw.join("sub");
        std::fs::create_dir_all(&sub).unwrap();
        let dotdot = sub.join("..");

        assert!(resolve_input_dir(dotdot.to_str().unwrap()).is_ok());
        assert_eq!(
            ensure_output_dir(&dotdot).unwrap(),
            std::fs::canonicalize(&base).unwrap().join(DETAIL_DIR)
        );
        std::fs::remove_dir_all(&base).unwrap();
    }

    #[test]
    fn ensure_output_dir_creates_sibling_output_folder() {
        let base = scratch_dir("output-base");
        let input_dir = base.join("源数据");
        std::fs::create_dir_all(&input_dir).unwrap();

        let output_dir = ensure_output_dir(&input_dir).unwrap();

        assert_eq!(output_dir, base.join("国补明细"));
        assert!(output_dir.is_dir());
        std::fs::remove_dir_all(&base).unwrap();
    }
    #[test]
    fn rejects_source_output_overlap_before_creation() {
        let base = scratch_dir("overlap");
        let input = base.join("国补明细");
        std::fs::create_dir(&input).unwrap();
        std::fs::write(input.join("source.xlsx"), b"source").unwrap();
        assert!(
            resolve_input_dir(input.to_str().unwrap())
                .unwrap_err()
                .to_string()
                .contains("保护源数据")
        );
        assert!(ensure_output_dir(&input).is_err());
        assert_eq!(std::fs::read(input.join("source.xlsx")).unwrap(), b"source");
        std::fs::remove_dir_all(base).unwrap();
    }

    #[cfg(unix)]
    #[test]
    fn rejects_output_symlink_into_source_and_source_alias() {
        let base = scratch_dir("symlink");
        let input = base.join("input");
        std::fs::create_dir(&input).unwrap();
        std::os::unix::fs::symlink(input.join("nested"), base.join("国补明细")).unwrap();
        assert!(ensure_output_dir(&input).is_err());
        assert!(!input.join("nested").exists());
        std::fs::create_dir(input.join("nested")).unwrap();
        assert!(resolve_input_dir(input.to_str().unwrap()).is_err());
        std::fs::remove_file(base.join("国补明细")).unwrap();
        std::os::unix::fs::symlink(&input, base.join("国补明细")).unwrap();
        assert!(resolve_input_dir(input.to_str().unwrap()).is_err());
        assert!(resolve_input_dir(base.join("国补明细").to_str().unwrap()).is_err());
        std::fs::remove_dir_all(base).unwrap();
    }

    #[test]
    fn optional_csv_discovery_handles_absent_uppercase_and_duplicate_case() {
        let dir = scratch_dir("optional-csv");
        assert_eq!(find_optional_csv_file(&dir, "参考号修正").unwrap(), None);

        std::fs::write(dir.join("参考号修正.CSV"), b"a,b\n").unwrap();
        assert_eq!(
            find_optional_csv_file(&dir, "参考号修正").unwrap(),
            Some(dir.join("参考号修正.CSV"))
        );

        #[cfg(unix)]
        {
            std::fs::write(dir.join("参考号修正.csv"), b"a,b\n").unwrap();
            let error = find_optional_csv_file(&dir, "参考号修正").unwrap_err();
            assert!(matches!(error, ProcessError::Structure { .. }), "{error}");
        }
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn directory_entry_error_is_propagated() {
        let dir = scratch_dir("directory-error");
        std::fs::write(dir.join("source.xlsx"), b"source").unwrap();
        super::super::publisher::inject(&[("directory-entry", false)]);
        assert!(
            list_excel_files(&dir)
                .unwrap_err()
                .to_string()
                .contains("directory-entry")
        );
        assert_eq!(list_excel_files(&dir).unwrap().len(), 1);
        std::fs::remove_dir_all(dir).unwrap();
    }
}
