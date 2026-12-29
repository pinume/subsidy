use calamine::{Data, DataType, Reader, open_workbook_auto};
use rust_decimal::Decimal;
use rust_decimal::prelude::FromPrimitive;
use std::collections::HashMap;
use std::path::Path;

/// Read all rows from the first sheet of an Excel file along with the 1-based Excel row
/// number of `rows[0]` (accounting for leading blank rows via `Range::start()`).
pub(crate) fn read_sheet_rows_with_start(path: &Path) -> Result<(Vec<Vec<Data>>, u32), String> {
    let mut workbook =
        open_workbook_auto(path).map_err(|e| format!("打开文件 {:?} 失败: {}", path, e))?;
    let sheet_names = workbook.sheet_names();
    if sheet_names.is_empty() {
        return Err(format!("文件 {:?} 中未找到任何工作表", path));
    }
    let range = workbook
        .worksheet_range(&sheet_names[0])
        .map_err(|e| format!("读取工作表 {} 失败: {}", sheet_names[0], e))?;

    let first_row = range.start().map_or(1, |(r, _)| r + 1);
    let rows: Vec<Vec<Data>> = range.rows().map(|r| r.to_vec()).collect();
    if rows.first().is_none_or(Vec::is_empty) {
        return Err(format!("文件 {:?} 的首个工作表为空", path));
    }
    #[cfg(test)]
    READ_PATHS.with(|paths| paths.borrow_mut().push(path.to_path_buf()));
    Ok((rows, first_row))
}

/// Read all rows from the first sheet of an Excel file.
#[cfg(test)]
pub(crate) fn read_sheet_rows(path: &Path) -> Result<Vec<Vec<Data>>, String> {
    read_sheet_rows_with_start(path).map(|(rows, _)| rows)
}

#[cfg(test)]
thread_local! {
    static READ_PATHS: std::cell::RefCell<Vec<std::path::PathBuf>> = const { std::cell::RefCell::new(Vec::new()) };
}

#[cfg(test)]
pub(crate) fn take_read_paths() -> Vec<std::path::PathBuf> {
    READ_PATHS.with(|paths| std::mem::take(&mut *paths.borrow_mut()))
}

/// Dynamic header mapper for finding columns by name or alias.
#[derive(Debug, Clone)]
pub(crate) struct HeaderMap {
    // column name (lowercase) -> list of 0-based column indices
    map: HashMap<String, Vec<usize>>,
}

impl HeaderMap {
    pub fn from_header_row(row: &[Data]) -> Self {
        let mut map: HashMap<String, Vec<usize>> = HashMap::new();
        for (idx, cell) in row.iter().enumerate() {
            let name = cell.to_string().trim().to_string();
            if !name.is_empty() {
                map.entry(name.to_lowercase()).or_default().push(idx);
            }
        }
        Self { map }
    }

    /// Find single column index by exact name or aliases
    pub fn find(&self, names: &[&str]) -> Option<usize> {
        for name in names {
            let key = name.trim().to_lowercase();
            if let Some(first) = self.map.get(&key).and_then(|ids| ids.first().copied()) {
                return Some(first);
            }
        }
        None
    }

    /// Find N-th occurrence of a column name (1-based occurrence)
    pub fn find_occurrence(&self, name: &str, occurrence: usize) -> Option<usize> {
        let key = name.trim().to_lowercase();
        self.map
            .get(&key)
            .and_then(|ids| ids.get(occurrence.checked_sub(1)?).copied())
    }

    /// Require a column name, returning error if not found
    pub fn require(&self, name: &str, file_label: &str) -> Result<usize, String> {
        self.find(&[name])
            .ok_or_else(|| format!("{}: 缺少必要列 [{}]", file_label, name))
    }
}

/// Extract unique non-empty merchant code from rows, ensuring consistency across data rows
pub(crate) fn extract_unique_merchant_code(
    rows: &[Vec<Data>],
    header: &HeaderMap,
    file_label: &str,
) -> Result<String, String> {
    if rows.len() < 2 {
        return Err(format!("{}: 数据为空", file_label));
    }
    let mch_idx = header.require("商户号", file_label)?;

    let mut found_code = None;
    for (r_idx, row) in rows.iter().enumerate().skip(1) {
        if mch_idx < row.len() {
            let code = cell_to_string(&row[mch_idx]);
            if !code.is_empty() {
                match &found_code {
                    None => found_code = Some(code),
                    Some(first) if first != &code => {
                        return Err(format!(
                            "{}: 第 {} 行商户号 '{}' 与首个商户号 '{}' 不一致，存在歧义",
                            file_label,
                            r_idx + 1,
                            code,
                            first
                        ));
                    }
                    _ => {}
                }
            }
        }
    }
    found_code.ok_or_else(|| format!("{}: 未找到任何有效商户号", file_label))
}

/// Convert calamine cell data to String without trimming string cells (§5.1.1 保留商品字段等文本原始空格用)。
pub(crate) fn cell_to_raw_string(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::String(s) => s.clone(),
        other => cell_to_string(other),
    }
}

/// Convert calamine cell data to clean String
pub(crate) fn cell_to_string(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::String(s) => s.trim().to_string(),
        Data::Float(f) => {
            if f.fract() == 0.0 && *f >= i64::MIN as f64 && *f < i64::MAX as f64 {
                format!("{}", *f as i64)
            } else {
                format!("{}", f)
            }
        }
        Data::Int(i) => format!("{}", i),
        Data::Bool(b) => format!("{}", b),
        Data::DateTime(dt) => {
            if let Some(chrono_dt) = cell.as_datetime() {
                chrono_dt.format("%Y-%m-%d %H:%M:%S").to_string()
            } else {
                format!("{}", dt)
            }
        }
        Data::DateTimeIso(s) => s.clone(),
        Data::DurationIso(s) => s.clone(),
        Data::Error(e) => format!("#ERR:{:?}", e),
    }
}

/// Convert calamine cell data to Decimal for high precision money calculation
///
/// 浮点单元格使用`Decimal::from_f64`（与清洗层一致），不用`from_f64_retain`：后者保留
/// 二进制尾差，会使理论为零的累计值通不过`is_zero()`。`from_f64`按约15位有效数字规整，
/// 超过该精度的数值会被舍弃。
pub(crate) fn cell_to_decimal(cell: &Data) -> Option<Decimal> {
    match cell {
        Data::Empty => None,
        Data::Int(i) => Some(Decimal::from(*i)),
        Data::Float(f) => Decimal::from_f64(*f),
        // 不删除逗号：源值“3000,00”以逗号作小数点，删除后会放大100倍。
        Data::String(s) => Decimal::from_str_exact(s.trim()).ok(),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cell_to_string_does_not_saturate_two_pow_63() {
        let two_pow_63 = 9_223_372_036_854_775_808.0_f64;
        let rendered = cell_to_string(&Data::Float(two_pow_63));
        assert_ne!(rendered, i64::MAX.to_string());
        assert_eq!(rendered, format!("{two_pow_63}"));
        assert_eq!(
            cell_to_string(&Data::Float(i64::MIN as f64)),
            i64::MIN.to_string()
        );
    }

    #[test]
    fn extract_unique_merchant_code_checks_empty_missing_blank_and_conflicts() {
        let s = |text: &str| Data::String(text.into());
        let rows = vec![vec![s("商户号")]];
        let h = HeaderMap::from_header_row(&rows[0]);
        assert!(
            extract_unique_merchant_code(&rows, &h, "test.xlsx")
                .unwrap_err()
                .contains("数据为空")
        );

        let no_col = vec![vec![s("其他")], vec![s("1")]];
        assert!(
            extract_unique_merchant_code(&no_col, &HeaderMap::from_header_row(&no_col[0]), "t")
                .unwrap_err()
                .contains("缺少必要列 [商户号]")
        );

        let blanks = vec![vec![s("商户号")], vec![Data::Empty], vec![s("   ")]];
        assert!(
            extract_unique_merchant_code(&blanks, &HeaderMap::from_header_row(&blanks[0]), "t")
                .unwrap_err()
                .contains("未找到任何有效商户号")
        );

        let conflict = vec![vec![s("商户号")], vec![s("M1")], vec![s("M2")]];
        assert!(
            extract_unique_merchant_code(&conflict, &HeaderMap::from_header_row(&conflict[0]), "t")
                .unwrap_err()
                .contains("不一致，存在歧义")
        );

        let ok = vec![vec![s("商户号")], vec![s("")], vec![s("M1")], vec![s("M1")]];
        assert_eq!(
            extract_unique_merchant_code(&ok, &HeaderMap::from_header_row(&ok[0]), "t").unwrap(),
            "M1"
        );
    }
}
