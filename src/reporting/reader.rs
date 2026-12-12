use calamine::{Data, DataType, Reader, open_workbook_auto};
use quick_xml::Reader as XmlReader;
use quick_xml::events::Event;
use rust_decimal::Decimal;
use rust_decimal::prelude::FromPrimitive;
use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::BufReader;
use std::path::Path;
use zip::ZipArchive;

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

/// Resolve the zip entry path of the workbook's first sheet via `xl/workbook.xml` and
/// `xl/_rels/workbook.xml.rels`, falling back to `xl/worksheets/sheet1.xml` if absent.
fn first_sheet_zip_path(zip: &mut ZipArchive<BufReader<File>>) -> String {
    let fallback = "xl/worksheets/sheet1.xml".to_string();
    let first_rid = {
        let Ok(mut wb_file) = zip.by_name("xl/workbook.xml") else {
            return fallback;
        };
        let mut buf = Vec::new();
        let mut reader = XmlReader::from_reader(BufReader::new(&mut wb_file));
        let mut found = None;
        loop {
            match reader.read_event_into(&mut buf) {
                Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e))
                    if e.local_name().as_ref() == b"sheet" =>
                {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"id" {
                            found = Some(String::from_utf8_lossy(&attr.value).into_owned());
                            break;
                        }
                    }
                    break;
                }
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
            buf.clear();
        }
        found
    };
    let Some(rid) = first_rid else {
        return fallback;
    };
    let Ok(mut rels_file) = zip.by_name("xl/_rels/workbook.xml.rels") else {
        return fallback;
    };
    let mut buf = Vec::new();
    let mut reader = XmlReader::from_reader(BufReader::new(&mut rels_file));
    loop {
        match reader.read_event_into(&mut buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e))
                if e.local_name().as_ref() == b"Relationship" =>
            {
                let mut id = None;
                let mut target = None;
                for attr in e.attributes().flatten() {
                    match attr.key.local_name().as_ref() {
                        b"Id" => id = Some(String::from_utf8_lossy(&attr.value).into_owned()),
                        b"Target" => {
                            target = Some(String::from_utf8_lossy(&attr.value).into_owned())
                        }
                        _ => {}
                    }
                }
                if id.as_deref() == Some(rid.as_str())
                    && let Some(target) = target
                {
                    let trimmed = target.trim_start_matches('/').trim_start_matches("./");
                    return if trimmed.starts_with("xl/") {
                        trimmed.to_string()
                    } else {
                        format!("xl/{trimmed}")
                    };
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            _ => {}
        }
        buf.clear();
    }
    fallback
}

/// Extract 1-indexed row numbers that have cell fill color matching any of `target_hexes` in a single pass.
/// Returns a map of cleaned uppercase hex string -> Set of row numbers.
pub(crate) fn get_colored_row_indices_multi(
    path: &Path,
    target_hexes: &[&str],
) -> Result<HashMap<String, HashSet<u32>>, String> {
    let file = File::open(path).map_err(|e| format!("打开 {:?} 失败: {}", path, e))?;
    let mut zip = ZipArchive::new(BufReader::new(file))
        .map_err(|e| format!("解压 {:?} 失败: {}", path, e))?;

    let clean_targets: Vec<String> = target_hexes
        .iter()
        .map(|h| h.trim_start_matches('#').to_uppercase())
        .collect();

    // 1. Parse xl/styles.xml in separate scope so zip can be reused
    let xf_to_targets = {
        let mut styles_file = zip
            .by_name("xl/styles.xml")
            .map_err(|e| format!("读取 xl/styles.xml 失败: {}", e))?;

        let mut xml_buf = Vec::new();
        let mut reader = XmlReader::from_reader(BufReader::new(&mut styles_file));
        reader.config_mut().trim_text(true);

        let mut in_fills = false;
        let mut fills: Vec<Option<String>> = Vec::new();
        let mut in_cell_xfs = false;
        let mut xf_fill_ids: Vec<usize> = Vec::new();

        let mut current_fill_color: Option<String> = None;

        let read_fg_rgb = |e: &quick_xml::events::BytesStart<'_>| -> Option<String> {
            for attr in e.attributes().flatten() {
                if attr.key.local_name().as_ref() == b"rgb" {
                    return Some(String::from_utf8_lossy(&attr.value).to_uppercase());
                }
            }
            None
        };
        let read_xf_fill_id = |e: &quick_xml::events::BytesStart<'_>| -> usize {
            for attr in e.attributes().flatten() {
                if attr.key.local_name().as_ref() == b"fillId"
                    && let Ok(id) = std::str::from_utf8(&attr.value)
                        .unwrap_or("0")
                        .parse::<usize>()
                {
                    return id;
                }
            }
            0
        };

        loop {
            match reader.read_event_into(&mut xml_buf) {
                Ok(Event::Start(ref e)) => match e.local_name().as_ref() {
                    b"fills" => in_fills = true,
                    b"fill" if in_fills => current_fill_color = None,
                    b"fgColor" if in_fills => {
                        if let Some(val) = read_fg_rgb(e) {
                            current_fill_color = Some(val);
                        }
                    }
                    b"cellXfs" => in_cell_xfs = true,
                    b"xf" if in_cell_xfs => xf_fill_ids.push(read_xf_fill_id(e)),
                    _ => {}
                },
                Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                    b"fill" if in_fills => fills.push(None),
                    b"fgColor" if in_fills => {
                        if let Some(val) = read_fg_rgb(e) {
                            current_fill_color = Some(val);
                        }
                    }
                    b"xf" if in_cell_xfs => xf_fill_ids.push(read_xf_fill_id(e)),
                    _ => {}
                },
                Ok(Event::End(ref e)) => match e.local_name().as_ref() {
                    b"fills" => in_fills = false,
                    b"fill" if in_fills => fills.push(current_fill_color.take()),
                    b"cellXfs" => in_cell_xfs = false,
                    _ => {}
                },
                Ok(Event::Eof) => break,
                Err(e) => return Err(format!("解析 styles.xml 失败: {}", e)),
                _ => {}
            }
            xml_buf.clear();
        }

        // Map XF index to matched target hex strings
        let mut xf_map: HashMap<usize, Vec<String>> = HashMap::new();
        for (xf_idx, &fill_id) in xf_fill_ids.iter().enumerate() {
            if let Some(Some(color)) = fills.get(fill_id) {
                for target in &clean_targets {
                    if color == target {
                        xf_map.entry(xf_idx).or_default().push(target.clone());
                    }
                }
            }
        }
        xf_map
    };

    let mut result_map: HashMap<String, HashSet<u32>> = clean_targets
        .iter()
        .map(|t| (t.clone(), HashSet::new()))
        .collect();

    if xf_to_targets.is_empty() {
        return Ok(result_map);
    }

    // 2. Parse the first worksheet's XML in a single pass
    let sheet_path = first_sheet_zip_path(&mut zip);
    let mut sheet_file = zip
        .by_name(&sheet_path)
        .map_err(|e| format!("读取 {sheet_path} 失败: {}", e))?;

    let mut xml_buf = Vec::new();
    let mut sheet_reader = XmlReader::from_reader(BufReader::new(&mut sheet_file));
    sheet_reader.config_mut().trim_text(true);

    let mut current_row: u32 = 0;

    loop {
        match sheet_reader.read_event_into(&mut xml_buf) {
            Ok(Event::Start(ref e)) | Ok(Event::Empty(ref e)) => match e.local_name().as_ref() {
                b"row" => {
                    let mut parsed_r = None;
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"r"
                            && let Ok(r) = std::str::from_utf8(&attr.value)
                                .unwrap_or("0")
                                .parse::<u32>()
                        {
                            parsed_r = Some(r);
                        }
                    }
                    current_row = parsed_r.unwrap_or(current_row + 1);
                }
                b"c" => {
                    for attr in e.attributes().flatten() {
                        if attr.key.local_name().as_ref() == b"s"
                            && let Ok(s) = std::str::from_utf8(&attr.value)
                                .unwrap_or("0")
                                .parse::<usize>()
                            && let Some(targets) = xf_to_targets.get(&s)
                            && current_row > 0
                        {
                            for target in targets {
                                if let Some(set) = result_map.get_mut(target) {
                                    set.insert(current_row);
                                }
                            }
                        }
                    }
                }
                _ => {}
            },
            Ok(Event::Eof) => break,
            Err(e) => return Err(format!("解析 {sheet_path} 失败: {}", e)),
            _ => {}
        }
        xml_buf.clear();
    }

    Ok(result_map)
}

/// Extract 1-indexed row numbers that have cell fill color matching `target_hex`
pub(crate) fn get_colored_row_indices(
    path: &Path,
    target_hex: &str,
) -> Result<HashSet<u32>, String> {
    let clean = target_hex.trim_start_matches('#').to_uppercase();
    let mut map = get_colored_row_indices_multi(path, &[target_hex])?;
    Ok(map.remove(&clean).unwrap_or_default())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::io::xlsx_writer::write_table;
    use crate::model::{Column, ColumnType, Fill, Row, Table, Value};

    /// 清洗按行填色，报表按颜色取回异常行：两端的颜色契约变了，异常明细会悄悄变空。
    #[test]
    fn fills_written_by_cleaning_are_read_back_by_reporting() {
        let row = |fill| Row {
            values: vec![Value::Text("x".into())],
            fill,
        };
        let table = Table {
            columns: vec![Column {
                name: "值",
                ty: ColumnType::Text,
            }],
            rows: vec![
                row(None),
                row(Some(Fill::Pink)),
                row(Some(Fill::Yellow)),
                row(None),
            ],
        };
        let path = crate::test_support::unique_temp_path("fill-roundtrip").with_extension("xlsx");
        write_table(&table, &path).unwrap();
        let colors = get_colored_row_indices_multi(&path, &["FFFFEB9C", "FFFFC7CE"]).unwrap();
        // 第1行是表头；第5行是斑马纹底色，不算异常色。
        assert_eq!(colors["FFFFC7CE"], HashSet::from([3]));
        assert_eq!(colors["FFFFEB9C"], HashSet::from([4]));
        std::fs::remove_file(path).unwrap();
    }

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

    #[test]
    fn colored_rows_handles_empty_fill_namespaces_omitted_row_r_and_non_sheet1() {
        use std::io::Write;
        use zip::write::SimpleFileOptions;

        let path = crate::test_support::unique_temp_path("xml-variants").with_extension("xlsx");
        let file = File::create(&path).unwrap();
        let mut writer = zip::ZipWriter::new(file);
        let opts = SimpleFileOptions::default();

        writer.start_file("xl/workbook.xml", opts).unwrap();
        writer
            .write_all(
                br#"<?xml version="1.0"?>
                <x:workbook xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <x:sheets><x:sheet name="First" sheetId="2" r:id="rId9"/></x:sheets>
                </x:workbook>"#,
            )
            .unwrap();

        writer
            .start_file("xl/_rels/workbook.xml.rels", opts)
            .unwrap();
        writer
            .write_all(
                br#"<?xml version="1.0"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet2.xml"/>
                </Relationships>"#,
            )
            .unwrap();

        // fill 0 = <x:fill/> (self-closing), fill 1 = pink FFFFC7CE -> xf 1 points to fillId=1.
        writer.start_file("xl/styles.xml", opts).unwrap();
        writer
            .write_all(
                br#"<?xml version="1.0"?>
                <x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <x:fills count="2">
                    <x:fill/>
                    <x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FFFFC7CE"/></x:patternFill></x:fill>
                  </x:fills>
                  <x:cellXfs count="2">
                    <x:xf fillId="0"/>
                    <x:xf fillId="1"/>
                  </x:cellXfs>
                </x:styleSheet>"#,
            )
            .unwrap();

        // Rows without explicit r="..." attribute: row 1 (header), row 2 (pink), row 3 (normal), row 4 (pink).
        writer.start_file("xl/worksheets/sheet2.xml", opts).unwrap();
        writer
            .write_all(
                br#"<?xml version="1.0"?>
                <x:worksheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <x:sheetData>
                    <x:row><x:c s="0"/></x:row>
                    <x:row><x:c s="1"/></x:row>
                    <x:row><x:c s="0"/></x:row>
                    <x:row><x:c s="1"/></x:row>
                  </x:sheetData>
                </x:worksheet>"#,
            )
            .unwrap();
        writer.finish().unwrap();

        let colors = get_colored_row_indices_multi(&path, &["FFFFC7CE"]).unwrap();
        std::fs::remove_file(&path).unwrap();
        assert_eq!(colors["FFFFC7CE"], HashSet::from([2, 4]));
    }
}
