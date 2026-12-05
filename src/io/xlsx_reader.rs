use std::fmt;
use std::path::Path;

use calamine::{
    Data, Error, ExcelDateTime, ExcelDateTimeType, Range, Reader, Sheets, open_workbook,
};
use rust_xlsxwriter::IntoExcelDateTime;

use crate::model::ProcessError;

/// 单元格原始值，保留源类型供处理模块判断。
#[derive(Debug, Clone, PartialEq)]
pub enum RawCell {
    Empty,
    Text(String),
    Float(f64),
    Int(i64),
    Bool(bool),
    /// Excel 日期/时间序列值，统一为 1900 日期系统，由`utils::dates`解析。
    DateTime(f64),
    Error(String),
}

impl fmt::Display for RawCell {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            RawCell::Empty => Ok(()),
            RawCell::Text(text) => write!(f, "{text}"),
            RawCell::Float(value) => write!(f, "{value}"),
            RawCell::Int(value) => write!(f, "{value}"),
            RawCell::Bool(value) => write!(f, "{value}"),
            RawCell::DateTime(serial) => write!(f, "{serial}"),
            RawCell::Error(error) => write!(f, "{error}"),
        }
    }
}

impl From<&Data> for RawCell {
    fn from(value: &Data) -> Self {
        match value {
            Data::Empty => RawCell::Empty,
            Data::String(text) => RawCell::Text(text.clone()),
            // 部分格式（如 ODS 来源）以 ISO 文本表示日期/时长，按文本交给 utils::dates 解析。
            Data::DateTimeIso(text) | Data::DurationIso(text) => RawCell::Text(text.clone()),
            Data::Float(value) => RawCell::Float(*value),
            Data::Int(value) => RawCell::Int(*value),
            Data::Bool(value) => RawCell::Bool(*value),
            Data::DateTime(value) => {
                let serial = value.as_f64();
                let standard = ExcelDateTime::new(serial, ExcelDateTimeType::DateTime, false);
                // 1900 序列值原样保留；其他纪元复用依赖的日期转换，避免早期日期闰年修正。
                let normalized = match (value.as_datetime(), standard.as_datetime()) {
                    (Some(actual), Some(base)) if actual != base => actual.to_excel_serial_date(),
                    _ => serial,
                };
                RawCell::DateTime(normalized)
            }
            Data::Error(error) => RawCell::Error(error.to_string()),
        }
    }
}

/// 单个工作表的数据区域；行列号均为 Excel 绝对坐标，从 1 开始。
pub struct SheetGrid {
    name: String,
    range: Range<Data>,
}

impl SheetGrid {
    pub fn name(&self) -> &str {
        &self.name
    }

    /// 按 Excel 绝对行列号（从 1 开始）取值；超出数据区域时视为空单元格。
    pub fn cell(&self, row: u32, col: u32) -> RawCell {
        if row == 0 || col == 0 {
            return RawCell::Empty;
        }
        match self.range.get_value((row - 1, col - 1)) {
            Some(data) => RawCell::from(data),
            None => RawCell::Empty,
        }
    }

    /// 最后一个实际有值行的绝对行号（从 1 开始），按实际非空单元格计算（排除空字符串单元格）。
    pub fn last_value_row(&self) -> Option<u32> {
        let start_row = self.range.start()?.0;
        self.range
            .used_cells()
            .rev()
            .find(|(_, _, cell)| {
                !matches!(cell, Data::Empty) && !matches!(cell, Data::String(s) if s.is_empty())
            })
            .map(|(row, _, _)| start_row + row as u32 + 1)
    }

    /// 读取某绝对行从 A 列到数据区域末列的文本值，保留开头空列。
    pub fn row_texts(&self, row: u32) -> Vec<String> {
        let Some((_, start_col)) = self.range.start() else {
            return Vec::new();
        };
        let end_col = start_col + self.range.width() as u32;
        (1..=end_col)
            .map(|col| match self.cell(row, col) {
                RawCell::Text(text) => text,
                RawCell::Int(value) => value.to_string(),
                RawCell::Float(value) => value.to_string(),
                RawCell::Bool(value) => value.to_string(),
                RawCell::Empty | RawCell::DateTime(_) | RawCell::Error(_) => String::new(),
            })
            .collect()
    }
}

/// 打开工作簿并按原顺序返回全部工作表。
pub fn open_sheets(path: &Path) -> Result<Vec<SheetGrid>, ProcessError> {
    let mut sheets = Vec::new();
    for_each_sheet(
        path,
        |_| true,
        |sheet| {
            sheets.push(sheet);
            Ok(())
        },
    )?;
    Ok(sheets)
}

/// 打开一次工作簿，按原顺序逐张读取表名满足`wanted`的工作表并交给`visit`；
/// 其余工作表不读取单元格区域。首个读取或处理错误即返回。
pub(crate) fn for_each_sheet(
    path: &Path,
    wanted: impl Fn(&str) -> bool,
    mut visit: impl FnMut(SheetGrid) -> Result<(), ProcessError>,
) -> Result<(), ProcessError> {
    let is_xls = path
        .extension()
        .and_then(|ext| ext.to_str())
        .is_some_and(|ext| ext.eq_ignore_ascii_case("xls"));
    let mut workbook = if is_xls {
        open_workbook(path).map(Sheets::Xls).map_err(Error::Xls)
    } else {
        open_workbook(path).map(Sheets::Xlsx).map_err(Error::Xlsx)
    }
    .map_err(|error| ProcessError::Read(format!("{}：{error}", path.display())))?;
    for name in workbook.sheet_names() {
        if !wanted(&name) {
            continue;
        }
        let range = workbook
            .worksheet_range(&name)
            .map_err(|error| ProcessError::Read(format!("{} / {name}：{error}", path.display())))?;
        visit(SheetGrid { name, range })?;
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn headers_preserve_leading_empty_columns() {
        let mut range = Range::new((0, 1), (1, 2));
        range.set_value((0, 1), Data::String("商户编号".into()));
        range.set_value((0, 2), Data::String("订单号".into()));
        let sheet = SheetGrid {
            name: "批次".into(),
            range,
        };
        assert_eq!(sheet.row_texts(1), ["", "商户编号", "订单号"]);
    }

    #[test]
    fn standard_epoch_serials_are_unchanged() {
        for serial in [0.5, 59.0, 60.0, 61.0, 45943.123456789] {
            let cell = Data::DateTime(ExcelDateTime::new(
                serial,
                ExcelDateTimeType::DateTime,
                false,
            ));
            assert_eq!(RawCell::from(&cell), RawCell::DateTime(serial));
        }
    }

    #[test]
    fn last_value_row_ignores_trailing_empty_string_cells() {
        let mut range = Range::new((1, 0), (3, 1));
        range.set_value((1, 0), Data::String("标题".into()));
        range.set_value((2, 0), Data::String("合计".into()));
        range.set_value((3, 0), Data::String(String::new()));
        let sheet = SheetGrid {
            name: "Sheet1".into(),
            range,
        };
        assert_eq!(sheet.last_value_row(), Some(3));
    }

    #[test]
    fn early_1904_dates_use_the_correct_epoch() {
        for serial in [0.0, 0.5, 59.0, 60.0, 61.0] {
            let cell = Data::DateTime(ExcelDateTime::new(
                serial,
                ExcelDateTimeType::DateTime,
                true,
            ));
            assert_eq!(RawCell::from(&cell), RawCell::DateTime(serial + 1462.0));
        }
    }
}
