use calamine::{Data, DataType};
use chrono::{Datelike, NaiveDateTime};
use rust_xlsxwriter::{Format, Workbook, Worksheet, XlsxError};

use super::data::{CellKind, ReportColumn};
use super::reader::{cell_to_decimal, cell_to_string};
use super::styles::{CellFormats, StylePool};

/// 报表写出错误：统一承接 xlsx 写出错误与既有文本错误，可用 `?` 转回调用方的 `String`。
#[derive(Debug)]
pub(crate) struct ReportError(String);

impl From<XlsxError> for ReportError {
    fn from(error: XlsxError) -> Self {
        Self(error.to_string())
    }
}

impl From<String> for ReportError {
    fn from(message: String) -> Self {
        Self(message)
    }
}

impl From<&str> for ReportError {
    fn from(message: &str) -> Self {
        Self(message.to_string())
    }
}

impl From<ReportError> for String {
    fn from(error: ReportError) -> Self {
        error.0
    }
}

/// 汇总单张表的日期解析告警（总数 + 前 5 个样例），避免逐格刷屏 `stderr`。
#[derive(Default)]
struct DateParseWarnings {
    count: usize,
    samples: Vec<String>,
}

impl DateParseWarnings {
    fn record(&mut self, row: u32, col: u16, value: &str) {
        self.count += 1;
        if self.samples.len() < 5 {
            self.samples
                .push(format!("第{}行第{}列 '{}'", row + 1, col + 1, value));
        }
    }

    fn take(&mut self, sheet_name: &str) -> Option<String> {
        if self.count == 0 {
            return None;
        }
        let count = std::mem::take(&mut self.count);
        let samples = std::mem::take(&mut self.samples);
        let prefix = if count > 5 { "前5个：" } else { "" };
        Some(format!(
            "工作表「{sheet_name}」有 {count} 个日期值无法解析，已保留原文本（{prefix}{}）",
            samples.join("、")
        ))
    }
}

/// 严格解析报表单元格中的日期/时间：仅接受原生 Excel 日期（`DateTime`/`DateTimeIso`）
/// 或 `utils::dates::parse_date_text` 支持的标准文本格式；拒绝普通数值、含冒号/连字符的杂项文本
/// 及超出 Excel 1900 日期系统范围（1900–9999）的值。
pub(crate) fn parse_cell_datetime(cell: &Data) -> Option<NaiveDateTime> {
    let dt = match cell {
        Data::DateTime(_) | Data::DateTimeIso(_) => cell
            .as_datetime()
            .or_else(|| cell.as_date().and_then(|d| d.and_hms_opt(0, 0, 0))),
        Data::String(text) => crate::utils::dates::parse_date_text(text),
        _ => None,
    }?;
    (1900..=9999).contains(&dt.year()).then_some(dt)
}

fn write_date_cell(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    cell: &Data,
    format: &Format,
    date_only: bool,
    warnings: &mut DateParseWarnings,
) -> Result<(), ReportError> {
    if is_blank_cell(cell) {
        ws.write_string_with_format(row, col, "", format)?;
        return Ok(());
    }

    if let Some(datetime) = parse_cell_datetime(cell) {
        if date_only {
            ws.write_datetime_with_format(row, col, datetime.date(), format)?;
        } else {
            ws.write_datetime_with_format(row, col, datetime, format)?;
        }
        return Ok(());
    }

    let value = cell_to_string(cell);
    warnings.record(row, col, &value);
    ws.write_string_with_format(row, col, value, format)?;
    Ok(())
}

/// 判断单元格为空或仅包含空白字符。
pub(crate) fn is_blank_cell(cell: &Data) -> bool {
    matches!(cell, Data::Empty) || matches!(cell, Data::String(text) if text.trim().is_empty())
}

fn write_decimal_cell(
    ws: &mut Worksheet,
    row: u32,
    col: u16,
    cell: &Data,
    format: &Format,
    empty_format: &Format,
) -> Result<(), ReportError> {
    match cell_to_decimal(cell) {
        Some(value) => ws.write_with_format(row, col, value, format),
        // 无法解析的金额保留原文本（报表规则 §3.3），空值留空。
        None => ws.write_string_with_format(row, col, cell_to_string(cell), empty_format),
    }?;
    Ok(())
}

impl CellKind {
    fn write(
        self,
        ws: &mut Worksheet,
        formats: &CellFormats,
        row: u32,
        col: u16,
        cell: &Data,
        warnings: &mut DateParseWarnings,
    ) -> Result<(), ReportError> {
        match self {
            Self::Date => write_date_cell(ws, row, col, cell, &formats.date, true, warnings),
            Self::DateTime => {
                write_date_cell(ws, row, col, cell, &formats.datetime, false, warnings)
            }
            Self::Money => {
                write_decimal_cell(ws, row, col, cell, &formats.money, &formats.text_right)
            }
            Self::Percent => {
                write_decimal_cell(ws, row, col, cell, &formats.percent, &formats.text_right)
            }
            Self::Text | Self::CenteredText => {
                let format = if matches!(self, Self::CenteredText) {
                    &formats.text_center
                } else {
                    &formats.text_left
                };
                ws.write_string_with_format(row, col, cell_to_string(cell), format)?;
                Ok(())
            }
        }
    }
}

fn write_report_row(
    ws: &mut Worksheet,
    formats: &CellFormats,
    index: u32,
    row: &[Data],
    columns: &[ReportColumn],
    warnings: &mut DateParseWarnings,
) -> Result<(), ReportError> {
    ws.set_row_height(index, 22.0)?;
    for (col, column) in columns.iter().enumerate() {
        column
            .kind
            .write(ws, formats, index, col as u16, column.cell(row), warnings)?;
    }
    Ok(())
}

/// 报表工作表构建器：统一封装工作表初始化、列宽配置、标题头、章节头及行流式写入
pub(crate) struct ReportSheetBuilder<'a> {
    pub ws: &'a mut Worksheet,
    pub styles: &'a StylePool,
    pub cur_row: u32,
    date_warnings: DateParseWarnings,
}

impl<'a> ReportSheetBuilder<'a> {
    pub fn new(
        wb: &'a mut Workbook,
        name: &str,
        styles: &'a StylePool,
    ) -> Result<Self, ReportError> {
        let ws = wb.add_worksheet();
        ws.set_name(name)?;
        Ok(Self {
            ws,
            styles,
            cur_row: 0,
            date_warnings: DateParseWarnings::default(),
        })
    }

    pub fn set_column_widths(&mut self, widths: &[f64]) -> Result<&mut Self, ReportError> {
        for (col, &w) in widths.iter().enumerate() {
            self.ws.set_column_width(col as u16, w)?;
        }
        Ok(self)
    }

    pub fn set_freeze_panes(&mut self, row: u32, col: u16) -> Result<&mut Self, ReportError> {
        self.ws.set_freeze_panes(row, col)?;
        Ok(self)
    }

    pub fn write_title_block(
        &mut self,
        max_col: u16,
        title: &str,
        subtitle: &str,
    ) -> Result<&mut Self, ReportError> {
        self.ws.set_row_height(0, 30.0)?;
        self.ws
            .merge_range(0, 0, 0, max_col, title, &self.styles.title)?;

        self.ws.set_row_height(1, 22.0)?;
        self.ws
            .merge_range(1, 0, 1, max_col, subtitle, &self.styles.subtitle)?;

        self.ws.set_row_height(2, 8.0)?;
        self.cur_row = 3;
        Ok(self)
    }

    pub fn write_section_header(
        &mut self,
        max_col: u16,
        title: &str,
    ) -> Result<&mut Self, ReportError> {
        self.ws.set_row_height(self.cur_row, 24.0)?;
        self.ws.merge_range(
            self.cur_row,
            0,
            self.cur_row,
            max_col,
            title,
            &self.styles.section_header,
        )?;
        self.cur_row += 1;
        Ok(self)
    }

    pub fn write_headers(&mut self, headers: &[&str]) -> Result<&mut Self, ReportError> {
        self.write_headers_with(headers, |_| false)
    }

    pub fn write_headers_with<F>(
        &mut self,
        headers: &[&str],
        mut is_center: F,
    ) -> Result<&mut Self, ReportError>
    where
        F: FnMut(usize) -> bool,
    {
        self.ws.set_row_height(self.cur_row, 30.0)?;
        for (col, h) in headers.iter().enumerate() {
            let fmt = if is_center(col) {
                &self.styles.col_header_center
            } else {
                &self.styles.col_header
            };
            self.ws
                .write_string_with_format(self.cur_row, col as u16, *h, fmt)?;
        }
        self.cur_row += 1;
        Ok(self)
    }

    pub fn write_blank_row(&mut self, height: f64) -> Result<&mut Self, ReportError> {
        self.ws.set_row_height(self.cur_row, height)?;
        self.cur_row += 1;
        Ok(self)
    }

    pub fn write_cell(
        &mut self,
        row: u32,
        col: u16,
        kind: CellKind,
        cell: &Data,
    ) -> Result<(), ReportError> {
        kind.write(
            self.ws,
            &self.styles.normal_cells,
            row,
            col,
            cell,
            &mut self.date_warnings,
        )
    }

    pub fn write_row(
        &mut self,
        row: &[Data],
        columns: &[ReportColumn],
    ) -> Result<&mut Self, ReportError> {
        self.write_row_with_formats(row, columns, &self.styles.normal_cells)
    }

    pub fn write_highlighted_row(
        &mut self,
        row: &[Data],
        columns: &[ReportColumn],
    ) -> Result<&mut Self, ReportError> {
        self.write_row_with_formats(row, columns, &self.styles.highlight_cells)
    }

    fn write_row_with_formats(
        &mut self,
        row: &[Data],
        columns: &[ReportColumn],
        formats: &CellFormats,
    ) -> Result<&mut Self, ReportError> {
        write_report_row(
            self.ws,
            formats,
            self.cur_row,
            row,
            columns,
            &mut self.date_warnings,
        )?;
        self.cur_row += 1;
        Ok(self)
    }

    pub fn take_date_warning(&mut self) -> Option<String> {
        self.date_warnings.take(&self.ws.name())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn unparsable_money_text_is_kept_instead_of_scaled_or_blanked() {
        let path = crate::test_support::unique_temp_path("money-text").with_extension("xlsx");
        let styles = StylePool::default();
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        let mut warnings = DateParseWarnings::default();
        for (row, cell) in [
            Data::String("3000,00".into()),
            Data::String("12.5".into()),
            Data::Empty,
        ]
        .iter()
        .enumerate()
        {
            CellKind::Money
                .write(ws, &styles.normal_cells, row as u32, 0, cell, &mut warnings)
                .unwrap();
        }
        wb.save(&path).unwrap();
        let rows = super::super::reader::read_sheet_rows(&path).unwrap();
        std::fs::remove_file(&path).unwrap();
        // “3000,00”以逗号作小数点，不得删除逗号变成 300000。
        assert_eq!(rows[0][0], Data::String("3000,00".into()));
        assert_eq!(rows[1][0], Data::Float(12.5));
        // 空值留空，不写 0：读回时该行不在数据区内。
        assert_eq!(rows.len(), 2);
    }

    #[test]
    fn strict_date_parsing_accepts_slash_and_rejects_colon_text_ranges_and_floats() {
        let path = crate::test_support::unique_temp_path("date-strict").with_extension("xlsx");
        let styles = StylePool::default();
        let mut wb = Workbook::new();
        let mut builder = ReportSheetBuilder::new(&mut wb, "日期测试", &styles).unwrap();
        let col = [ReportColumn::new(Some(0), "交易完成时间")];
        let cases = [
            Data::String("2026/01/02 10:30:45".into()),
            Data::String("2026-01-02 10:30:45".into()),
            Data::DateTimeIso("2026-11-01T09:00:00".into()),
            Data::String("错误:待查".into()),
            Data::String("2026-05-01 至 2026-05-03".into()),
            Data::Float(202610.0),
            Data::Empty,
        ];
        assert!(parse_cell_datetime(&cases[0]).is_some());
        assert!(parse_cell_datetime(&cases[1]).is_some());
        assert!(parse_cell_datetime(&cases[2]).is_some());
        assert!(parse_cell_datetime(&cases[3]).is_none());
        assert!(parse_cell_datetime(&cases[4]).is_none());
        assert!(parse_cell_datetime(&cases[5]).is_none());
        assert!(parse_cell_datetime(&cases[6]).is_none());
        for cell in &cases {
            builder.write_row(std::slice::from_ref(cell), &col).unwrap();
        }
        let warning = builder.take_date_warning().unwrap();
        assert!(
            warning.contains("工作表「日期测试」有 3 个日期值无法解析"),
            "{warning}"
        );
        assert!(warning.contains("错误:待查"), "{warning}");
        assert!(warning.contains("2026-05-01 至 2026-05-03"), "{warning}");
        assert!(warning.contains("202610"), "{warning}");
        wb.save(&path).unwrap();
        let rows = super::super::reader::read_sheet_rows(&path).unwrap();
        std::fs::remove_file(&path).unwrap();
        assert_eq!(
            rows[0][0]
                .as_datetime()
                .unwrap()
                .format("%Y-%m-%d %H:%M:%S")
                .to_string(),
            "2026-01-02 10:30:45"
        );
        assert_eq!(
            rows[1][0]
                .as_datetime()
                .unwrap()
                .format("%Y-%m-%d %H:%M:%S")
                .to_string(),
            "2026-01-02 10:30:45"
        );
        assert_eq!(
            rows[2][0]
                .as_datetime()
                .unwrap()
                .format("%Y-%m-%d %H:%M:%S")
                .to_string(),
            "2026-11-01 09:00:00"
        );
        assert_eq!(rows[3][0], Data::String("错误:待查".into()));
        assert_eq!(rows[4][0], Data::String("2026-05-01 至 2026-05-03".into()));
        assert_eq!(rows[5][0], Data::String("202610".into()));
    }

    #[test]
    fn report_sheet_builder_initializes_and_tracks_row_flow() {
        let mut wb = Workbook::new();
        let styles = StylePool::default();
        let mut builder = ReportSheetBuilder::new(&mut wb, "测试表", &styles).unwrap();
        assert_eq!(builder.cur_row, 0);

        builder.set_column_widths(&[10.0, 20.0]).unwrap();
        builder
            .write_title_block(1, "主标题", "副标题说明文字")
            .unwrap();
        assert_eq!(builder.cur_row, 3);

        builder.write_section_header(1, "第一节").unwrap();
        assert_eq!(builder.cur_row, 4);

        builder.write_headers(&["列1", "列2"]).unwrap();
        assert_eq!(builder.cur_row, 5);

        let row_data = [Data::String("值1".into()), Data::String("值2".into())];
        let cols = [
            ReportColumn::new(Some(0), "列1"),
            ReportColumn::new(Some(1), "列2"),
        ];
        builder.write_row(&row_data, &cols).unwrap();
        assert_eq!(builder.cur_row, 6);

        builder.write_blank_row(8.0).unwrap();
        assert_eq!(builder.cur_row, 7);
    }

    #[test]
    fn date_kind_strips_time_accepts_date_only_iso_rejects_short_years_and_prefixes_over_five_warnings()
     {
        assert_eq!(
            parse_cell_datetime(&Data::DateTimeIso("2026-05-01".into())),
            chrono::NaiveDate::from_ymd_opt(2026, 5, 1).and_then(|d| d.and_hms_opt(0, 0, 0))
        );
        for bad in ["26-03-30", "-2026-03-30", "1899-12-30"] {
            assert_eq!(
                parse_cell_datetime(&Data::String(bad.into())),
                None,
                "{bad}"
            );
        }

        let path = crate::test_support::unique_temp_path("date-kind-strip").with_extension("xlsx");
        let styles = StylePool::default();
        let mut wb = Workbook::new();
        let mut builder = ReportSheetBuilder::new(&mut wb, "日期截断", &styles).unwrap();
        let col = [ReportColumn::new(Some(0), "交易日期")];
        builder
            .write_row(&[Data::String("2026-05-01 10:30:00".into())], &col)
            .unwrap();
        for idx in 1..=6 {
            builder
                .write_row(&[Data::String(format!("坏日期{idx}"))], &col)
                .unwrap();
        }
        let warning = builder.take_date_warning().unwrap();
        assert!(warning.contains("有 6 个日期值无法解析"), "{warning}");
        assert!(warning.contains("前5个："), "{warning}");
        assert!(!warning.contains("坏日期6"), "{warning}");

        wb.save(&path).unwrap();
        let rows = super::super::reader::read_sheet_rows(&path).unwrap();
        std::fs::remove_file(&path).unwrap();
        match &rows[0][0] {
            Data::DateTime(dt) => assert_eq!(dt.as_f64().fract(), 0.0),
            other => panic!("expected Excel DateTime cell, got {other:?}"),
        }
    }
}
