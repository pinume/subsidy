use chrono::NaiveDate;
use rust_xlsxwriter::Workbook;
use std::path::Path;

use super::data::{CellKind, CommonInputs, ReportColumn, SheetData};
use super::excel::{ReportError, ReportSheetBuilder, is_blank_cell, parse_cell_datetime};
use super::reader::{HeaderMap, cell_to_string};
use super::reconciler::TransactionReconciler;
use super::styles::StylePool;
use super::unique_index::UniqueIndex;

/// Generate Workbook 2: 26年国补门店财务统筹表.xlsx (4 Sheets)
#[cfg(test)]
pub(crate) fn generate_store_finance_workbook(
    input_dir: &Path,
    output_path: &Path,
) -> Result<(), String> {
    let inputs = CommonInputs::load(input_dir)?;
    generate_with_inputs(input_dir, output_path, &inputs).map(|_| ())
}

pub(crate) fn generate_with_inputs(
    input_dir: &Path,
    output_path: &Path,
    inputs: &CommonInputs,
) -> Result<Vec<String>, String> {
    let mut workbook = Workbook::new();
    let styles = StylePool::default();

    // 1. Load source data
    let store_occ_rows = SheetData::load(&input_dir.join("银联交易明细门店.xlsx"))?;
    let app_upload_rows = &inputs.app_upload;
    let dig_upload_rows = &inputs.dig_upload;
    let app_refund_rows = &inputs.app_refund;
    let dig_refund_rows = &inputs.dig_refund;
    let invoice_rows = &inputs.invoices;
    let app_store_code = &inputs.app_store_code;
    let dig_store_code = &inputs.dig_store_code;

    // Build Sheet 1: 最终匹配表（全部的国补发生数据上匹配）
    let mut warnings = build_final_match_sheet(
        &mut workbook,
        &styles,
        &store_occ_rows,
        app_upload_rows,
        dig_upload_rows,
        invoice_rows,
        &inputs.sales,
    )?;

    // Build Sheet 2: 1.门店国补发生表（银联系统直接导出，不需要加工）
    if let Some(w) = build_store_occurrence_sheet(&mut workbook, &styles, &store_occ_rows)? {
        warnings.push(w);
    }

    // Build Sheet 3: 2.门店累计回款表（事业部财务下发，门店筛选自己的）
    if let Some(w) = build_store_refund_sheet(
        &mut workbook,
        &styles,
        app_refund_rows,
        dig_refund_rows,
        inputs.smart_home_refund.as_ref(),
        app_store_code,
        dig_store_code,
    )? {
        warnings.push(w);
    }

    // Build Sheet 4: 3.门店上传明细（从门店银联后台每月导出后汇总）
    warnings.extend(build_store_upload_sheet(
        &mut workbook,
        &styles,
        app_upload_rows,
        dig_upload_rows,
        invoice_rows,
    )?);

    workbook
        .save(output_path)
        .map_err(|e| format!("保存工作簿二失败: {}", e))?;

    Ok(warnings)
}

fn build_final_match_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    store_occ: &SheetData,
    app_up: &SheetData,
    dig_up: &SheetData,
    invoices: &SheetData,
    sales: &SheetData,
) -> Result<Vec<String>, ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "最终匹配表（全部的国补发生数据上匹配）", s)?;
    sheet.set_freeze_panes(1, 0)?;

    // 27 columns widths
    let widths = [
        8.0, 20.0, 20.0, 14.0, 12.0, 22.0, 14.0, 14.0, 12.0, 16.0, 18.0, 12.0, 16.0, 18.0, 24.0,
        16.0, 28.0, 28.0, 14.0, 16.0, 14.0, 14.0, 16.0, 26.0, 16.0, 24.0, 14.0,
    ];
    sheet.set_column_widths(&widths)?;

    // Headers
    let headers = [
        "序号",
        "清算时间",
        "交易时间",
        "终端号",
        "交易类型",
        "卡号",
        "交易金额",
        "清算金额",
        "手续费",
        "流水号",
        "检索号",
        "卡类型",
        "发卡行",
        "商户号",
        "商户名称",
        "分店简称",
        "商户订单号",
        "银商订单号",
        "交易方式",
        "分店",
        "优惠金额",
        "大类",
        "品牌",
        "产品型号",
        "状态",
        "发票号",
        "发票是否红冲",
    ];
    sheet.write_headers_with(&headers, |col| {
        col == 0 || col == 21 || col == 24 || col == 26
    })?;

    // 1. Initialize TransactionReconciler to index products, uploads, and invoices
    let reconciler = TransactionReconciler::from_inputs(app_up, dig_up, invoices, sales)?;

    // 2. Pre-resolve store occurrence column mappings for final match
    let store_h = &store_occ.header;
    let s_ref_idx = store_h.find(&["检索号"]).ok_or("门店发生表缺少检索号")?;
    let s_rem_idx = store_h.find(&["备注"]).ok_or("门店发生表缺少备注")?;

    let resolved_store_cols =
        store_occ.select(headers[1..21].iter().copied(), "银联交易明细门店.xlsx")?;

    for (r_idx, row) in store_occ.iter().enumerate().skip(1) {
        let cur_row = r_idx as u32; // Row 1 is header, data starts at row 1
        sheet.ws.set_row_height(cur_row, 22.0)?;

        // Col 0: 序号 (1-based)
        sheet
            .ws
            .write_number_with_format(cur_row, 0, r_idx as f64, &s.int_count)?;

        // Col 1-20: Pre-resolved from store occurrence
        for (index, column) in resolved_store_cols.iter().enumerate() {
            sheet.write_cell(cur_row, index as u16 + 1, column.kind, column.cell(row))?;
        }

        // §5.1.1：参考号经 cell_to_string 去掉首尾空白后精确比对。
        let ref_num = cell_to_string(&row[s_ref_idx]);
        let remark = cell_to_string(&row[s_rem_idx]);
        let rec = reconciler.reconcile(&ref_num, &remark);

        // Col 21, 22, 23: prefer complete, unique sales products; fall back to invoices as a group.
        sheet.ws.write_string_with_format(
            cur_row,
            21,
            rec.category(),
            &s.normal_cells.text_center,
        )?;
        sheet
            .ws
            .write_string_with_format(cur_row, 22, rec.brand(), &s.normal_cells.text_left)?;
        sheet
            .ws
            .write_string_with_format(cur_row, 23, rec.model(), &s.normal_cells.text_left)?;

        // Col 24: 状态
        sheet
            .ws
            .write_string_with_format(cur_row, 24, rec.status, &s.normal_cells.text_center)?;

        // Col 25: 发票号
        sheet.ws.write_string_with_format(
            cur_row,
            25,
            rec.invoice_no,
            &s.normal_cells.text_left,
        )?;

        // Col 26: 发票是否红冲
        sheet.ws.write_string_with_format(
            cur_row,
            26,
            rec.red_flush_text(),
            &s.normal_cells.text_center,
        )?;
    }

    let mut warnings = reconciler.warnings();
    if let Some(w) = sheet.take_date_warning() {
        warnings.push(w);
    }
    Ok(warnings)
}

fn build_store_occurrence_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    store_occ: &SheetData,
) -> Result<Option<String>, String> {
    if store_occ[0].len() < 26 {
        return Err("银联交易明细门店.xlsx: 表头不足 26 列".to_string());
    }

    let mut sheet =
        ReportSheetBuilder::new(wb, "1.门店国补发生表（银联系统直接导出，不需要加工）", s)?;
    sheet.set_freeze_panes(1, 0)?;

    // 26 columns widths
    let widths = [
        20.0, 20.0, 14.0, 12.0, 22.0, 14.0, 14.0, 12.0, 12.0, 12.0, 16.0, 18.0, 12.0, 16.0, 18.0,
        24.0, 16.0, 28.0, 28.0, 14.0, 16.0, 14.0, 14.0, 14.0, 16.0, 18.0,
    ];
    sheet.set_column_widths(&widths)?;

    let headers: Vec<String> = store_occ[0].iter().take(26).map(cell_to_string).collect();
    let header_strs: Vec<&str> = headers.iter().map(|s| s.as_str()).collect();
    sheet.write_headers(&header_strs)?;

    let columns: Vec<_> = headers
        .iter()
        .enumerate()
        .map(|(col, field)| ReportColumn::new(Some(col), field))
        .collect();
    for row in store_occ.iter().skip(1) {
        sheet.write_row(row, &columns)?;
    }

    Ok(sheet.take_date_warning())
}

fn build_store_refund_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    app_refund: &SheetData,
    dig_refund: &SheetData,
    smart_home_refund: Option<&SheetData>,
    app_store_code: &str,
    dig_store_code: &str,
) -> Result<Option<String>, String> {
    if app_refund[0].len() < 24 {
        return Err("回款明细家电电脑.xlsx: 表头不足 24 列".to_string());
    }

    let mut sheet =
        ReportSheetBuilder::new(wb, "2.门店累计回款表（事业部财务下发，门店筛选自己的）", s)?;
    sheet.set_freeze_panes(1, 0)?;

    let widths = [
        32.0, 20.0, 16.0, 26.0, 26.0, 22.0, 18.0, 14.0, 14.0, 14.0, 14.0, 12.0, 24.0, 14.0, 16.0,
        12.0, 16.0, 36.0, 14.0, 24.0, 18.0, 24.0, 48.0, 18.0,
    ];
    sheet.set_column_widths(&widths)?;

    // Header (24 columns from source)
    let fields: Vec<String> = app_refund[0].iter().take(24).map(cell_to_string).collect();
    let field_strs: Vec<&str> = fields.iter().map(|s| s.as_str()).collect();
    sheet.write_headers(&field_strs)?;

    let append_rows = |sheet: &mut ReportSheetBuilder<'_>,
                       rows: &SheetData,
                       store_codes: &[&str],
                       file_label: &str|
     -> Result<(), String> {
        let h = &rows.header;
        let mch_idx = h.require("核销商编", file_label)?;
        let columns = rows.select(fields.iter().map(String::as_str), file_label)?;

        for row in &rows[1..] {
            let merchant = cell_to_string(&row[mch_idx]);
            if store_codes.contains(&merchant.as_str()) {
                sheet.write_row(row, &columns)?;
            }
        }
        Ok(())
    };

    append_rows(
        &mut sheet,
        app_refund,
        &[app_store_code],
        "回款明细家电电脑.xlsx",
    )?;
    append_rows(
        &mut sheet,
        dig_refund,
        &[dig_store_code],
        "回款明细数码.xlsx",
    )?;
    if let Some(smart_home) = smart_home_refund {
        append_rows(
            &mut sheet,
            smart_home,
            &[app_store_code, dig_store_code],
            "回款明细智能家居.xlsx",
        )?;
    }

    Ok(sheet.take_date_warning())
}

/// 报表规则第 5.4.2 节：3.门店上传明细固定 60 列表头及列宽。
const UPLOAD_COL_DEFS: [(&str, f64); 60] = [
    ("实时清分UUID", 28.0),
    ("商户号", 18.0),
    ("商户名称", 24.0),
    ("订单号", 28.0),
    ("交易日期", 14.0),
    ("交易金额", 14.0),
    ("检索参考号", 18.0),
    ("模版类型", 12.0),
    ("状态", 14.0),
    ("描述", 32.0),
    ("提交时间", 20.0),
    ("更新时间", 20.0),
    ("终端号", 14.0),
    ("分店id", 26.0),
    ("分店名", 18.0),
    ("所在地区", 20.0),
    ("详细地址", 30.0),
    ("地区编码", 12.0),
    ("tel", 16.0),
    ("发票号码", 24.0),
    ("发票金额", 14.0),
    ("购买方名称", 16.0),
    ("图片1", 26.0),
    ("S/N码", 24.0),
    ("是否属于 AI 产品", 16.0),
    ("IMEI1", 20.0),
    ("IMEI2", 20.0),
    ("图片1", 26.0),
    ("图片2", 26.0),
    ("图片3", 26.0),
    ("图片4", 26.0),
    ("img5", 26.0),
    ("img6", 26.0),
    ("img7", 26.0),
    ("img8", 26.0),
    ("img9", 26.0),
    ("img10", 26.0),
    ("img11", 26.0),
    ("img12", 26.0),
    ("img13", 26.0),
    ("img14", 26.0),
    ("img15", 26.0),
    ("签收时间", 20.0),
    ("remark", 20.0),
    ("EEG", 16.0),
    ("物流单号", 20.0),
    ("erpOrderNum", 20.0),
    ("ocrModify", 12.0),
    ("modifyStatus", 14.0),
    ("introduceInvoiceFlag", 18.0),
    ("是否交旧", 12.0),
    ("是否自提", 12.0),
    ("receiverName", 16.0),
    ("productCode", 18.0),
    ("subsideAmt", 14.0),
    ("productName", 28.0),
    ("交旧品类", 16.0),
    ("收货地址是否农村地区", 20.0),
    ("airConditionerKitInfo", 22.0),
    ("开票日期", 14.0),
];

fn resolve_upload_columns(
    h: &HeaderMap,
    is_dig: bool,
    label: &str,
) -> Result<Vec<ReportColumn>, String> {
    (0..UPLOAD_COL_DEFS.len())
        .map(|col| {
            let optional =
                (!is_dig && matches!(col, 25 | 26)) || (is_dig && matches!(col, 44 | 58));
            if optional {
                return Ok(ReportColumn::new(None, UPLOAD_COL_DEFS[col].0));
            }
            let index = match col {
                22 => h.find_occurrence("图片1", 1),
                27 => h.find_occurrence("图片1", 2),
                31 => h.find(&["img5", "图片5"]),
                32 => h.find(&["img6", "图片6"]),
                56 => h.find(&["交旧品类", "oldExchangeType"]),
                _ => h.find(&[UPLOAD_COL_DEFS[col].0]),
            }
            .ok_or_else(|| format!("{}: 缺少必要列 [{}]", label, UPLOAD_COL_DEFS[col].0))?;
            let mut column = ReportColumn::new(Some(index), UPLOAD_COL_DEFS[col].0);
            if UPLOAD_COL_DEFS[col].0 == "状态" {
                column.kind = CellKind::CenteredText;
            }
            Ok(column)
        })
        .collect()
}

/// §5.4.1 第8项：构建`数电发票号码 → 开票日期`唯一索引，供异常开票日期兜底。
fn build_invoice_date_index(invoices: &SheetData) -> Result<UniqueIndex<NaiveDate>, String> {
    let inv_no = invoices.header.require("数电发票号码", "发票明细.xlsx")?;
    let inv_time = invoices.header.require("开票时间", "发票明细.xlsx")?;
    let mut invoice_dates = UniqueIndex::default();
    for row in &invoices[1..] {
        let key = cell_to_string(&row[inv_no]);
        if let (false, Some(dt)) = (key.is_empty(), parse_cell_datetime(&row[inv_time])) {
            invoice_dates.insert(key, dt.date());
        }
    }
    Ok(invoice_dates)
}

fn build_store_upload_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    app_up: &SheetData,
    dig_up: &SheetData,
    invoices: &SheetData,
) -> Result<Vec<String>, String> {
    let mut sheet =
        ReportSheetBuilder::new(wb, "3.门店上传明细（从门店银联后台每月导出后汇总）", s)?;
    sheet.set_freeze_panes(1, 0)?;

    let widths: Vec<f64> = UPLOAD_COL_DEFS.iter().map(|(_, w)| *w).collect();
    sheet.set_column_widths(&widths)?;

    let header_strs: Vec<&str> = UPLOAD_COL_DEFS.iter().map(|(name, _)| *name).collect();
    sheet.write_headers_with(&header_strs, |col| {
        [4, 7, 8, 10, 11, 12, 17, 24, 42, 47, 48, 49, 50, 51, 57, 59].contains(&col)
    })?;

    let app_map = resolve_upload_columns(&app_up.header, false, "已上传家电电脑.xlsx")?;
    let dig_map = resolve_upload_columns(&dig_up.header, true, "已上传数码.xlsx")?;
    let invoice_dates = build_invoice_date_index(invoices)?;

    for (up, map) in [(app_up, &app_map), (dig_up, &dig_map)] {
        let no_col = map[19]
            .source()
            .expect("发票号码已在 resolve_upload_columns 校验");
        let date_col = map[59]
            .source()
            .expect("开票日期已在 resolve_upload_columns 校验");
        for row in &up[1..] {
            let date = &row[date_col];
            let fixed = (!is_blank_cell(date) && parse_cell_datetime(date).is_none())
                .then(|| invoice_dates.get(&cell_to_string(&row[no_col])).copied())
                .flatten();
            match fixed {
                Some(fixed_date) => {
                    let cur_row = sheet.cur_row;
                    sheet
                        .ws
                        .set_row_height(cur_row, 22.0)
                        .map_err(ReportError::from)?;
                    for (col, column) in map[..59].iter().enumerate() {
                        sheet.write_cell(cur_row, col as u16, column.kind, column.cell(row))?;
                    }
                    sheet
                        .ws
                        .write_datetime_with_format(cur_row, 59, fixed_date, &s.normal_cells.date)
                        .map_err(ReportError::from)?;
                    sheet.cur_row += 1;
                }
                None => {
                    sheet.write_row(row, map)?;
                }
            }
        }
    }

    Ok([
        invoice_dates.warning("发票明细开票时间按数电发票号码"),
        sheet.take_date_warning(),
    ]
    .into_iter()
    .flatten()
    .collect())
}

#[cfg(test)]
mod tests {
    use super::*;
    use calamine::Data;
    use calamine::{DataType, Reader, open_workbook_auto};

    #[test]
    fn finance_preserves_terminal_status_without_mutating_shared_inputs() {
        use crate::jobs::uploaded;
        let root = finance_fixture("finance-terminal-status");
        let headers: Vec<_> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(
                uploaded::APPLIANCE_TAIL
                    .iter()
                    .map(|field| field.synonyms[0]),
            )
            .chain(["补贴金额"])
            .collect();
        write_fixture(
            &root,
            "已上传家电电脑.xlsx",
            &headers,
            &[&[
                ("商户号", "89813015722APT1"),
                ("状态", "审核终止"),
                ("检索参考号", "N123"),
            ]],
        );
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &crate::jobs::unionpay::HEADERS,
            &[&[("检索号", "N123")]],
        );
        let inputs = CommonInputs::load(&root).unwrap();
        let path = root.join("finance.xlsx");
        generate_with_inputs(&root, &path, &inputs).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let first = book.sheet_names()[0].clone();
        let final_rows = book.worksheet_range(&first).unwrap();
        assert_eq!(
            cell_to_string(final_rows.get_value((1, 24)).unwrap()),
            "审核终止"
        );
        let name = book.sheet_names()[3].clone();
        let range = book.worksheet_range(&name).unwrap();
        let rows: Vec<_> = range.rows().collect();
        let header = HeaderMap::from_header_row(rows[0]);
        assert_eq!(
            cell_to_string(&rows[1][header.require("状态", "output").unwrap()]),
            "审核终止"
        );
        assert_eq!(
            cell_to_string(
                &inputs.app_upload[1][inputs.app_upload.header.require("状态", "input").unwrap()]
            ),
            "审核终止"
        );
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn finance_invoice_flags_and_return_status_follow_confirmed_rules() {
        use crate::jobs::{unionpay, uploaded};
        let root = finance_fixture("finance-confirmed-states");
        let app_headers: Vec<_> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(
                uploaded::APPLIANCE_TAIL
                    .iter()
                    .map(|field| field.synonyms[0]),
            )
            .chain(["补贴金额"])
            .collect();
        write_fixture(
            &root,
            "已上传家电电脑.xlsx",
            &app_headers,
            &[
                &[
                    ("商户号", "001"),
                    ("检索参考号", "A"),
                    ("状态", "审核终止"),
                    ("发票号码", "blue"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "B"),
                    ("状态", "已回款"),
                    ("发票号码", "red"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "C"),
                    ("状态", "待审核"),
                    ("发票号码", "flushed"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "D"),
                    ("状态", "审核失败"),
                    ("发票号码", "failed"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "E"),
                    ("状态", "审核终止"),
                    ("发票号码", "missing"),
                ],
                &[("商户号", "001"), ("检索参考号", "F"), ("状态", "审核终止")],
            ],
        );
        let dig_headers: Vec<_> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(uploaded::DIGITAL_TAIL.iter().map(|field| field.synonyms[0]))
            .chain(["补贴金额"])
            .collect();
        write_fixture(
            &root,
            "已上传数码.xlsx",
            &dig_headers,
            &[&[
                ("商户号", "002"),
                ("检索参考号", "G"),
                ("状态", "审核终止"),
                ("发票号码", "blue"),
            ]],
        );
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &unionpay::HEADERS,
            &[
                &[("检索号", "A")],
                &[("检索号", "B")],
                &[("检索号", "C")],
                &[("检索号", "D")],
                &[("检索号", "E"), ("备注", "已退货")],
                &[("检索号", "F")],
                &[("检索号", "G")],
                &[("检索号", "H")],
            ],
        );
        write_fixture(
            &root,
            "发票明细.xlsx",
            &[
                "数电发票号码",
                "匹配单据号",
                "开票类型",
                "开票状态",
                "大类",
                "品牌",
                "主要商品名称",
                "开票时间",
            ],
            &[
                &[
                    ("数电发票号码", "blue"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "开票完成"),
                ],
                &[
                    ("数电发票号码", "red"),
                    ("开票类型", "红票"),
                    ("开票状态", "开票完成"),
                ],
                &[
                    ("数电发票号码", "flushed"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "已红冲"),
                ],
                &[
                    ("数电发票号码", "failed"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "开票失败"),
                ],
            ],
        );
        write_fixture(
            &root,
            "销售用券情况统计.xlsx",
            &[
                "参考号",
                "匹配单据号",
                "数电发票号码",
                "财务大类",
                "品牌",
                "商品名称",
            ],
            &[],
        );
        let source = root.join("已上传家电电脑.xlsx");
        let original = std::fs::read(&source).unwrap();
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let names = book.sheet_names();
        let final_rows = book.worksheet_range(&names[0]).unwrap();
        assert_eq!(final_rows.height(), 9);
        for (index, (status, flag)) in [
            ("审核终止", ""),
            ("已回款", "是"),
            ("待审核", "是"),
            ("审核失败", ""),
            ("已退货", ""),
            ("审核终止", ""),
            ("审核终止", ""),
            ("未提交", ""),
        ]
        .into_iter()
        .enumerate()
        {
            let row = index as u32 + 1;
            assert_eq!(
                cell_to_string(final_rows.get_value((row, 24)).unwrap()),
                status
            );
            assert_eq!(
                final_rows
                    .get_value((row, 26))
                    .map(cell_to_string)
                    .unwrap_or_default(),
                flag
            );
        }
        let uploads = book.worksheet_range(&names[3]).unwrap();
        let states: Vec<_> = uploads
            .rows()
            .skip(1)
            .map(|row| cell_to_string(&row[8]))
            .collect();
        assert_eq!(
            states,
            [
                "审核终止",
                "已回款",
                "待审核",
                "审核失败",
                "审核终止",
                "审核终止",
                "审核终止"
            ]
        );
        assert_eq!(std::fs::read(source).unwrap(), original);
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn finance_products_prefer_sales_and_fall_back_to_invoice_number() {
        use crate::jobs::{unionpay, uploaded};
        let root = finance_fixture("finance-product-chain");
        write_fixture(
            &root,
            "销售用券情况统计.xlsx",
            &[
                "商品名称",
                "品牌",
                "匹配单据号",
                "财务大类",
                "参考号",
                "数电发票号码",
            ],
            &[
                &[
                    ("参考号", "A"),
                    ("匹配单据号", "sale-a"),
                    ("商品名称", "美的 冰箱 销售完整名称"),
                    ("品牌", "美的"),
                    ("财务大类", "冰箱"),
                ],
                &[
                    ("匹配单据号", "sale-g"),
                    ("参考号", "H"),
                    ("商品名称", "华为 手机 完整名称"),
                    ("品牌", "华为（终端）"),
                    ("财务大类", "数码"),
                ],
                &[
                    ("匹配单据号", "decoy"),
                    ("商品名称", "小天鹅-洗衣机-TG12TP3"),
                    ("品牌", "美的"),
                    ("财务大类", "洗衣机"),
                    ("参考号", "E"),
                    ("数电发票号码", "missing"),
                ],
                &[("参考号", "F"), ("匹配单据号", "sale-g")],
                &[
                    ("商品名称", "空单据号不应匹配"),
                    ("数电发票号码", "blank-document"),
                ],
            ],
        );
        write_fixture(
            &root,
            "发票明细.xlsx",
            &[
                "开票状态",
                "匹配单据号",
                "数电发票号码",
                "开票类型",
                "大类",
                "品牌",
                "主要商品名称",
                "开票时间",
            ],
            &[
                &[
                    ("匹配单据号", "sale-a"),
                    ("数电发票号码", "old"),
                    ("大类", "冰箱"),
                    ("品牌", "海尔"),
                    ("主要商品名称", "海尔 冰箱 完整名称"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "已红冲"),
                ],
                &[
                    ("匹配单据号", "sale-a"),
                    ("数电发票号码", "new"),
                    ("大类", "冰箱"),
                    ("品牌", "海尔"),
                    ("主要商品名称", "海尔 冰箱 完整名称"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "开票完成"),
                ],
                &[("数电发票号码", "blank-document")],
                &[
                    ("匹配单据号", "absent-sale"),
                    ("数电发票号码", "absent-document"),
                ],
                &[
                    ("匹配单据号", "sale-g"),
                    ("数电发票号码", "digital"),
                    ("开票类型", "蓝票"),
                    ("开票状态", "开票完成"),
                    ("大类", "数码"),
                    ("品牌", "华为（终端）"),
                    ("主要商品名称", "华为 手机 完整名称"),
                ],
            ],
        );
        let headers = |tail: &[crate::jobs::uploaded::TailField]| {
            uploaded::FRONT_HEADERS
                .iter()
                .copied()
                .chain(tail.iter().map(|field| field.synonyms[0]))
                .chain(["补贴金额"])
                .collect::<Vec<_>>()
        };
        write_fixture(
            &root,
            "已上传家电电脑.xlsx",
            &headers(&uploaded::APPLIANCE_TAIL),
            &[
                &[
                    ("商户号", "001"),
                    ("检索参考号", "A"),
                    ("发票号码", "new"),
                    ("状态", "已回款"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "B"),
                    ("发票号码", "old"),
                    ("状态", "审核终止"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "C"),
                    ("发票号码", "blank-document"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "D"),
                    ("发票号码", "absent-document"),
                ],
                &[
                    ("商户号", "001"),
                    ("检索参考号", "E"),
                    ("发票号码", "missing"),
                ],
                &[("商户号", "001"), ("检索参考号", "F")],
            ],
        );
        write_fixture(
            &root,
            "已上传数码.xlsx",
            &headers(&uploaded::DIGITAL_TAIL),
            &[&[
                ("商户号", "002"),
                ("检索参考号", "G"),
                ("发票号码", "digital"),
            ]],
        );
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &unionpay::HEADERS,
            &[
                &[("检索号", "A")],
                &[("检索号", "B"), ("备注", "已退货")],
                &[("检索号", "C")],
                &[("检索号", "D")],
                &[("检索号", "E")],
                &[("检索号", "F")],
                &[("检索号", "G")],
                &[("检索号", "H")],
            ],
        );
        let source = std::fs::read(root.join("销售用券情况统计.xlsx")).unwrap();
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let name = book.sheet_names()[0].clone();
        let range = book.worksheet_range(&name).unwrap();
        let rows: Vec<_> = range.rows().collect();
        assert_eq!(rows.len(), 9);
        assert_eq!(cell_to_string(&rows[2][21]), "冰箱");
        assert_eq!(cell_to_string(&rows[2][22]), "海尔");
        assert_eq!(cell_to_string(&rows[2][23]), "海尔 冰箱 完整名称");
        assert_eq!(cell_to_string(&rows[1][21]), "冰箱");
        assert_eq!(cell_to_string(&rows[1][22]), "美的");
        assert_eq!(cell_to_string(&rows[1][23]), "美的 冰箱 销售完整名称");
        assert_eq!(cell_to_string(&rows[8][21]), "数码");
        assert_eq!(cell_to_string(&rows[8][22]), "华为（终端）");
        assert_eq!(cell_to_string(&rows[8][23]), "华为 手机 完整名称");
        assert_eq!(cell_to_string(&rows[8][24]), "未提交");
        assert_eq!(cell_to_string(&rows[8][25]), "digital");
        assert_eq!(cell_to_string(&rows[6][21]), "数码");
        assert_eq!(cell_to_string(&rows[6][22]), "华为（终端）");
        assert_eq!(cell_to_string(&rows[6][23]), "华为 手机 完整名称");
        assert_eq!(cell_to_string(&rows[6][25]), "digital");
        assert_eq!(cell_to_string(&rows[7][21]), "数码");
        assert_eq!(cell_to_string(&rows[7][22]), "华为（终端）");
        assert_eq!(cell_to_string(&rows[7][23]), "华为 手机 完整名称");
        assert_eq!(cell_to_string(&rows[5][21]), "洗衣机");
        assert_eq!(cell_to_string(&rows[5][22]), "美的");
        assert_eq!(cell_to_string(&rows[5][23]), "小天鹅-洗衣机-TG12TP3");
        assert_eq!(cell_to_string(&rows[5][25]), "missing");
        for row in [rows[3], rows[4]] {
            assert!(
                row[21..24]
                    .iter()
                    .all(|cell| cell_to_string(cell).is_empty())
            );
        }
        assert_eq!(cell_to_string(&rows[1][24]), "已回款");
        assert_eq!(cell_to_string(&rows[2][24]), "已退货");
        assert_eq!(cell_to_string(&rows[2][26]), "是");
        assert_eq!(
            std::fs::read(root.join("销售用券情况统计.xlsx")).unwrap(),
            source
        );
        std::fs::remove_dir_all(root).unwrap();
    }

    fn finance_fixture(label: &str) -> std::path::PathBuf {
        use crate::jobs::{refund::OUTPUT_FIELDS, unionpay::HEADERS, uploaded};
        let root = crate::test_support::unique_temp_path(label);
        std::fs::create_dir_all(&root).unwrap();
        for (name, tail, merchant) in [
            (
                "已上传家电电脑.xlsx",
                &uploaded::APPLIANCE_TAIL,
                "89813015722APT1",
            ),
            (
                "已上传数码.xlsx",
                &uploaded::DIGITAL_TAIL,
                "89813014812B06R",
            ),
        ] {
            let headers: Vec<_> = uploaded::FRONT_HEADERS
                .iter()
                .copied()
                .chain(tail.iter().map(|field| field.synonyms[0]))
                .chain(["补贴金额"])
                .collect();
            write_fixture(
                &root,
                name,
                &headers,
                &[&[("商户号", merchant), ("状态", "待审核")]],
            );
        }
        for (name, merchant) in [
            ("回款明细家电电脑.xlsx", "89813015722APT1"),
            ("回款明细数码.xlsx", "89813014812B06R"),
        ] {
            write_fixture(&root, name, &OUTPUT_FIELDS, &[&[("核销商编", merchant)]]);
        }
        write_fixture(
            &root,
            "销售用券情况统计.xlsx",
            &["参考号", "匹配单据号", "财务大类", "品牌", "商品名称"],
            &[],
        );
        write_fixture(
            &root,
            "发票明细.xlsx",
            &[
                "数电发票号码",
                "匹配单据号",
                "开票类型",
                "开票状态",
                "大类",
                "品牌",
                "主要商品名称",
                "开票时间",
            ],
            &[],
        );
        write_fixture(&root, "银联交易明细门店.xlsx", &HEADERS, &[]);
        root
    }

    fn write_fixture(root: &Path, name: &str, headers: &[&str], rows: &[&[(&str, &str)]]) {
        let mut book = Workbook::new();
        let sheet = book.add_worksheet();
        for (col, header) in headers.iter().enumerate() {
            sheet.write_string(0, col as u16, *header).unwrap();
        }
        for (row, values) in rows.iter().enumerate() {
            for (field, value) in *values {
                let col = headers.iter().position(|header| header == field).unwrap();
                sheet
                    .write_string(row as u32 + 1, col as u16, *value)
                    .unwrap();
            }
        }
        book.save(root.join(name)).unwrap();
    }

    #[test]
    fn upload_invoice_dates_fall_back_to_invoice_time_only_when_unparsable() {
        use crate::jobs::uploaded;
        let root = finance_fixture("finance-invoice-date");
        for (name, tail, rows) in [
            (
                "已上传家电电脑.xlsx",
                &uploaded::APPLIANCE_TAIL,
                &[
                    &[
                        ("商户号", "89813015722APT1"),
                        ("发票号码", "A1"),
                        ("开票日期", "2 2026年03月30日"),
                    ][..],
                    &[
                        ("商户号", "89813015722APT1"),
                        ("发票号码", " A2 "),
                        ("开票日期", "202610"),
                    ],
                    &[
                        ("商户号", "89813015722APT1"),
                        ("发票号码", "A3"),
                        ("开票日期", "2026-05-01"),
                    ],
                    &[("商户号", "89813015722APT1"), ("发票号码", "A4")],
                    &[
                        ("商户号", "89813015722APT1"),
                        ("发票号码", "A4"),
                        ("开票日期", "   "),
                    ],
                ][..],
            ),
            (
                "已上传数码.xlsx",
                &uploaded::DIGITAL_TAIL,
                &[
                    &[
                        ("商户号", "89813014812B06R"),
                        ("发票号码", "D1"),
                        ("开票日期", "坏日期"),
                    ][..],
                    &[
                        ("商户号", "89813014812B06R"),
                        ("发票号码", "D2"),
                        ("开票日期", "冲突"),
                    ],
                    &[
                        ("商户号", "89813014812B06R"),
                        ("发票号码", "D3"),
                        ("开票日期", "2 2026年09月09日"),
                    ],
                ][..],
            ),
        ] {
            let headers: Vec<_> = uploaded::FRONT_HEADERS
                .iter()
                .copied()
                .chain(tail.iter().map(|field| field.synonyms[0]))
                .chain(["补贴金额"])
                .collect();
            write_fixture(&root, name, &headers, rows);
        }
        write_fixture(
            &root,
            "发票明细.xlsx",
            &[
                "数电发票号码",
                "开票时间",
                "匹配单据号",
                "开票类型",
                "开票状态",
                "大类",
                "品牌",
                "主要商品名称",
            ],
            &[
                &[("数电发票号码", "A1"), ("开票时间", "2026-03-30 10:00:00")],
                &[("数电发票号码", "A2"), ("开票时间", "2026-10-08 09:00:00")],
                &[("数电发票号码", "A3"), ("开票时间", "2026-05-09 09:00:00")],
                &[("数电发票号码", "A4"), ("开票时间", "2026-05-09 09:00:00")],
                &[("数电发票号码", "D2"), ("开票时间", "2026-01-01 09:00:00")],
                &[("数电发票号码", "D2"), ("开票时间", "2026-01-02 09:00:00")],
                &[("数电发票号码", "D3"), ("开票时间", "2026-09-09 09:00:00")],
                &[("数电发票号码", "D3"), ("开票时间", "2026-09-09 18:00:00")],
            ],
        );
        let inputs = CommonInputs::load(&root).unwrap();
        let path = root.join("finance.xlsx");
        let warnings = generate_with_inputs(&root, &path, &inputs).unwrap();
        assert!(warnings.iter().any(|w| w.contains("D2")), "{warnings:?}");

        let mut book = open_workbook_auto(&path).unwrap();
        let name = book.sheet_names()[3].clone();
        let range = book.worksheet_range(&name).unwrap();
        let date = |row: usize| range.get_value((row as u32, 59)).unwrap().clone();
        let day = |row: usize| date(row).as_date().map(|d| d.to_string());
        assert_eq!(day(1).as_deref(), Some("2026-03-30"));
        assert_eq!(day(2).as_deref(), Some("2026-10-08"));
        assert_eq!(day(3).as_deref(), Some("2026-05-01"));
        assert_eq!(cell_to_string(&date(4)), "");
        assert_eq!(cell_to_string(&date(5)), "");
        assert_eq!(date(6), "坏日期");
        assert_eq!(date(7), "冲突");
        assert_eq!(day(8).as_deref(), Some("2026-09-09"));

        let col = inputs
            .app_upload
            .header
            .require("开票日期", "input")
            .unwrap();
        assert_eq!(
            cell_to_string(&inputs.app_upload[1][col]),
            "2 2026年03月30日"
        );
        let col = inputs
            .dig_upload
            .header
            .require("开票日期", "input")
            .unwrap();
        assert_eq!(
            cell_to_string(&inputs.dig_upload[3][col]),
            "2 2026年09月09日"
        );
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn finance_report_aligns_reordered_refunds_by_header() {
        use crate::jobs::refund::OUTPUT_FIELDS;
        let root = finance_fixture("finance-reordered");
        let mut app_headers = OUTPUT_FIELDS;
        app_headers.rotate_left(3);
        let mut dig_headers = OUTPUT_FIELDS;
        dig_headers.swap(10, 17);
        for (name, headers, merchant, product) in [
            (
                "回款明细家电电脑.xlsx",
                &app_headers,
                "89813015722APT1",
                "冰箱A",
            ),
            (
                "回款明细数码.xlsx",
                &dig_headers,
                "89813014812B06R",
                "手机B",
            ),
        ] {
            write_fixture(
                &root,
                name,
                headers,
                &[&[
                    ("核销商编", merchant),
                    ("补贴金额", "123.45"),
                    ("商品名称", product),
                    ("交易完成时间", "2025-10-13 12:00:00"),
                    ("补贴比例", "0.15"),
                ]],
            );
        }
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let range = book
            .worksheet_range("2.门店累计回款表（事业部财务下发，门店筛选自己的）")
            .unwrap();
        let rows: Vec<_> = range.rows().collect();
        for (col, field) in app_headers.iter().enumerate() {
            assert_eq!(cell_to_string(&rows[0][col]), *field);
        }
        let h = HeaderMap::from_header_row(rows[0]);
        for (row, product) in [(rows[1], "冰箱A"), (rows[2], "手机B")] {
            assert_eq!(
                row[h.require("补贴金额", "output").unwrap()],
                Data::Float(123.45)
            );
            assert_eq!(
                cell_to_string(&row[h.require("商品名称", "output").unwrap()]),
                product
            );
            assert_eq!(
                row[h.require("补贴比例", "output").unwrap()],
                Data::Float(0.15)
            );
            assert!(matches!(
                row[h.require("交易完成时间", "output").unwrap()],
                Data::DateTime(_)
            ));
        }
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn finance_report_formats_reordered_store_fields_by_name() {
        let root = finance_fixture("finance-reordered-store");
        let mut headers = crate::jobs::unionpay::HEADERS;
        headers.reverse();
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &headers,
            &[&[
                ("检索号", "00123456789N"),
                ("交易时间", "2026-09-14 10:18:09"),
                ("交易金额", "-123.45"),
                ("商户订单号", "000123"),
            ]],
        );
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        for sheet in [0, 1] {
            let range = book.worksheet_range_at(sheet).unwrap().unwrap();
            let rows: Vec<_> = range.rows().collect();
            let header = HeaderMap::from_header_row(rows[0]);
            assert_eq!(
                rows[1][header.require("交易金额", "output").unwrap()],
                Data::Float(-123.45)
            );
            assert_eq!(
                rows[1][header.require("商户订单号", "output").unwrap()],
                "000123"
            );
            assert!(matches!(
                rows[1][header.require("交易时间", "output").unwrap()],
                Data::DateTime(_)
            ));
            assert_eq!(
                rows[1][header.require("清算金额", "output").unwrap()],
                Data::Empty
            );
        }
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn finance_report_preserves_empty_zero_and_signed_amounts() {
        let root = finance_fixture("finance-empty-money");
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &crate::jobs::unionpay::HEADERS,
            &[
                &[("检索号", "empty")],
                &[("检索号", "zero"), ("清算金额", "0")],
                &[("检索号", "negative"), ("清算金额", "-12.34")],
                &[("检索号", "positive"), ("清算金额", "56.78")],
            ],
        );
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let final_rows = book
            .worksheet_range("最终匹配表（全部的国补发生数据上匹配）")
            .unwrap();
        let store_rows = book
            .worksheet_range("1.门店国补发生表（银联系统直接导出，不需要加工）")
            .unwrap();
        for (row, expected) in [
            (1, Data::Empty),
            (2, Data::Float(0.0)),
            (3, Data::Float(-12.34)),
            (4, Data::Float(56.78)),
        ] {
            assert_eq!(final_rows.get_value((row, 7)), Some(&expected));
            assert_eq!(store_rows.get_value((row, 6)), Some(&expected));
        }
        for col in [6, 8, 20] {
            assert_eq!(final_rows.get_value((1, col)), Some(&Data::Empty));
        }
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn final_products_use_invoice_number_and_cleaned_full_name() {
        let strings = |values: &[&str]| {
            values
                .iter()
                .map(|value| Data::String((*value).to_string()))
                .collect::<Vec<_>>()
        };
        let headers = strings(&[
            "清算时间",
            "交易时间",
            "终端号",
            "交易类型",
            "卡号",
            "交易金额",
            "清算金额",
            "手续费",
            "流水号",
            "检索号",
            "卡类型",
            "发卡行",
            "商户号",
            "商户名称",
            "分店简称",
            "商户订单号",
            "银商订单号",
            "交易方式",
            "分店",
            "优惠金额",
            "备注",
        ]);
        let mut store = vec![headers.clone()];
        for (reference, remark) in [
            ("ref-a", "已退货"),
            ("ref-b", ""),
            ("ref-c", ""),
            ("ref-d", ""),
        ] {
            let mut row = vec![Data::Empty; headers.len()];
            row[9] = Data::String(reference.to_string());
            row[16] = Data::String("order-that-must-not-match".to_string());
            row[20] = Data::String(remark.to_string());
            store.push(row);
        }
        // Reissued invoices provide their cleaned product fields directly.
        let uploads = vec![
            strings(&["检索参考号", "状态", "发票号码", "补贴金额", "更新时间"]),
            strings(&["ref-a", "审核通过未回款", "invoice-a", "1"]),
            strings(&["ref-b", "待审核", "", "1"]),
            strings(&["ref-c", "审核失败", "unmatched-invoice", "1"]),
        ];
        let digital = vec![uploads[0].clone()];
        let invoices = vec![
            strings(&[
                "数电发票号码",
                "开票类型",
                "开票状态",
                "大类",
                "品牌",
                "主要商品名称",
                "匹配单据号",
            ]),
            strings(&[
                "invoice-a",
                "蓝票",
                "开票完成",
                "冰箱",
                "海尔",
                "海尔 冰箱 BCD-123 完整商品名称",
            ]),
            strings(&[
                "old-invoice-a",
                "蓝票",
                "已红冲",
                "冰箱",
                "海尔",
                "海尔 冰箱 BCD-123 完整商品名称",
            ]),
        ];
        let mut workbook = Workbook::new();
        build_final_match_sheet(
            &mut workbook,
            &StylePool::default(),
            &SheetData::new(store.clone()),
            &SheetData::new(uploads.clone()),
            &SheetData::new(digital.clone()),
            &SheetData::new(invoices.clone()),
            &SheetData::new(vec![strings(&[
                "参考号",
                "财务大类",
                "品牌",
                "商品名称",
                "匹配单据号",
            ])]),
        )
        .unwrap();
        let path =
            std::env::temp_dir().join(format!("subsidy-products-{}.xlsx", std::process::id()));
        workbook.save(&path).unwrap();
        let mut output = open_workbook_auto(&path).unwrap();
        let range = output
            .worksheet_range("最终匹配表（全部的国补发生数据上匹配）")
            .unwrap();
        assert_eq!(range.width(), 27);
        let rows = range.rows().collect::<Vec<_>>();
        assert_eq!(rows[0][23], "产品型号");
        assert_eq!(rows[1][21], "冰箱");
        assert_eq!(rows[1][22], "海尔");
        assert_eq!(rows[1][23], "海尔 冰箱 BCD-123 完整商品名称");
        assert_eq!(rows[1][24], "已退货");
        assert_eq!(rows[1][25], "invoice-a");
        assert!(cell_to_string(&rows[1][26]).is_empty());
        for row in &rows[2..] {
            assert!(
                row[21..24]
                    .iter()
                    .all(|cell| cell_to_string(cell).is_empty())
            );
        }
        assert_eq!(rows[2][24], "待审核");
        assert_eq!(rows[3][25], "unmatched-invoice");
        assert_eq!(rows[4][24], "未提交");
        std::fs::remove_file(path).unwrap();

        let mut invalid_invoices = invoices.clone();
        invalid_invoices[0][3] = Data::String("wrong category column".to_string());
        let error = build_final_match_sheet(
            &mut Workbook::new(),
            &StylePool::default(),
            &SheetData::new(store.clone()),
            &SheetData::new(uploads.clone()),
            &SheetData::new(digital.clone()),
            &SheetData::new(invalid_invoices.clone()),
            &SheetData::new(vec![strings(&[
                "参考号",
                "财务大类",
                "品牌",
                "商品名称",
                "匹配单据号",
            ])]),
        )
        .unwrap_err();
        assert!(String::from(error).contains("发票明细.xlsx: 缺少必要列 [大类]"));
    }

    #[test]
    fn store_upload_sheet_aligns_all_60_heterogeneous_columns() {
        use crate::jobs::uploaded;
        use crate::test_support::unique_temp_path;

        let app_headers: Vec<&str> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(uploaded::APPLIANCE_TAIL.iter().map(|f| f.synonyms[0]))
            .chain(["补贴金额"])
            .collect();
        let dig_headers: Vec<&str> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(uploaded::DIGITAL_TAIL.iter().map(|f| f.synonyms[0]))
            .chain(["补贴金额"])
            .collect();

        let mut app_row = vec![Data::String(String::new()); app_headers.len()];
        let mut dig_row = vec![Data::String(String::new()); dig_headers.len()];
        let set_occ = |headers: &[&str], row: &mut [Data], name: &str, occ: usize, val: &str| {
            let idx = headers
                .iter()
                .enumerate()
                .filter(|(_, h)| **h == name)
                .nth(occ - 1)
                .map(|(i, _)| i)
                .unwrap_or_else(|| panic!("missing {name} #{occ}"));
            row[idx] = Data::String(val.into());
        };

        set_occ(&app_headers, &mut app_row, "实时清分UUID", 1, "APP-UUID");
        set_occ(&app_headers, &mut app_row, "图片1", 1, "APP-PROOF-IMG1");
        set_occ(&app_headers, &mut app_row, "图片1", 2, "APP-GROUP-IMG1");
        set_occ(&app_headers, &mut app_row, "img5", 1, "APP-IMG5");
        set_occ(&app_headers, &mut app_row, "img6", 1, "APP-IMG6");
        set_occ(&app_headers, &mut app_row, "EEG", 1, "APP-EEG-1");
        set_occ(&app_headers, &mut app_row, "交旧品类", 1, "APP-OLD-CAT");
        set_occ(
            &app_headers,
            &mut app_row,
            "airConditionerKitInfo",
            1,
            "APP-KIT",
        );
        set_occ(&app_headers, &mut app_row, "开票日期", 1, "2026-05-01");

        set_occ(&dig_headers, &mut dig_row, "实时清分UUID", 1, "DIG-UUID");
        set_occ(&dig_headers, &mut dig_row, "图片1", 1, "DIG-PROOF-IMG1");
        set_occ(&dig_headers, &mut dig_row, "IMEI1", 1, "DIG-IMEI1");
        set_occ(&dig_headers, &mut dig_row, "IMEI2", 1, "DIG-IMEI2");
        set_occ(&dig_headers, &mut dig_row, "图片1", 2, "DIG-GROUP-IMG1");
        set_occ(&dig_headers, &mut dig_row, "图片5", 1, "DIG-IMG5");
        set_occ(&dig_headers, &mut dig_row, "图片6", 1, "DIG-IMG6");
        set_occ(
            &dig_headers,
            &mut dig_row,
            "oldExchangeType",
            1,
            "DIG-OLD-CAT",
        );
        set_occ(&dig_headers, &mut dig_row, "开票日期", 1, "2026-05-02");

        let app_up = SheetData::new(vec![
            app_headers
                .iter()
                .map(|h| Data::String((*h).into()))
                .collect(),
            app_row,
        ]);
        let dig_up = SheetData::new(vec![
            dig_headers
                .iter()
                .map(|h| Data::String((*h).into()))
                .collect(),
            dig_row,
        ]);
        let invoices = SheetData::new(vec![vec![
            Data::String("数电发票号码".into()),
            Data::String("开票时间".into()),
        ]]);

        let path = unique_temp_path("store-upload-60col").with_extension("xlsx");
        let mut wb = Workbook::new();
        let warnings =
            build_store_upload_sheet(&mut wb, &StylePool::default(), &app_up, &dig_up, &invoices)
                .unwrap();
        assert!(warnings.is_empty());
        wb.save(&path).unwrap();

        let mut book = open_workbook_auto(&path).unwrap();
        let range = book
            .worksheet_range("3.门店上传明细（从门店银联后台每月导出后汇总）")
            .unwrap();
        std::fs::remove_file(&path).unwrap();
        assert_eq!(range.width(), 60);
        let rows: Vec<_> = range.rows().collect();
        assert_eq!(rows.len(), 3);
        let (app, dig) = (rows[1], rows[2]);

        // 第 23 列（凭证 图片1）与第 28 列（组图 图片1）分别定位。
        assert_eq!(cell_to_string(&app[22]), "APP-PROOF-IMG1");
        assert_eq!(cell_to_string(&app[27]), "APP-GROUP-IMG1");
        assert_eq!(cell_to_string(&dig[22]), "DIG-PROOF-IMG1");
        assert_eq!(cell_to_string(&dig[27]), "DIG-GROUP-IMG1");
        // 第 26–27 列：数码 IMEI1/IMEI2，家电留空。
        assert_eq!(cell_to_string(&app[25]), "");
        assert_eq!(cell_to_string(&app[26]), "");
        assert_eq!(cell_to_string(&dig[25]), "DIG-IMEI1");
        assert_eq!(cell_to_string(&dig[26]), "DIG-IMEI2");
        // 第 32–33 列：img5/img6 与 图片5/图片6 归一化对齐。
        assert_eq!(cell_to_string(&app[31]), "APP-IMG5");
        assert_eq!(cell_to_string(&app[32]), "APP-IMG6");
        assert_eq!(cell_to_string(&dig[31]), "DIG-IMG5");
        assert_eq!(cell_to_string(&dig[32]), "DIG-IMG6");
        // 第 45、59 列：家电 EEG 与 airConditionerKitInfo，数码留空。
        assert_eq!(cell_to_string(&app[44]), "APP-EEG-1");
        assert_eq!(cell_to_string(&app[58]), "APP-KIT");
        assert_eq!(cell_to_string(&dig[44]), "");
        assert_eq!(cell_to_string(&dig[58]), "");
        // 第 57 列：交旧品类 / oldExchangeType 同义词对齐。
        assert_eq!(cell_to_string(&app[56]), "APP-OLD-CAT");
        assert_eq!(cell_to_string(&dig[56]), "DIG-OLD-CAT");
    }

    #[test]
    fn store_refund_sheet_appends_optional_smart_home_for_both_store_codes() {
        use crate::jobs::refund::OUTPUT_FIELDS;
        let root = finance_fixture("finance-smart-home");
        write_fixture(
            &root,
            "回款明细智能家居.xlsx",
            &OUTPUT_FIELDS,
            &[
                &[
                    ("核销商编", "89813015722APT1"),
                    ("商品名称", "智能烟机"),
                    ("补贴金额", "254.85"),
                ],
                &[
                    ("核销商编", "89813014812B06R"),
                    ("商品名称", "智能耳机"),
                    ("补贴金额", "119.85"),
                ],
                &[
                    ("核销商编", "OTHER"),
                    ("商品名称", "他店商品"),
                    ("补贴金额", "99.00"),
                ],
            ],
        );
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let range = book
            .worksheet_range("2.门店累计回款表（事业部财务下发，门店筛选自己的）")
            .unwrap();
        let rows: Vec<_> = range.rows().collect();
        // 1 表头 + 1 家电 + 1 数码 + 2 智能家居（他店行已排除）
        assert_eq!(rows.len(), 5);
        let h = HeaderMap::from_header_row(rows[0]);
        let product = h.require("商品名称", "output").unwrap();
        assert_eq!(cell_to_string(&rows[3][product]), "智能烟机");
        assert_eq!(cell_to_string(&rows[4][product]), "智能耳机");
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn final_match_preserves_reference_and_product_whitespace_and_two_digit_year_falls_back() {
        let root = finance_fixture("finance-raw-match-and-2digit-date");
        write_fixture(
            &root,
            "银联交易明细门店.xlsx",
            &[
                "清算时间",
                "交易时间",
                "终端号",
                "交易类型",
                "卡号",
                "交易金额",
                "清算金额",
                "手续费",
                "T0手续费",
                "D1手续费",
                "流水号",
                "检索号",
                "卡类型",
                "发卡行",
                "商户号",
                "商户名称",
                "分店简称",
                "商户订单号",
                "银商订单号",
                "交易方式",
                "分店",
                "优惠金额",
                "分期手续费",
                "付款附言",
                "备注",
                "买家ID",
            ],
            &[
                &[("检索号", " REF-PAD "), ("备注", "")],
                &[("检索号", "REF-PAD"), ("备注", "")],
                &[("检索号", "REF-INV"), ("备注", "")],
            ],
        );
        write_fixture(
            &root,
            "销售用券情况统计.xlsx",
            &[
                "参考号",
                "财务大类",
                "品牌",
                "商品名称",
                "匹配单据号",
                "补贴额",
                "数量",
                "备注",
            ],
            &[&[
                ("参考号", " REF-PAD "),
                ("财务大类", "空调"),
                ("品牌", "美的"),
                ("商品名称", " 美的空调 "),
                ("匹配单据号", "D1"),
                ("补贴额", "100"),
                ("数量", "1"),
                ("备注", "已回款"),
            ]],
        );
        write_fixture(
            &root,
            "发票明细.xlsx",
            &[
                "数电发票号码",
                "开票类型",
                "开票状态",
                "大类",
                "品牌",
                "主要商品名称",
                "匹配单据号",
                "开票时间",
            ],
            &[&[
                ("数电发票号码", "INV-2DIGIT"),
                ("开票类型", "蓝票"),
                ("开票状态", "开票完成"),
                ("大类", "冰箱"),
                ("品牌", "海尔"),
                ("主要商品名称", " 海尔-冰箱-500 "),
                ("匹配单据号", "D2"),
                ("开票时间", "2026-03-30 10:00:00"),
            ]],
        );
        let mut app_headers = vec![
            "实时清分UUID",
            "商户号",
            "商户名称",
            "订单号",
            "交易日期",
            "交易金额",
            "检索参考号",
            "模版类型",
            "状态",
            "描述",
            "提交时间",
            "更新时间",
            "终端号",
            "分店id",
            "分店名",
            "所在地区",
            "详细地址",
            "地区编码",
            "tel",
            "发票号码",
            "发票金额",
            "购买方名称",
            "图片1",
            "S/N码",
            "是否属于 AI 产品",
            "图片1",
            "图片2",
            "图片3",
            "图片4",
            "img5",
            "img6",
            "img7",
            "img8",
            "img9",
            "img10",
            "img11",
            "img12",
            "img13",
            "img14",
            "img15",
            "签收时间",
            "remark",
            "EEG",
            "物流单号",
            "erpOrderNum",
            "ocrModify",
            "modifyStatus",
            "introduceInvoiceFlag",
            "是否交旧",
            "是否自提",
            "receiverName",
            "productCode",
            "subsideAmt",
            "productName",
            "交旧品类",
            "收货地址是否农村地区",
            "airConditionerKitInfo",
            "开票日期",
            "补贴金额",
        ];
        // 复用已有上传最小测试结构写出含 2 位年开票日期的上传行。
        write_fixture(
            &root,
            "已上传家电电脑.xlsx",
            &app_headers,
            &[
                &[
                    ("实时清分UUID", "U1"),
                    ("商户号", "89813015722APT1"),
                    ("检索参考号", "REF-INV"),
                    ("状态", "已回款"),
                    ("发票号码", "INV-2DIGIT"),
                    ("开票日期", "26-03-30"),
                    ("补贴金额", "100"),
                ],
                &[
                    ("实时清分UUID", "U2"),
                    ("商户号", "89813015722APT1"),
                    ("检索参考号", " REF-PAD "),
                    ("状态", "已回款"),
                    ("补贴金额", "100"),
                ],
            ],
        );
        app_headers.clear();
        let path = root.join("finance.xlsx");
        generate_store_finance_workbook(&root, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();

        let match_sheet = book
            .worksheet_range("最终匹配表（全部的国补发生数据上匹配）")
            .unwrap();
        let match_rows: Vec<_> = match_sheet.rows().collect();
        // 行 1、行 2：参考号去掉首尾空白后都是 REF-PAD，命中同一销售和已上传记录；商品名称保留空格。
        assert_eq!(match_rows[1][21], Data::String("空调".into()));
        assert_eq!(match_rows[1][23], Data::String(" 美的空调 ".into()));
        assert_eq!(match_rows[1][24], Data::String("已回款".into()));
        assert_eq!(match_rows[2][21], Data::String("空调".into()));
        assert_eq!(match_rows[2][23], Data::String(" 美的空调 ".into()));
        assert_eq!(match_rows[2][24], Data::String("已回款".into()));
        // 行 3：发票兜底保留主要商品名称首尾空格。
        assert_eq!(match_rows[3][23], Data::String(" 海尔-冰箱-500 ".into()));

        // 3.门店上传明细："26-03-30" 不得当合法日期写出负序列号，应兜底为 2026-03-30。
        let up_sheet = book
            .worksheet_range("3.门店上传明细（从门店银联后台每月导出后汇总）")
            .unwrap();
        let up_rows: Vec<_> = up_sheet.rows().collect();
        assert_eq!(
            up_rows[1][59].as_date(),
            chrono::NaiveDate::from_ymd_opt(2026, 3, 30)
        );
        std::fs::remove_dir_all(root).unwrap();
    }
}
