use chrono::{FixedOffset, Utc};
use rust_decimal::Decimal;
use rust_xlsxwriter::{Format, Workbook, Worksheet};
use std::path::Path;

use super::excel::{ReportError, ReportSheetBuilder};
use super::styles::StylePool;

use super::data::{CommonInputs, ReportColumn};
use super::summary_data::{
    AnomalyColors, AnomalyDatasets, BrandOccurrence, CategoryBrandSummary, ClosingSummary,
    CurrentUploads, DetailSection, OCCURRENCE_METRICS, SUMMARY_STATUSES, SummaryMetrics, summaries,
};

/// Generate Workbook 1: 国补上传情况汇总.xlsx (7 Sheets)
#[cfg(test)]
pub(crate) fn generate_summary_workbook(
    input_dir: &Path,
    output_path: &Path,
) -> Result<(), String> {
    let inputs = CommonInputs::load(input_dir)?;
    generate_with_inputs(output_path, &inputs, &AnomalyColors::default()).map(|_| ())
}

pub(crate) fn generate_with_inputs(
    output_path: &Path,
    inputs: &CommonInputs,
    colors: &AnomalyColors,
) -> Result<Vec<String>, String> {
    let mut workbook = Workbook::new();
    let styles = StylePool::default();

    let uploads = CurrentUploads::from_sheets(&inputs.app_upload, &inputs.dig_upload)?;
    let metrics = SummaryMetrics::calculate_with_uploads(
        &inputs.sales,
        &inputs.app_upload,
        &inputs.dig_upload,
        &uploads,
    )?;
    // 报表规则第4.2.1节：固定按北京时间（UTC+8）确定“今日”，避免 UTC 宿主机凌晨跨日偏移。
    let beijing = FixedOffset::east_opt(8 * 3600).expect("UTC+8 offset is valid");
    let today = Utc::now().with_timezone(&beijing).date_naive();
    let (category_brands, closing, upload_warnings) = summaries(
        &inputs.sales,
        &inputs.app_upload,
        &inputs.dig_upload,
        &uploads,
        &inputs.invoices,
        today,
    )?;
    let occurrence = BrandOccurrence::from_sales(&inputs.sales)?;
    let datasets = AnomalyDatasets::extract_with_uploads(inputs, colors, &uploads)?;

    build_summary_sheet(&mut workbook, &styles, &metrics)?;
    build_category_brand_sheet(&mut workbook, &styles, &category_brands)?;
    let mut warnings = Vec::new();
    if let Some(warning) = metrics.duplicate_warning() {
        warnings.push(warning);
    }
    warnings.extend(upload_warnings);
    if let Some(warning) = datasets.warning() {
        warnings.push(warning);
    }
    if let Some(w) = build_failed_records_sheet(&mut workbook, &styles, datasets.failed())? {
        warnings.push(w);
    }
    if let Some(w) = build_refund_anomaly_sheet(&mut workbook, &styles, datasets.refunds())? {
        warnings.push(w);
    }
    if let Some(w) = build_invoice_anomaly_sheet(&mut workbook, &styles, datasets.invoices())? {
        warnings.push(w);
    }
    build_occurrence_sheet(&mut workbook, &styles, &occurrence)?;
    build_closing_sheet(&mut workbook, &styles, &closing)?;

    workbook
        .save(output_path)
        .map_err(|e| format!("保存工作簿一失败: {}", e))?;

    Ok(warnings)
}

/// 按区块表头写列头，再逐行写入；列类型由表头字段名决定。
fn write_detail_section(
    sheet: &mut ReportSheetBuilder<'_>,
    section: &DetailSection,
) -> Result<(), ReportError> {
    let headers: Vec<&str> = section.headers().iter().map(String::as_str).collect();
    sheet.write_headers(&headers)?;
    let columns: Vec<_> = headers
        .iter()
        .enumerate()
        .map(|(col, field)| ReportColumn::new(Some(col), field))
        .collect();
    for (index, row) in section.rows().iter().enumerate() {
        if section.is_highlighted(index) {
            sheet.write_highlighted_row(row, &columns)?;
        } else {
            sheet.write_row(row, &columns)?;
        }
    }
    Ok(())
}

/// 两层表头：首列纵向合并，其后每个分组横向合并并在第二行写入子列名。
fn write_grouped_header(
    sheet: &mut ReportSheetBuilder<'_>,
    leading: &[&str],
    groups: &[&str],
    sub: &[&str],
) -> Result<(), ReportError> {
    let (top, s) = (sheet.cur_row, sheet.styles);
    sheet.ws.set_row_height(top, 30.0)?;
    sheet.ws.set_row_height(top + 1, 30.0)?;
    for (col, label) in leading.iter().enumerate() {
        let col = col as u16;
        sheet
            .ws
            .merge_range(top, col, top + 1, col, label, &s.col_header_center)?;
    }
    for (index, group) in groups.iter().enumerate() {
        let col = (leading.len() + index * sub.len()) as u16;
        let last = col + sub.len() as u16 - 1;
        sheet
            .ws
            .merge_range(top, col, top, last, group, &s.col_header_center)?;
        for (offset, label) in sub.iter().enumerate() {
            sheet.ws.write_string_with_format(
                top + 1,
                col + offset as u16,
                *label,
                &s.col_header_center,
            )?;
        }
    }
    sheet.cur_row += 2;
    Ok(())
}

fn to_wan(amount: Decimal) -> Decimal {
    // 先换成万元再逢五进一。合计必须加这些已舍入值，不能先加元再只舍入一次。
    crate::utils::numbers::round_cents(amount / Decimal::from(10000))
}

/// 家电电脑、数码各自舍入后的万元。合计是这两列相加，不再保留舍入前的精确合计。
#[derive(Clone, Copy)]
struct ClassWan {
    app: Decimal,
    dig: Decimal,
}

impl ClassWan {
    fn from_classes([(app, _), (dig, _), _]: [(Decimal, i64); 3]) -> Self {
        Self {
            app: to_wan(app),
            dig: to_wan(dig),
        }
    }

    fn columns(self) -> [Decimal; 3] {
        [self.app, self.dig, self.app + self.dig]
    }

    fn add(self, other: Self) -> Self {
        Self {
            app: self.app + other.app,
            dig: self.dig + other.dig,
        }
    }

    fn sub(self, other: Self) -> Self {
        Self {
            app: self.app - other.app,
            dig: self.dig - other.dig,
        }
    }
}

/// 汇总表要写的万元。未回款、未上传、回款+通过都从这些已舍入字段加减，不按行名再查一次。
#[derive(Clone, Copy)]
struct ShownWan {
    occur: ClassWan,
    paid: ClassWan,
    pass: ClassWan,
    wait: ClassWan,
    fail: ClassWan,
}

impl ShownWan {
    fn from_metrics(m: &SummaryMetrics) -> Self {
        let ([occur, paid, _], [pass, wait, fail, _]) = m.rows();
        Self {
            occur: ClassWan::from_classes(occur.1.by_class()),
            paid: ClassWan::from_classes(paid.1.by_class()),
            pass: ClassWan::from_classes(pass.1.by_class()),
            wait: ClassWan::from_classes(wait.1.by_class()),
            fail: ClassWan::from_classes(fail.1.by_class()),
        }
    }

    fn unpaid(self) -> ClassWan {
        self.occur.sub(self.paid)
    }

    fn paid_and_pass(self) -> ClassWan {
        self.paid.add(self.pass)
    }

    fn unup(self) -> ClassWan {
        self.unpaid().sub(self.pass).sub(self.wait).sub(self.fail)
    }
}

/// 品类品牌汇总与收尾表共用的显示行：金额已换算为万元，`blank` 表示原始金额和数量都为 0。
#[derive(Clone, Copy)]
struct PairCells<const N: usize> {
    amounts: [Decimal; N],
    counts: [i64; N],
    blank: [bool; N],
}

impl<const N: usize> PairCells<N> {
    fn zero() -> Self {
        Self {
            amounts: [Decimal::ZERO; N],
            counts: [0; N],
            blank: [true; N],
        }
    }

    fn set(&mut self, index: usize, amount: Decimal, count: i64) {
        let wan = to_wan(amount);
        self.counts[index] = count;
        self.blank[index] = wan.is_zero() && count == 0;
        if !self.blank[index] {
            self.amounts[index] = wan;
        }
    }

    fn add(&mut self, other: Self) {
        for index in 0..N {
            self.amounts[index] += other.amounts[index];
            self.counts[index] += other.counts[index];
        }
    }

    fn finish(&mut self) {
        for index in 0..N {
            self.blank[index] = self.amounts[index].is_zero() && self.counts[index] == 0;
        }
    }

    fn write_pairs(
        &self,
        ws: &mut Worksheet,
        row: u32,
        cols: [u16; N],
        money: &Format,
        count: &Format,
        blank: &Format,
    ) -> Result<(), ReportError> {
        for (col, index) in cols.into_iter().zip(0..N) {
            if self.blank[index] {
                ws.write_blank(row, col, blank)?;
                ws.write_blank(row, col + 1, blank)?;
            } else {
                ws.write_with_format(row, col, self.amounts[index], money)?;
                ws.write_number_with_format(row, col + 1, self.counts[index] as f64, count)?;
            }
        }
        Ok(())
    }
}

/// 报表规则第4.2.1/4.7.1节：数码单行合并 A:B，空大类不附总计，其余大类后附总计并纵向合并 A 列，末行写全表总计。
fn write_category_table<'a, const N: usize, B>(
    ws: &mut Worksheet,
    mut row_idx: u32,
    s: &StylePool,
    groups: impl IntoIterator<Item = (&'a str, PairCells<N>, Vec<(&'a str, B)>)>,
    show_brand: impl Fn(B) -> PairCells<N>,
    write_row: impl Fn(&mut Worksheet, u32, PairCells<N>, bool) -> Result<(), ReportError>,
) -> Result<(), ReportError> {
    let mut grand = PairCells::zero();
    for (cat, digital_row, brands) in groups {
        if cat == "数码" {
            grand.add(digital_row);
            ws.set_row_height(row_idx, 22.0)?;
            ws.merge_range(row_idx, 0, row_idx, 1, cat, &s.subtotal_text_center)?;
            write_row(ws, row_idx, digital_row, true)?;
            row_idx += 1;
            continue;
        }
        let start_row = row_idx;
        let mut category = PairCells::zero();
        for (brand, metrics) in brands {
            let shown = show_brand(metrics);
            category.add(shown);
            grand.add(shown);
            ws.set_row_height(row_idx, 22.0)?;
            ws.write_string_with_format(row_idx, 0, cat, &s.normal_cells.text_center)?;
            ws.write_string_with_format(row_idx, 1, brand, &s.normal_cells.text_left)?;
            write_row(ws, row_idx, shown, false)?;
            row_idx += 1;
        }
        // 空财务大类只有未匹配行，不再加一行与它相同的总计。
        if cat.is_empty() {
            if row_idx > start_row + 1 {
                ws.merge_range(
                    start_row,
                    0,
                    row_idx - 1,
                    0,
                    cat,
                    &s.normal_cells.text_center,
                )?;
            }
            continue;
        }
        category.finish();
        ws.set_row_height(row_idx, 22.0)?;
        ws.write_string_with_format(row_idx, 0, cat, &s.normal_cells.text_center)?;
        ws.write_string_with_format(row_idx, 1, "总计", &s.tip_row)?;
        write_row(ws, row_idx, category, true)?;
        let end_row = row_idx;
        row_idx += 1;
        if end_row > start_row {
            ws.merge_range(start_row, 0, end_row, 0, cat, &s.normal_cells.text_center)?;
        }
    }
    grand.finish();
    ws.set_row_height(row_idx, 22.0)?;
    ws.merge_range(row_idx, 0, row_idx, 1, "总计", &s.subtotal_text_center)?;
    write_row(ws, row_idx, grand, true)
}

const BRAND_SHOWN: usize = 5;
const BRAND_PAIR_COLS: [u16; BRAND_SHOWN] = [2, 4, 6, 8, 10];

fn brand_columns(statuses: [(Decimal, i64); 6]) -> PairCells<BRAND_SHOWN> {
    let mut row = PairCells::zero();
    for (index, (_, (amt, cnt))) in SUMMARY_STATUSES
        .into_iter()
        .zip(statuses)
        .filter(|(name, _)| *name != "已上传")
        .enumerate()
    {
        row.set(index, amt, cnt);
    }
    row
}

fn write_tip_row(sheet: &mut ReportSheetBuilder<'_>) -> Result<(), ReportError> {
    let row = sheet.cur_row;
    sheet.ws.set_row_height(row, 22.0)?;
    sheet
        .ws
        .merge_range(row, 0, row, 6, "未回款具体情况", &sheet.styles.tip_row)?;
    sheet.cur_row += 1;
    Ok(())
}

fn build_summary_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    m: &SummaryMetrics,
) -> Result<(), ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "汇总", s)?;
    sheet
        .set_column_widths(&[38.0, 20.0, 20.0, 20.0, 20.0, 20.0, 20.0])?
        .write_title_block(
            6,
            "国补上传情况汇总",
            "数据截止口径：按所提供源文件全量数据统计；金额单位：万元",
        )?
        .write_section_header(6, "一、金额与数量汇总")?;
    let groups = ["家电电脑", "数码", "合计"];
    write_grouped_header(&mut sheet, &["项目"], &groups, &["金额（万元）", "笔数"])?;

    let shown = ShownWan::from_metrics(m);
    let ([occur, paid, unpaid], [pass, wait, fail, unup]) = m.rows();
    for (name, row, amounts) in [
        (occur.0, occur.1, shown.occur),
        (paid.0, paid.1, shown.paid),
        (unpaid.0, unpaid.1, shown.unpaid()),
    ] {
        write_summary_line(
            &mut sheet,
            s,
            name,
            amounts.columns(),
            row.by_class().map(|(_, count)| count as f64),
            22.0,
            &s.int_count,
        )?;
    }
    write_tip_row(&mut sheet)?;
    for (name, row, amounts) in [
        (pass.0, pass.1, shown.pass),
        (wait.0, wait.1, shown.wait),
        (fail.0, fail.1, shown.fail),
        (unup.0, unup.1, shown.unup()),
    ] {
        write_summary_line(
            &mut sheet,
            s,
            name,
            amounts.columns(),
            row.by_class().map(|(_, count)| count as f64),
            22.0,
            &s.int_count,
        )?;
    }

    sheet
        .write_blank_row(8.0)?
        .write_section_header(6, "二、结构与比率分析")?;
    write_grouped_header(
        &mut sheet,
        &["指标"],
        &groups,
        &["金额（万元）", "占比/比率"],
    )?;

    let ([occur, paid, combined, unpaid], [pass, wait, fail, unup]) = m.ratios();
    for (name, values, amounts) in [
        (occur.0, occur.1, shown.occur),
        (paid.0, paid.1, shown.paid),
        (combined.0, combined.1, shown.paid_and_pass()),
        (unpaid.0, unpaid.1, shown.unpaid()),
    ] {
        write_summary_line(
            &mut sheet,
            s,
            name,
            amounts.columns(),
            values,
            24.0,
            &s.normal_cells.percent,
        )?;
    }
    write_tip_row(&mut sheet)?;
    for (name, values, amounts) in [
        (pass.0, pass.1, shown.pass),
        (wait.0, wait.1, shown.wait),
        (fail.0, fail.1, shown.fail),
        (unup.0, unup.1, shown.unup()),
    ] {
        write_summary_line(
            &mut sheet,
            s,
            name,
            amounts.columns(),
            values,
            24.0,
            &s.normal_cells.percent,
        )?;
    }

    sheet
        .write_blank_row(8.0)?
        .write_section_header(6, "口径说明")?;

    let notes = [
        "1. 国补发生额及发生数量取自《销售用券情况统计.xlsx》；数量按“数量”字段净额统计，包含退货负数冲减。",
        "2. “财务大类=数码”计入数码，其余财务大类计入家电电脑。",
        "3. 已回款、审核通过未回款、待审核、审核失败取自两份“已上传”明细；金额汇总“补贴金额”，数量按明细记录数（同一实时清分UUID的重复记录只计更新时间最新的状态）；审核终止不计入上述金额、笔数及失败明细。",
        "4. 未回款=国补发生额-国补回款额；未上传=未回款-审核通过未回款-待审核-审核失败。",
        "5. 回款率=国补回款额/国补发生额；综合回款率=(国补回款额+审核通过未回款额)/国补发生额。",
    ];
    for note in notes {
        let r = sheet.cur_row;
        sheet.ws.set_row_height(r, 28.0)?;
        sheet
            .ws
            .merge_range(r, 0, r, 6, note, &s.normal_cells.text_left)?;
        sheet.cur_row += 1;
    }

    Ok(())
}

fn write_summary_line(
    sheet: &mut ReportSheetBuilder<'_>,
    s: &StylePool,
    name: &str,
    amounts: [Decimal; 3],
    companions: [f64; 3],
    height: f64,
    companion_fmt: &Format,
) -> Result<(), ReportError> {
    let (r, ws) = (sheet.cur_row, &mut *sheet.ws);
    ws.set_row_height(r, height)?;
    ws.write_string_with_format(r, 0, name, &s.normal_cells.text_left)?;
    for (i, (amount, companion)) in amounts.into_iter().zip(companions).enumerate() {
        let col = 1 + 2 * i as u16;
        ws.write_with_format(r, col, amount, &s.normal_cells.money)?;
        ws.write_number_with_format(r, col + 1, companion, companion_fmt)?;
    }
    sheet.cur_row += 1;
    Ok(())
}

/// 报表规则第4.2.2节：国补发生额、未上传各占两行表头；昨日、今日、本月放在「本月上传情况」下。
fn write_category_brand_header(sheet: &mut ReportSheetBuilder<'_>) -> Result<(), ReportError> {
    let top = sheet.cur_row;
    let ws = &mut *sheet.ws;
    let fmt = &sheet.styles.col_header_center;
    for offset in 0..3 {
        ws.set_row_height(top + offset, 30.0)?;
    }
    ws.merge_range(top, 0, top + 2, 0, "财务大类", fmt)?;
    ws.merge_range(top, 1, top + 2, 1, "品牌", fmt)?;
    ws.merge_range(top, 2, top + 1, 3, "国补发生额", fmt)?;
    ws.merge_range(top, 4, top + 1, 5, "未上传", fmt)?;
    ws.merge_range(top, 6, top, 11, "本月上传情况", fmt)?;
    ws.merge_range(top + 1, 6, top + 1, 7, "昨日上传", fmt)?;
    ws.merge_range(top + 1, 8, top + 1, 9, "今日上传", fmt)?;
    ws.merge_range(top + 1, 10, top + 1, 11, "本月单月累计上传", fmt)?;
    for col in [2, 4, 6, 8, 10] {
        ws.write_string_with_format(top + 2, col, "金额（万元）", fmt)?;
        ws.write_string_with_format(top + 2, col + 1, "数量", fmt)?;
    }
    sheet.cur_row += 3;
    Ok(())
}

fn build_category_brand_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    summary: &CategoryBrandSummary,
) -> Result<(), ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "品类品牌汇总", s)?;
    let mut widths = vec![16.0; 12];
    widths[1] = 20.0;
    sheet.set_column_widths(&widths)?.write_title_block(
        11,
        "品类品牌汇总",
        "数据源：销售用券情况统计.xlsx、已上传明细、发票明细.xlsx；已排除退货-原单、退货-退单；金额单位：万元",
    )?;
    write_category_brand_header(&mut sheet)?;

    let groups = summary.categories().iter().map(|group| {
        let brands = group
            .brands()
            .iter()
            .map(|brand| (brand.brand(), brand.statuses()))
            .collect();
        (group.category(), brand_columns(group.totals()), brands)
    });
    write_category_table(
        sheet.ws,
        sheet.cur_row,
        s,
        groups,
        brand_columns,
        |ws, row, cells, subtotal| {
            let (money, count, blank) = if subtotal {
                (
                    &s.subtotal_money,
                    &s.subtotal_int_count,
                    &s.subtotal_text_right,
                )
            } else {
                (
                    &s.normal_cells.money,
                    &s.int_count,
                    &s.normal_cells.text_right,
                )
            };
            cells.write_pairs(ws, row, BRAND_PAIR_COLS, money, count, blank)
        },
    )
}

fn build_failed_records_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    [appliance, digital]: &[DetailSection; 2],
) -> Result<Option<String>, ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "审核失败明细", s)?;
    let widths = [14.0, 20.0, 48.0, 24.0, 16.0, 16.0, 24.0, 38.0, 20.0];
    sheet.set_column_widths(&widths)?.write_title_block(
        8,
        "审核失败明细",
        "数据源：已上传家电电脑.xlsx、已上传数码.xlsx、发票明细.xlsx；家电电脑按商品名称升序；发票金额单位：元",
    )?;
    sheet.write_section_header(7, "家电电脑审核失败明细")?;
    write_detail_section(&mut sheet, appliance)?;
    sheet.write_blank_row(8.0)?;
    sheet.write_section_header(8, "数码审核失败明细")?;
    write_detail_section(&mut sheet, digital)?;
    Ok(sheet.take_date_warning())
}

fn build_refund_anomaly_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    refunds: &[(&'static str, DetailSection)],
) -> Result<Option<String>, ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "异常回款明细", s)?;
    let widths = [
        32.0, 20.0, 16.0, 26.0, 26.0, 22.0, 18.0, 14.0, 14.0, 14.0, 14.0, 12.0, 24.0, 14.0, 16.0,
        12.0, 16.0, 36.0, 14.0, 24.0, 18.0, 24.0, 48.0, 18.0,
    ];
    sheet.set_column_widths(&widths)?.write_title_block(
        23,
        "异常回款明细",
        "提取规则：筛选本店核销商编且单元格为粉色填充（颜色 #FFC7CE）；重复交易参考号在前，不重复记录在后并标黄；组内升序；金额单位：元",
    )?;

    for (index, (title, section)) in refunds.iter().enumerate() {
        if index > 0 {
            sheet.write_blank_row(8.0)?;
        }
        sheet.write_section_header(23, title)?;
        write_detail_section(&mut sheet, section)?;
    }
    Ok(sheet.take_date_warning())
}

fn build_invoice_anomaly_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    section: &DetailSection,
) -> Result<Option<String>, ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "异常发票明细", s)?;
    let widths = [20.0, 14.0, 24.0, 18.0, 40.0, 58.0, 16.0, 22.0];
    sheet.set_column_widths(&widths)?.write_title_block(
        7,
        "异常发票明细",
        "提取规则：发票明细黄色填充区域（颜色 #FFEB9C）；按匹配单据号升序排列",
    )?;
    sheet.write_section_header(7, "黄色异常发票明细")?;
    write_detail_section(&mut sheet, section)?;
    Ok(sheet.take_date_warning())
}

/// 报表规则第4.6节：固定品牌组横向展开四项累计金额，单行数据。
fn build_occurrence_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    occurrence: &BrandOccurrence,
) -> Result<(), ReportError> {
    let labels: Vec<_> = occurrence.brand_groups().map(|(label, _)| label).collect();
    let width = labels.len() * OCCURRENCE_METRICS.len();
    let mut sheet = ReportSheetBuilder::new(wb, "国补发生情况", s)?;
    sheet
        .set_column_widths(&vec![16.0; width])?
        .write_title_block(
            width as u16 - 1,
            "国补发生情况",
            "数据源：销售用券情况统计.xlsx；按全量数据累计，含退货正负金额；金额单位：万元",
        )?;
    write_grouped_header(&mut sheet, &[], &labels, &OCCURRENCE_METRICS)?;
    let r = sheet.cur_row;
    sheet.ws.set_row_height(r, 22.0)?;
    for (index, (_, values)) in occurrence.brand_groups().enumerate() {
        let [used, paid, _, unuploaded] = values;
        let used = to_wan(used);
        let paid = to_wan(paid);
        for (offset, value) in [used, paid, used - paid, to_wan(unuploaded)]
            .into_iter()
            .enumerate()
        {
            let col = (index * OCCURRENCE_METRICS.len() + offset) as u16;
            sheet
                .ws
                .write_with_format(r, col, value, &s.normal_cells.money)?;
        }
    }
    Ok(())
}

const CLOSING_CELLS: usize = 11;
const CLOSING_PAIR_COLS: [u16; CLOSING_CELLS] = [2, 4, 6, 8, 11, 13, 15, 17, 19, 24, 26];
const CLOSING_WIDTH: u16 = 28;

fn write_closing_header(sheet: &mut ReportSheetBuilder<'_>) -> Result<(), ReportError> {
    let top = sheet.cur_row;
    let ws = &mut *sheet.ws;
    let fmt = &sheet.styles.col_header_center;
    for offset in 0..3 {
        ws.set_row_height(top + offset, 30.0)?;
    }
    ws.merge_range(top, 0, top + 2, 0, "财务大类", fmt)?;
    ws.merge_range(top, 1, top + 2, 1, "品牌", fmt)?;
    ws.merge_range(top, 2, top, 7, "国补发生额", fmt)?;
    for (col, label) in [(2, "1-11月累计"), (4, "本月新增"), (6, "全年合计")] {
        ws.merge_range(top + 1, col, top + 1, col + 1, label, fmt)?;
    }
    ws.merge_range(top, 8, top + 1, 9, "国补回款", fmt)?;
    ws.merge_range(top, 10, top + 2, 10, "国补回款率（含审核通过未回款）", fmt)?;
    ws.merge_range(top, 11, top, 23, "国补未回款额", fmt)?;
    for (col, label) in [
        (11, "审核通过未回款"),
        (13, "待审核"),
        (15, "审核失败"),
        (17, "未上传"),
        (19, "小计"),
    ] {
        ws.merge_range(top + 1, col, top + 1, col + 1, label, fmt)?;
    }
    ws.merge_range(top + 1, 21, top + 1, 23, "未上传分类（台数）", fmt)?;
    ws.merge_range(top, 24, top, 27, "本月上传情况", fmt)?;
    ws.merge_range(top + 1, 24, top + 1, 25, "昨日上传", fmt)?;
    ws.merge_range(top + 1, 26, top + 1, 27, "累计上传", fmt)?;
    for col in CLOSING_PAIR_COLS {
        ws.write_string_with_format(top + 2, col, "金额（万元）", fmt)?;
        ws.write_string_with_format(top + 2, col + 1, "台数", fmt)?;
    }
    for (col, label) in [(21, "无货"), (22, "有货待送"), (23, "其他")] {
        ws.write_string_with_format(top + 2, col, label, fmt)?;
    }
    sheet.cur_row += 3;
    Ok(())
}

/// 收尾表一行的显示值。发生额和状态金额已换成万元；小计是四个未回款状态的已舍入金额之和。最后两格是昨日上传和本月累计上传。
fn show_closing(metrics: super::summary_data::ClosingMetrics) -> PairCells<CLOSING_CELLS> {
    let mut shown = PairCells::zero();
    for (index, (amount, count)) in metrics.pairs().into_iter().enumerate().take(8) {
        shown.set(index, amount, count);
    }
    for index in 4..8 {
        shown.amounts[8] += shown.amounts[index];
        shown.counts[8] += shown.counts[index];
    }
    shown.blank[8] = shown.amounts[8].is_zero() && shown.counts[8] == 0;
    for (offset, (amount, count)) in metrics.uploads().into_iter().enumerate() {
        shown.set(9 + offset, amount, count);
    }
    shown
}

fn closing_rate(row: PairCells<CLOSING_CELLS>) -> f64 {
    super::summary_data::div_pct(row.amounts[3] + row.amounts[4], row.amounts[2])
}

/// 报表规则第4.7节：按财务大类、品牌列出国补发生、回款、未回款和本月上传情况。未上传分类留空。
fn build_closing_sheet(
    wb: &mut Workbook,
    s: &StylePool,
    summary: &ClosingSummary,
) -> Result<(), ReportError> {
    let mut sheet = ReportSheetBuilder::new(wb, "国补收尾工作表", s)?;
    let mut widths = vec![16.0; CLOSING_WIDTH as usize];
    widths[0] = 16.0;
    widths[1] = 18.0;
    widths[10] = 24.0;
    sheet.set_column_widths(&widths)?.write_title_block(
        CLOSING_WIDTH - 1,
        "国补收尾工作表",
        "数据源：销售用券情况统计.xlsx、两份已上传明细、发票明细；发生额为单据日期所在月的全部明细，含退货正负相抵；昨日上传、累计上传与品类品牌汇总的昨日上传、本月单月累计上传相同；金额单位：万元；未上传分类留空",
    )?;
    write_closing_header(&mut sheet)?;

    let groups = summary.categories().iter().map(|group| {
        let brands = group
            .brands()
            .iter()
            .map(|brand| (brand.brand(), brand.metrics()))
            .collect();
        (group.category(), show_closing(group.totals()), brands)
    });
    write_category_table(
        sheet.ws,
        sheet.cur_row,
        s,
        groups,
        show_closing,
        |ws, row, shown, subtotal| {
            let (money, count, blank, percent) = if subtotal {
                (
                    &s.subtotal_money,
                    &s.subtotal_int_count,
                    &s.subtotal_text_right,
                    &s.subtotal_percent,
                )
            } else {
                (
                    &s.normal_cells.money,
                    &s.int_count,
                    &s.normal_cells.text_right,
                    &s.normal_cells.percent,
                )
            };
            shown.write_pairs(ws, row, CLOSING_PAIR_COLS, money, count, blank)?;
            ws.write_number_with_format(row, 10, closing_rate(shown), percent)?;
            for col in 21..24 {
                ws.write_blank(row, col, blank)?;
            }
            Ok(())
        },
    )
}

#[cfg(test)]
mod status_tests {
    use super::*;
    use crate::reporting::data::SheetData;
    use crate::reporting::reader::{cell_to_string, read_sheet_rows};
    use crate::reporting::unique_index::UniqueIndex;
    use calamine::Data;
    use std::collections::HashSet;

    fn zip_entry(path: &Path, name: &str) -> String {
        use std::io::Read;
        let mut zip = zip::ZipArchive::new(std::fs::File::open(path).unwrap()).unwrap();
        let mut xml = String::new();
        zip.by_name(name).unwrap().read_to_string(&mut xml).unwrap();
        xml
    }

    fn xml_usize(tag: &str, attr: &str) -> usize {
        tag.split(&format!("{attr}=\""))
            .nth(1)
            .unwrap()
            .split('"')
            .next()
            .unwrap()
            .parse()
            .unwrap()
    }

    #[test]
    fn standalone_summary_generates_only_excel() {
        use crate::jobs::{refund::OUTPUT_FIELDS, uploaded};
        use calamine::{Reader, open_workbook_auto};
        let root = crate::test_support::unique_temp_path("summary-excel-only");
        let input = root.join("input");
        let output = root.join("output");
        std::fs::create_dir_all(&input).unwrap();
        std::fs::create_dir(&output).unwrap();
        let mut fixtures = vec![
            (
                "销售用券情况统计.xlsx",
                vec!["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"],
            ),
            (
                "发票明细.xlsx",
                vec![
                    "开票时间",
                    "开票类型",
                    "数电发票号码",
                    "购方名称",
                    "主要商品名称",
                    "大类",
                    "品牌",
                    "备注信息",
                    "开票状态",
                    "匹配单据号",
                ],
            ),
            ("回款明细家电电脑.xlsx", OUTPUT_FIELDS.to_vec()),
            ("回款明细数码.xlsx", OUTPUT_FIELDS.to_vec()),
        ];
        for (name, tail) in [
            ("已上传家电电脑.xlsx", &uploaded::APPLIANCE_TAIL),
            ("已上传数码.xlsx", &uploaded::DIGITAL_TAIL),
        ] {
            fixtures.push((
                name,
                uploaded::FRONT_HEADERS
                    .iter()
                    .copied()
                    .chain(tail.iter().map(|field| field.synonyms[0]))
                    .chain(["补贴金额"])
                    .collect(),
            ));
        }
        for (name, headers) in fixtures {
            let mut book = Workbook::new();
            let sheet = book.add_worksheet();
            for (col, header) in headers.iter().enumerate() {
                sheet.write_string(0, col as u16, *header).unwrap();
            }
            if name.starts_with("已上传") {
                let merchant = headers.iter().position(|field| *field == "商户号").unwrap();
                let status = headers.iter().position(|field| *field == "状态").unwrap();
                sheet
                    .write_string(1, merchant as u16, "89813015722APT1")
                    .unwrap();
                sheet.write_string(1, status as u16, "审核终止").unwrap();
            }
            if name == "销售用券情况统计.xlsx" {
                for (index, (category, brand)) in [
                    ("冰箱", "海尔"),
                    ("冰箱", "海信"),
                    ("冰箱", "博世"),
                    ("彩电", "海信"),
                    ("彩电", "华为（终端）"),
                    ("彩电", "创维"),
                ]
                .into_iter()
                .enumerate()
                {
                    let row = index as u32 + 1;
                    sheet.write_string(row, 0, category).unwrap();
                    sheet.write_string(row, 1, brand).unwrap();
                    sheet.write_number(row, 2, 0.0).unwrap();
                    sheet.write_number(row, 3, 0.0).unwrap();
                    sheet.write_string(row, 4, "未上传").unwrap();
                }
            }
            book.save(input.join(name)).unwrap();
        }
        let path = output.join("summary.xlsx");
        generate_summary_workbook(&input, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        assert_eq!(
            book.sheet_names(),
            [
                "汇总",
                "品类品牌汇总",
                "审核失败明细",
                "异常回款明细",
                "异常发票明细",
                "国补发生情况",
                "国补收尾工作表"
            ]
        );
        let summary = book.worksheet_range("汇总").unwrap();
        assert_eq!(summary.get_value((18, 6)), Some(&Data::Float(0.0)));
        assert_eq!(summary.get_value((12, 2)), Some(&Data::Float(0.0)));
        assert_eq!(summary.get_value((12, 4)), Some(&Data::Float(0.0)));
        let failed = book.worksheet_range("审核失败明细").unwrap();
        assert!(
            !failed
                .rows()
                .flatten()
                .any(|cell| cell_to_string(cell) == "审核终止")
        );
        let brands = book.worksheet_range("品类品牌汇总").unwrap();
        assert_eq!(brands.width(), 12);
        assert_eq!(
            brands.get_value((3, 2)),
            Some(&Data::String("国补发生额".into()))
        );
        assert_eq!(
            brands.get_value((3, 4)),
            Some(&Data::String("未上传".into()))
        );
        assert_eq!(
            brands.get_value((3, 6)),
            Some(&Data::String("本月上传情况".into()))
        );
        assert_eq!(
            brands.get_value((4, 6)),
            Some(&Data::String("昨日上传".into()))
        );
        assert_eq!(
            brands.get_value((4, 8)),
            Some(&Data::String("今日上传".into()))
        );
        assert_eq!(
            brands.get_value((4, 10)),
            Some(&Data::String("本月单月累计上传".into()))
        );
        for col in [2, 4, 6, 8, 10] {
            assert_eq!(
                brands.get_value((5, col)),
                Some(&Data::String("金额（万元）".into()))
            );
            assert_eq!(
                brands.get_value((5, col + 1)),
                Some(&Data::String("数量".into()))
            );
        }
        let names: Vec<_> = brands
            .rows()
            .skip(6)
            .map(|row| cell_to_string(&row[1]))
            .collect();
        assert_eq!(
            names,
            [
                "博世",
                "海信",
                "海尔",
                "总计",
                "创维",
                "华为（终端）",
                "海信",
                "总计",
                ""
            ]
        );
        assert_eq!(
            brands.get_value((14, 0)),
            Some(&Data::String("总计".into()))
        );
        for row in 6..15 {
            for col in 2..12 {
                assert_eq!(brands.get_value((row, col)), Some(&Data::Empty));
            }
        }
        {
            let xml = zip_entry(&path, "xl/worksheets/sheet2.xml");
            for merge in [
                "A1:L1", "A2:L2", "C4:D5", "E4:F5", "G4:L4", "G5:H5", "I5:J5", "K5:L5", "A7:A10",
                "A11:A14", "A15:B15",
            ] {
                assert!(
                    xml.contains(&format!("<mergeCell ref=\"{merge}\"/>")),
                    "{merge}"
                );
            }
        }

        // Verify presentation through the same standalone workbook interface.
        let mut source = Workbook::new();
        let sheet = source.add_worksheet();
        for (col, header) in ["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]
            .iter()
            .enumerate()
        {
            sheet.write_string(0, col as u16, *header).unwrap();
        }
        for (index, (category, brand, amount, quantity, status)) in [
            ("Z", "Negative", -50000.0, -1.0, "未上传"),
            ("A", "Uploaded", 10000.0, 1.0, "已回款"),
            ("A", "Uploaded", 20000.0, 2.0, "审核通过未回款"),
            ("A", "Uploaded", 30000.0, 3.0, "待审核"),
            ("A", "Uploaded", 40000.0, 4.0, "审核失败"),
            ("A", "ZeroQty", 40000.0, 0.0, "未上传"),
            ("A", "ZeroAmount", 0.0, 2.0, "未上传"),
            ("A", "NoneState", 10000.0, 1.0, "其他"),
            ("A", "Zero", 0.0, 0.0, "未上传"),
            ("A", "Return", 10000.0, 1.0, "退货-原单"),
            ("", "", 0.0, 0.0, ""),
        ]
        .into_iter()
        .enumerate()
        {
            let row = index as u32 + 1;
            sheet.write_string(row, 0, category).unwrap();
            sheet.write_string(row, 1, brand).unwrap();
            sheet.write_number(row, 2, amount).unwrap();
            sheet.write_number(row, 3, quantity).unwrap();
            sheet.write_string(row, 4, status).unwrap();
        }
        source.save(input.join("销售用券情况统计.xlsx")).unwrap();
        generate_summary_workbook(&input, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        let brands = book.worksheet_range("品类品牌汇总").unwrap();
        let names: Vec<_> = brands
            .rows()
            .skip(6)
            .map(|row| cell_to_string(&row[1]))
            .collect();
        assert_eq!(
            names,
            [
                "",
                "NoneState",
                "Uploaded",
                "Zero",
                "ZeroAmount",
                "ZeroQty",
                "总计",
                "Negative",
                "总计",
                ""
            ]
        );
        assert_eq!(
            brands.get_value((15, 0)),
            Some(&Data::String("总计".into()))
        );
        assert_eq!(brands.get_value((15, 2)), Some(&Data::Float(9.0)));
        assert_eq!(brands.get_value((15, 3)), Some(&Data::Float(11.0)));
        assert_eq!(brands.get_value((15, 4)), Some(&Data::Float(-1.0)));
        assert_eq!(brands.get_value((15, 5)), Some(&Data::Float(1.0)));
        for col in 6..12 {
            assert_eq!(brands.get_value((15, col)), Some(&Data::Empty));
        }
        // A 大类总计：国补发生额 14 万 / 12，未上传 4 万 / 2。
        assert_eq!(
            brands.get_value((12, 1)),
            Some(&Data::String("总计".into()))
        );
        assert_eq!(brands.get_value((12, 2)), Some(&Data::Float(14.0)));
        assert_eq!(brands.get_value((12, 3)), Some(&Data::Float(12.0)));
        assert_eq!(brands.get_value((12, 4)), Some(&Data::Float(4.0)));
        assert_eq!(brands.get_value((12, 5)), Some(&Data::Float(2.0)));
        assert_eq!(brands.get_value((7, 0)), Some(&Data::String("A".into())));
        assert_eq!(brands.get_value((13, 0)), Some(&Data::String("Z".into())));
        // 空大类、NoneState、Zero：数值留空。空大类不加总计。
        for row in [6, 7, 9] {
            for col in 2..12 {
                assert_eq!(
                    brands.get_value((row, col)),
                    Some(&Data::Empty),
                    "row {row} col {col}"
                );
            }
        }
        // Uploaded：国补发生额=10万/10，未上传及本月上传情况留空。
        assert_eq!(brands.get_value((8, 2)), Some(&Data::Float(10.0)));
        assert_eq!(brands.get_value((8, 3)), Some(&Data::Float(10.0)));
        for col in 4..12 {
            assert_eq!(brands.get_value((8, col)), Some(&Data::Empty));
        }
        // ZeroAmount、ZeroQty、Negative：国补发生额与未上传一致（万元），本月上传情况留空。
        for (row, amount, quantity) in [(10, 0.0, 2.0), (11, 4.0, 0.0), (13, -5.0, -1.0)] {
            assert_eq!(brands.get_value((row, 2)), Some(&Data::Float(amount)));
            assert_eq!(brands.get_value((row, 3)), Some(&Data::Float(quantity)));
            assert_eq!(brands.get_value((row, 4)), Some(&Data::Float(amount)));
            assert_eq!(brands.get_value((row, 5)), Some(&Data::Float(quantity)));
            for col in 6..12 {
                assert_eq!(brands.get_value((row, col)), Some(&Data::Empty));
            }
        }
        {
            let xml = zip_entry(&path, "xl/worksheets/sheet2.xml");
            assert!(!xml.contains("<mergeCell ref=\"A7:A8\"/>"));
            assert!(xml.contains("<mergeCell ref=\"A8:A13\"/>"));
            assert!(xml.contains("<mergeCell ref=\"A14:A15\"/>"));
            assert!(xml.contains("<mergeCell ref=\"A16:B16\"/>"));
        }

        // 报表规则第4.6节：国补发生情况读取生成的 XLSX 验证结构与金额落位；
        // 归组、品类限制与退货口径由 summary_data 的单元测试覆盖。
        let mut source = Workbook::new();
        let sheet = source.add_worksheet();
        for (col, header) in ["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]
            .iter()
            .enumerate()
        {
            sheet.write_string(0, col as u16, *header).unwrap();
        }
        for (index, (category, brand, amount, status)) in [
            ("冰箱", "海尔", 100.5, "已回款"),
            ("厨卫", "AO史密斯", -40.0, "未上传"),
        ]
        .into_iter()
        .enumerate()
        {
            let row = index as u32 + 1;
            sheet.write_string(row, 0, category).unwrap();
            sheet.write_string(row, 1, brand).unwrap();
            sheet.write_number(row, 2, amount).unwrap();
            sheet.write_number(row, 3, 1.0).unwrap();
            sheet.write_string(row, 4, status).unwrap();
        }
        source.save(input.join("销售用券情况统计.xlsx")).unwrap();
        generate_summary_workbook(&input, &path).unwrap();
        let mut book = open_workbook_auto(&path).unwrap();
        assert_eq!(book.sheet_names()[5], "国补发生情况");
        let occurrence = book.worksheet_range("国补发生情况").unwrap();
        assert_eq!(occurrence.end(), Some((5, 51)));
        let groups: Vec<_> = (0..13)
            .map(|i| cell_to_string(occurrence.get_value((3, i * 4)).unwrap()))
            .collect();
        assert_eq!(
            groups,
            [
                "海尔系",
                "美的系",
                "海信系",
                "TCL系",
                "博世系",
                "西门子系",
                "老板",
                "方太",
                "史密斯",
                "格力空调",
                "创维电视",
                "华为（数码+新业务）",
                "小米（新业务）"
            ]
        );
        for col in 0..52 {
            let metric = ["使用金额", "已回款", "未回款", "其中：未上传"][col as usize % 4];
            assert_eq!(
                cell_to_string(occurrence.get_value((4, col)).unwrap()),
                metric
            );
        }
        // 海尔系在 A–D（100.5 元写入为 0.01 万元），无数据的美的系为 0，史密斯（第9组，-40 元写入为 0.00 万元）。
        assert_eq!(
            occurrence.get_value((1, 0)),
            Some(&Data::String(
                "数据源：销售用券情况统计.xlsx；按全量数据累计，含退货正负金额；金额单位：万元"
                    .into()
            ))
        );
        for (col, value) in [
            (0, 0.01),
            (1, 0.01),
            (2, 0.0),
            (3, 0.0),
            (7, 0.0),
            (32, 0.0),
            (33, 0.0),
            (34, 0.0),
            (35, 0.0),
        ] {
            assert_eq!(
                occurrence.get_value((5, col)),
                Some(&Data::Float(value)),
                "col {col}"
            );
        }
        let xml = zip_entry(&path, "xl/worksheets/sheet6.xml");
        for merge in ["A1:AZ1", "A2:AZ2", "A4:D4", "AW4:AZ4"] {
            assert!(
                xml.contains(&format!("<mergeCell ref=\"{merge}\"/>")),
                "{merge}"
            );
        }
        assert!(xml.contains("<cols><col min=\"1\" max=\"52\" width=\"16.7109375\""));
        // 第3行留白。
        assert!((0..52).all(|col| occurrence.get_value((2, col)) == Some(&Data::Empty)));
        // 行高 30/22/8/30/30/22；写出时按像素取整，22→21.75、8→8.25。
        for (row, height) in [
            (1, "30"),
            (2, "21.75"),
            (3, "8.25"),
            (4, "30"),
            (5, "30"),
            (6, "21.75"),
        ] {
            assert!(
                xml.contains(&format!("<row r=\"{row}\" spans=\"1:52\" ht=\"{height}\"")),
                "row {row}"
            );
        }
        let styles = zip_entry(&path, "xl/styles.xml");
        // 金额行全部使用两位小数、负数红字的金额格式。
        let money_id = styles
            .split("<numFmt ")
            .find(|f| f.contains("formatCode=\"#,##0.00;[Red]-#,##0.00\""))
            .and_then(|f| f.split('"').nth(1))
            .unwrap();
        let xfs: Vec<_> = styles
            .split("<cellXfs")
            .nth(1)
            .unwrap()
            .split("<xf ")
            .skip(1)
            .collect();
        let row6 = xml
            .split("<row r=\"6\"")
            .nth(1)
            .unwrap()
            .split("</row>")
            .next()
            .unwrap();
        assert_eq!(row6.matches("<c ").count(), 52);
        for cell in row6.split("<c ").skip(1) {
            let style = xml_usize(cell, "s");
            assert!(xfs[style].contains(&format!("numFmtId=\"{money_id}\"")));
        }

        assert!(!path.with_extension("md").exists());
        assert_eq!(std::fs::read_dir(&output).unwrap().count(), 1);
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn terminated_uploads_are_excluded_from_metrics_and_failure_records() {
        let root = std::env::temp_dir().join(format!("subsidy-status-{}", std::process::id()));
        std::fs::create_dir_all(&root).unwrap();
        let source = root.join("uploads.xlsx");
        let output = root.join("failures.xlsx");
        let headers = [
            "备注",
            "补贴金额",
            "状态",
            "检索参考号",
            "发票号码",
            "交易日期",
            "描述",
            "发票金额",
            "购买方名称",
            "S/N码",
            "IMEI1",
            "IMEI2",
            "实时清分UUID",
            "更新时间",
        ];
        let mut wb = Workbook::new();
        let ws = wb.add_worksheet();
        for (col, header) in headers.iter().enumerate() {
            ws.write_string(0, col as u16, *header).unwrap();
        }
        for (index, (status, amount)) in [
            (" 审核终止 ", "20.55"),
            ("审核失败", "10"),
            ("已回款", "5"),
            ("", "0"),
        ]
        .iter()
        .enumerate()
        {
            let row = index as u32 + 1;
            ws.write_string(row, 0, "审核终止").unwrap();
            ws.write_string(row, 1, *amount).unwrap();
            ws.write_string(row, 2, *status).unwrap();
            ws.write_string(row, 3, format!("ref-{index}")).unwrap();
            ws.write_string(row, 5, "2026年03月30日").unwrap();
        }
        wb.save(&source).unwrap();
        let original = std::fs::read(&source).unwrap();
        let uploads = SheetData::load(&source).unwrap();
        assert_eq!(cell_to_string(&uploads[1][2]), "审核终止");
        assert_eq!(cell_to_string(&uploads[1][0]), "审核终止");
        assert_eq!(cell_to_string(&uploads[3][2]), "已回款");
        assert_eq!(cell_to_string(&uploads[4][2]), "");
        let sales = vec![
            vec![
                Data::String("财务大类".into()),
                Data::String("补贴额".into()),
                Data::String("数量".into()),
            ],
            vec![Data::String("家电".into()), Data::Int(100), Data::Int(5)],
        ];
        let metrics =
            SummaryMetrics::calculate(&SheetData::new(sales), &uploads, &uploads).unwrap();
        let (_, [.., (_, fail), (_, unup)]) = metrics.rows();
        let [app, dig, _] = fail.by_class();
        assert_eq!(app, (Decimal::new(1000, 2), 1));
        assert_eq!(dig, (Decimal::new(1000, 2), 1));
        assert_eq!(unup.by_class()[0], (Decimal::new(8500, 2), 3));
        let mut failures = Workbook::new();
        let empty_names = UniqueIndex::default();
        let sections = [
            DetailSection::failed_appliance(&uploads, &empty_names).unwrap(),
            DetailSection::failed_digital(&uploads).unwrap(),
        ];
        build_failed_records_sheet(&mut failures, &StylePool::default(), &sections).unwrap();
        failures.save(&output).unwrap();
        let rows = read_sheet_rows(&output).unwrap();
        let refs: Vec<_> = rows
            .iter()
            .filter(|row| {
                row.get(1)
                    .is_some_and(|cell| cell_to_string(cell).starts_with("ref-"))
            })
            .map(|row| cell_to_string(&row[1]))
            .collect();
        assert_eq!(refs, ["ref-1", "ref-1"]);
        assert_eq!(std::fs::read(&source).unwrap(), original);
        assert_eq!(
            cell_to_string(&read_sheet_rows(&source).unwrap()[1][2]),
            "审核终止"
        );
        std::fs::remove_dir_all(root).unwrap();
    }

    #[test]
    fn refund_anomaly_sheet_statically_highlights_exact_unique_references() {
        use crate::jobs::refund::OUTPUT_FIELDS;
        let header: Vec<Data> = OUTPUT_FIELDS
            .iter()
            .map(|h| Data::String((*h).into()))
            .collect();
        let ref_col = OUTPUT_FIELDS
            .iter()
            .position(|h| *h == "交易参考号")
            .unwrap();
        let mch_col = OUTPUT_FIELDS.iter().position(|h| *h == "核销商编").unwrap();
        let make_row = |reference: &str| {
            let mut row = vec![Data::String(String::new()); 24];
            row[mch_col] = Data::String("S1".into());
            row[ref_col] = Data::String(reference.into());
            row
        };
        // "0012" 与 "12" 精确文本不同，均为唯一参考号；"DUP" 出现两次不标黄；空参考号不标黄。
        let refund = SheetData::new(vec![
            header.clone(),
            make_row("DUP"),
            make_row("0012"),
            make_row("12"),
            make_row("DUP"),
            make_row(""),
        ]);
        let empty_refund = SheetData::new(vec![header]);
        let empty_sheet = |cols: &[&str]| {
            SheetData::new(vec![
                cols.iter().map(|c| Data::String((*c).into())).collect(),
            ])
        };
        let inputs = CommonInputs {
            sales: empty_sheet(&["财务大类"]),
            app_upload: empty_sheet(&["状态", "发票号码", "实时清分UUID", "更新时间"]),
            dig_upload: empty_sheet(&[
                "状态",
                "IMEI1",
                "IMEI2",
                "发票号码",
                "实时清分UUID",
                "更新时间",
            ]),
            invoices: empty_sheet(&[
                "开票时间",
                "开票类型",
                "数电发票号码",
                "购方名称",
                "主要商品名称",
                "备注信息",
                "开票状态",
                "匹配单据号",
            ]),
            app_refund: refund,
            dig_refund: empty_refund,
            smart_home_refund: None,
            app_store_code: "S1".into(),
            dig_store_code: "S1".into(),
        };
        let colors = AnomalyColors::from_rows([2, 3, 4, 5, 6], [], [], [], []);
        let datasets = AnomalyDatasets::extract(&inputs, &colors).unwrap();
        let path = crate::test_support::unique_temp_path("refund-highlight").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_refund_anomaly_sheet(&mut wb, &StylePool::default(), datasets.refunds()).unwrap();
        wb.save(&path).unwrap();

        let xml = zip_entry(&path, "xl/worksheets/sheet1.xml");
        assert!(
            !xml.contains("<conditionalFormatting"),
            "should use static fills instead of COUNTIF conditional formatting"
        );
        let styles_xml = zip_entry(&path, "xl/styles.xml");
        let yellow_fill = styles_xml
            .split("<fill>")
            .skip(1)
            .position(|part| part.contains("rgb=\"FFFFF2CC\""))
            .expect("missing #FFF2CC fill");
        let xf_marker = format!("fillId=\"{yellow_fill}\"");
        let yellow_xfs: HashSet<usize> = styles_xml
            .split("<cellXfs")
            .nth(1)
            .unwrap()
            .split("<xf ")
            .skip(1)
            .enumerate()
            .filter(|(_, tag)| tag.split('>').next().unwrap_or("").contains(&xf_marker))
            .map(|(idx, _)| idx)
            .collect();
        let highlighted: HashSet<u32> = xml
            .split("<row r=\"")
            .skip(1)
            .filter_map(|row_xml| {
                let row_no: u32 = row_xml.split('"').next()?.parse().ok()?;
                let body = row_xml.split("</row>").next()?;
                let has_yellow = body.split("<c ").skip(1).any(|cell| {
                    cell.split(" s=\"")
                        .nth(1)
                        .and_then(|rest| rest.split('"').next())
                        .and_then(|s| s.parse::<usize>().ok())
                        .is_some_and(|xf| yellow_xfs.contains(&xf))
                });
                has_yellow.then_some(row_no)
            })
            .collect();
        std::fs::remove_file(&path).unwrap();
        // Row 6-7: DUP, DUP (不标黄); Row 8-9: "0012", "12" (均标黄); Row 10: "" (不标黄).
        assert_eq!(highlighted, HashSet::from([8, 9]));
    }

    #[test]
    fn wan_grand_total_is_the_sum_of_rounded_rows() {
        let sales = SheetData::new(vec![
            vec![
                Data::String("财务大类".into()),
                Data::String("品牌".into()),
                Data::String("补贴额".into()),
                Data::String("数量".into()),
                Data::String("备注".into()),
            ],
            vec![
                Data::String("冰箱".into()),
                Data::String("海尔".into()),
                Data::Float(140.0),
                Data::Float(1.0),
                Data::String("未上传".into()),
            ],
            vec![
                Data::String("冰箱".into()),
                Data::String("美的".into()),
                Data::Float(140.0),
                Data::Float(1.0),
                Data::String("未上传".into()),
            ],
        ]);
        let summary = CategoryBrandSummary::from_sales(&sales).unwrap();
        let path =
            crate::test_support::unique_temp_path("wan-rounded-total").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_category_brand_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "品类品牌汇总").unwrap();
        std::fs::remove_file(&path).unwrap();
        // 140 元 = 0.014 万元，显示 0.01。两行之和是 0.02，不是精确合计 0.028 显示成的 0.03。
        for row in [6, 7] {
            assert_eq!(sheet.get_value((row, 2)), Some(&Data::Float(0.01)));
            assert_eq!(sheet.get_value((row, 4)), Some(&Data::Float(0.01)));
        }
        assert_eq!(sheet.get_value((8, 1)), Some(&Data::String("总计".into())));
        assert_eq!(sheet.get_value((8, 2)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((8, 4)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((9, 0)), Some(&Data::String("总计".into())));
        assert_eq!(sheet.get_value((9, 2)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((9, 4)), Some(&Data::Float(0.02)));
    }

    #[test]
    fn summary_difference_rows_use_already_rounded_amounts() {
        let sales = SheetData::new(vec![
            vec![
                Data::String("财务大类".into()),
                Data::String("补贴额".into()),
                Data::String("数量".into()),
            ],
            vec![
                Data::String("冰箱".into()),
                Data::Float(149.0),
                Data::Float(1.0),
            ],
        ]);
        let upload_header = [
            "状态",
            "补贴金额",
            "检索参考号",
            "发票号码",
            "实时清分UUID",
            "更新时间",
        ]
        .map(|name| Data::String(name.into()))
        .to_vec();
        let upload_row = |status: &str, amount: f64, uuid: &str| {
            vec![
                Data::String(status.into()),
                Data::Float(amount),
                Data::String(String::new()),
                Data::String(String::new()),
                Data::String(uuid.into()),
                Data::String(String::new()),
            ]
        };
        let app = SheetData::new(vec![
            upload_header.clone(),
            upload_row("已回款", 50.0, "u1"),
            upload_row("审核通过未回款", 60.0, "u2"),
            upload_row("审核失败", 50.0, "u3"),
        ]);
        let dig = SheetData::new(vec![upload_header]);
        let metrics = SummaryMetrics::calculate(&sales, &app, &dig).unwrap();
        let path =
            crate::test_support::unique_temp_path("summary-rounded-diff").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_summary_sheet(&mut wb, &StylePool::default(), &metrics).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "汇总").unwrap();
        std::fs::remove_file(&path).unwrap();
        // 149、50、60 元分别显示 0.01。未回款与未上传是这些显示值的差，不是再对精确元舍入一次。
        let money = |row, col, value| {
            assert_eq!(sheet.get_value((row, col)), Some(&Data::Float(value)));
        };
        money(6, 1, 0.01);
        money(7, 1, 0.01);
        money(8, 1, 0.0);
        money(10, 1, 0.01);
        money(12, 1, 0.01);
        money(13, 1, -0.02);
        money(6, 5, 0.01);
        money(13, 5, -0.02);
        money(20, 5, 0.02);
    }

    #[test]
    fn category_brand_sheet_writes_wan_units() {
        let sales = SheetData::new(vec![
            vec![
                Data::String("财务大类".into()),
                Data::String("品牌".into()),
                Data::String("补贴额".into()),
                Data::String("数量".into()),
                Data::String("备注".into()),
                Data::String("参考号".into()),
                Data::String("数电发票号码".into()),
                Data::String("单据日期".into()),
            ],
            vec![
                Data::String("冰箱".into()),
                Data::String("海尔".into()),
                Data::Float(500.0),
                Data::Float(1.0),
                Data::String("已回款".into()),
                Data::String("R1".into()),
                Data::String("INV1".into()),
            ],
            vec![
                Data::String("冰箱".into()),
                Data::String("海尔".into()),
                Data::Float(300.0),
                Data::Float(1.0),
                Data::String("待审核".into()),
                Data::String("R2".into()),
                Data::String("INV2".into()),
            ],
        ]);
        let app_upload = SheetData::new(vec![
            vec![
                Data::String("实时清分UUID".into()),
                Data::String("检索参考号".into()),
                Data::String("发票号码".into()),
                Data::String("状态".into()),
                Data::String("提交时间".into()),
                Data::String("更新时间".into()),
                Data::String("补贴金额".into()),
            ],
            vec![
                Data::String("U1".into()),
                Data::String("R1".into()),
                Data::String("INV1".into()),
                Data::String("已回款".into()),
                Data::String("2026-12-12 09:00:00".into()),
                Data::String("2026-12-12 10:00:00".into()),
                Data::Float(500.0),
            ],
            vec![
                Data::String("U2".into()),
                Data::String("R2".into()),
                Data::String("INV2".into()),
                Data::String("待审核".into()),
                Data::String("2026-12-01 09:00:00".into()),
                Data::String("2026-12-01 10:00:00".into()),
                Data::Float(300.0),
            ],
        ]);
        let dig_upload = SheetData::new(vec![vec![
            Data::String("实时清分UUID".into()),
            Data::String("检索参考号".into()),
            Data::String("发票号码".into()),
            Data::String("状态".into()),
            Data::String("提交时间".into()),
            Data::String("更新时间".into()),
            Data::String("补贴金额".into()),
        ]]);
        let invoices = SheetData::new(vec![vec![
            Data::String("数电发票号码".into()),
            Data::String("大类".into()),
            Data::String("品牌".into()),
        ]]);
        let uploads = CurrentUploads::from_sheets(&app_upload, &dig_upload).unwrap();
        let today = chrono::NaiveDate::from_ymd_opt(2026, 12, 12).unwrap();
        let (summary, _, _) =
            summaries(&sales, &app_upload, &dig_upload, &uploads, &invoices, today).unwrap();
        let path = crate::test_support::unique_temp_path("cat-brand-units").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_category_brand_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();

        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "品类品牌汇总").unwrap();
        std::fs::remove_file(&path).unwrap();
        // row 6 (海尔)：金额均为万元。800 元 = 0.08 万元；今日 500 元 = 0.05 万元。昨日无记录。
        assert_eq!(sheet.get_value((6, 2)), Some(&Data::Float(0.08)));
        assert_eq!(sheet.get_value((6, 3)), Some(&Data::Float(2.0)));
        assert_eq!(sheet.get_value((6, 4)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 5)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 6)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 7)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 8)), Some(&Data::Float(0.05)));
        assert_eq!(sheet.get_value((6, 9)), Some(&Data::Float(1.0)));
        assert_eq!(sheet.get_value((6, 10)), Some(&Data::Float(0.08)));
        assert_eq!(sheet.get_value((6, 11)), Some(&Data::Float(2.0)));
        // 大类总计与唯一品牌行相同，全表总计再重复这一行。
        assert_eq!(sheet.get_value((7, 1)), Some(&Data::String("总计".into())));
        assert_eq!(sheet.get_value((7, 2)), Some(&Data::Float(0.08)));
        assert_eq!(sheet.get_value((7, 8)), Some(&Data::Float(0.05)));
        assert_eq!(sheet.get_value((7, 10)), Some(&Data::Float(0.08)));
        assert_eq!(sheet.get_value((8, 0)), Some(&Data::String("总计".into())));
        assert_eq!(sheet.get_value((8, 2)), Some(&Data::Float(0.08)));
    }

    #[test]
    fn category_brand_sheet_merges_digital_into_single_row() {
        let sales = SheetData::new(vec![
            vec![
                Data::String("财务大类".into()),
                Data::String("品牌".into()),
                Data::String("补贴额".into()),
                Data::String("数量".into()),
                Data::String("备注".into()),
            ],
            vec![
                Data::String("数码".into()),
                Data::String("OPPO".into()),
                Data::Float(10000.0),
                Data::Float(2.0),
                Data::String("已回款".into()),
            ],
            vec![
                Data::String("数码".into()),
                Data::String("VIVO".into()),
                Data::Float(5000.0),
                Data::Float(1.0),
                Data::String("未上传".into()),
            ],
        ]);
        let summary = CategoryBrandSummary::from_sales(&sales).unwrap();
        let path =
            crate::test_support::unique_temp_path("cat-brand-digital").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_category_brand_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();

        let xml = zip_entry(&path, "xl/worksheets/sheet1.xml");
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "品类品牌汇总").unwrap();
        std::fs::remove_file(&path).unwrap();

        // 数码 1 行（Row 7）加末行总计（Row 8）。数码不展开品牌。
        assert_eq!(sheet.height(), 8);
        assert!(xml.contains("<mergeCell ref=\"A7:B7\"/>"));
        assert!(xml.contains("<mergeCell ref=\"A8:B8\"/>"));
        assert_eq!(sheet.get_value((6, 0)), Some(&Data::String("数码".into())));
        assert_eq!(sheet.get_value((6, 1)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 2)), Some(&Data::Float(1.5)));
        assert_eq!(sheet.get_value((6, 3)), Some(&Data::Float(3.0)));
        assert_eq!(sheet.get_value((6, 4)), Some(&Data::Float(0.5)));
        assert_eq!(sheet.get_value((6, 5)), Some(&Data::Float(1.0)));
        assert_eq!(sheet.get_value((6, 6)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 7)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 8)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 9)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 10)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 11)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((7, 0)), Some(&Data::String("总计".into())));
        assert_eq!(sheet.get_value((7, 2)), Some(&Data::Float(1.5)));
        assert_eq!(sheet.get_value((7, 4)), Some(&Data::Float(0.5)));
    }

    /// 报表规则第4.7节：12 月发生额落在对应列。本夹具没有已上传，上传列留空；未上传分类留空。
    #[test]
    fn closing_sheet_places_december_amount_and_leaves_reserved_columns_blank() {
        let row = |cells: &[&str]| -> Vec<Data> {
            cells
                .iter()
                .map(|cell| Data::String((*cell).into()))
                .collect()
        };
        let sales = SheetData::new(vec![
            row(&["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]),
            row(&["冰箱", "海尔", "100", "1", "已回款", "2026-12-01"]),
            row(&["数码", "华为", "8", "1", "未上传", "2026-11-02"]),
        ]);
        let summary = ClosingSummary::from_sales(&sales).unwrap();
        let path = crate::test_support::unique_temp_path("closing-sheet").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_closing_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "国补收尾工作表").unwrap();
        let xml = zip_entry(&path, "xl/worksheets/sheet1.xml");
        std::fs::remove_file(&path).unwrap();

        assert_eq!(
            cell_to_string(sheet.get_value((3, 2)).unwrap()),
            "国补发生额"
        );
        assert_eq!(
            cell_to_string(sheet.get_value((3, 10)).unwrap()),
            "国补回款率（含审核通过未回款）"
        );
        assert_eq!(cell_to_string(sheet.get_value((4, 4)).unwrap()), "本月新增");
        assert_eq!(
            cell_to_string(sheet.get_value((3, 24)).unwrap()),
            "本月上传情况"
        );
        assert_eq!(
            cell_to_string(sheet.get_value((4, 21)).unwrap()),
            "未上传分类（台数）"
        );
        assert_eq!(cell_to_string(sheet.get_value((5, 21)).unwrap()), "无货");
        assert_eq!(
            cell_to_string(sheet.get_value((5, 22)).unwrap()),
            "有货待送"
        );
        assert_eq!(cell_to_string(sheet.get_value((5, 23)).unwrap()), "其他");
        assert_eq!(
            cell_to_string(sheet.get_value((5, 2)).unwrap()),
            "金额（万元）"
        );
        // 海尔：12 月 100 元显示 0.01 万元 / 1 台，回款率 100%。1–11 月留空。
        assert_eq!(sheet.get_value((6, 2)), Some(&Data::Empty));
        assert_eq!(sheet.get_value((6, 4)), Some(&Data::Float(0.01)));
        assert_eq!(sheet.get_value((6, 5)), Some(&Data::Float(1.0)));
        assert_eq!(sheet.get_value((6, 8)), Some(&Data::Float(0.01)));
        assert_eq!(sheet.get_value((6, 10)), Some(&Data::Float(1.0)));
        for col in 21..28 {
            assert_eq!(sheet.get_value((6, col)), Some(&Data::Empty), "col {col}");
        }
        // 8 元显示 0.00 万元，台数仍写出。全表总计加的是已舍入行：0.01 + 0.00。
        assert_eq!(sheet.get_value((8, 0)), Some(&Data::String("数码".into())));
        assert_eq!(sheet.get_value((8, 2)), Some(&Data::Float(0.0)));
        assert_eq!(sheet.get_value((8, 3)), Some(&Data::Float(1.0)));
        assert_eq!(sheet.get_value((8, 17)), Some(&Data::Float(0.0)));
        assert_eq!(sheet.get_value((9, 6)), Some(&Data::Float(0.01)));
        for merge in [
            "A4:A6", "C4:H4", "I4:J5", "K4:K6", "L4:X4", "Y4:AB4", "A9:B9",
        ] {
            assert!(
                xml.contains(&format!("<mergeCell ref=\"{merge}\"/>")),
                "{merge}"
            );
        }
    }

    /// 报表规则第4.7.1节：昨日与本月累计写入 Y–AB；大类总计加已舍入万元。未上传分类仍留空。
    #[test]
    fn closing_sheet_writes_yesterday_and_month_uploads() {
        let text = |value: &str| Data::String(value.into());
        let sales = SheetData::new(vec![
            vec![
                text("财务大类"),
                text("品牌"),
                text("补贴额"),
                text("数量"),
                text("备注"),
                text("单据日期"),
                text("参考号"),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-03-01"),
                text("A"),
            ],
            vec![
                text("冰箱"),
                text("美的"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-03-01"),
                text("B"),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-03-01"),
                text("C"),
            ],
        ]);
        let header = vec![
            text("实时清分UUID"),
            text("检索参考号"),
            text("发票号码"),
            text("状态"),
            text("提交时间"),
            text("更新时间"),
            text("补贴金额"),
        ];
        let row = |uuid: &str, reference: &str, submit: &str, amount: i64| {
            vec![
                text(uuid),
                text(reference),
                text(""),
                text("已回款"),
                text(submit),
                text(submit),
                Data::Int(amount),
            ]
        };
        let uploads = SheetData::new(vec![
            header,
            row("U1", "A", "2026-12-11 09:00:00", 140),
            row("U2", "B", "2026-12-11 09:00:00", 140),
            row("U3", "C", "2026-12-12 09:00:00", 10000),
        ]);
        let empty = SheetData::new(vec![uploads[0].clone()]);
        let invoices = SheetData::new(vec![vec![text("数电发票号码"), text("大类"), text("品牌")]]);
        let current = CurrentUploads::from_sheets(&uploads, &empty).unwrap();
        let (_, summary, _) = summaries(
            &sales,
            &uploads,
            &empty,
            &current,
            &invoices,
            chrono::NaiveDate::from_ymd_opt(2026, 12, 12).unwrap(),
        )
        .unwrap();
        let path = crate::test_support::unique_temp_path("closing-upload").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_closing_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "国补收尾工作表").unwrap();
        std::fs::remove_file(&path).unwrap();
        assert_eq!(sheet.get_value((6, 24)), Some(&Data::Float(0.01)));
        assert_eq!(sheet.get_value((6, 25)), Some(&Data::Float(1.0)));
        assert_eq!(sheet.get_value((6, 26)), Some(&Data::Float(1.01)));
        assert_eq!(sheet.get_value((6, 27)), Some(&Data::Float(2.0)));
        assert_eq!(sheet.get_value((8, 24)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((8, 26)), Some(&Data::Float(1.02)));
        for col in 21..24 {
            assert_eq!(sheet.get_value((6, col)), Some(&Data::Empty), "col {col}");
        }
    }

    /// 140 元显示 0.01 万元。两行之和是 0.02，不是 280 元一次舍入成的 0.03。
    #[test]
    fn closing_totals_sum_already_rounded_wan() {
        let row = |cells: &[&str]| -> Vec<Data> {
            cells
                .iter()
                .map(|cell| Data::String((*cell).into()))
                .collect()
        };
        let sales = SheetData::new(vec![
            row(&["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]),
            row(&["冰箱", "海尔", "140", "1", "未上传", "2026-03-01"]),
            row(&["冰箱", "美的", "140", "1", "未上传", "2026-03-02"]),
        ]);
        let summary = ClosingSummary::from_sales(&sales).unwrap();
        let path = crate::test_support::unique_temp_path("closing-wan").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_closing_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "国补收尾工作表").unwrap();
        std::fs::remove_file(&path).unwrap();
        for row in [6, 7] {
            assert_eq!(sheet.get_value((row, 2)), Some(&Data::Float(0.01)));
            assert_eq!(sheet.get_value((row, 17)), Some(&Data::Float(0.01)));
            assert_eq!(sheet.get_value((row, 19)), Some(&Data::Float(0.01)));
        }
        assert_eq!(sheet.get_value((8, 2)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((8, 19)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((9, 2)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((9, 6)), Some(&Data::Float(0.02)));
    }

    /// 100 元与 40 元先舍入成 0.01 和 0.00，除以全年 0.02，回款率是 50%，不是 140/150。
    #[test]
    fn closing_rate_divides_already_rounded_wan() {
        let row = |cells: &[&str]| -> Vec<Data> {
            cells
                .iter()
                .map(|cell| Data::String((*cell).into()))
                .collect()
        };
        let sales = SheetData::new(vec![
            row(&["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]),
            row(&["冰箱", "海尔", "100", "1", "已回款", "2026-03-01"]),
            row(&["冰箱", "海尔", "40", "1", "审核通过未回款", "2026-12-02"]),
            row(&["冰箱", "海尔", "10", "1", "待审核", "2026-12-03"]),
        ]);
        let summary = ClosingSummary::from_sales(&sales).unwrap();
        let path = crate::test_support::unique_temp_path("closing-rate").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_closing_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "国补收尾工作表").unwrap();
        std::fs::remove_file(&path).unwrap();
        assert_eq!(sheet.get_value((6, 6)), Some(&Data::Float(0.02)));
        assert_eq!(sheet.get_value((6, 8)), Some(&Data::Float(0.01)));
        assert_eq!(sheet.get_value((6, 11)), Some(&Data::Float(0.0)));
        assert_eq!(sheet.get_value((6, 10)), Some(&Data::Float(0.5)));
    }

    #[test]
    fn pair_cells_blanks_zero_rounded_wan_with_zero_count_consistently() {
        let row = |cells: &[&str]| -> Vec<Data> {
            cells
                .iter()
                .map(|cell| Data::String((*cell).into()))
                .collect()
        };
        // 正负相抵后净额 40 元（万元舍入为 0.00）且净台数 0：品牌行、大类总计、全表总计均留空。
        let sales = SheetData::new(vec![
            row(&["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"]),
            row(&["冰箱", "海尔", "100", "1", "退货-原单", "2026-03-01"]),
            row(&["冰箱", "海尔", "-60", "-1", "退货-退单", "2026-03-02"]),
        ]);
        let summary = ClosingSummary::from_sales(&sales).unwrap();
        let path = crate::test_support::unique_temp_path("pair-cells-blank").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_closing_sheet(&mut wb, &StylePool::default(), &summary).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let sheet = calamine::Reader::worksheet_range(&mut book, "国补收尾工作表").unwrap();
        std::fs::remove_file(&path).unwrap();
        // 行 6（海尔）、行 7（冰箱总计）、行 8（全表总计）的 1-11月(col 2,3) 与 全年(col 6,7) 均为空。
        for r in [6, 7, 8] {
            for c in [2, 3, 6, 7] {
                assert!(
                    sheet
                        .get_value((r, c))
                        .is_none_or(calamine::DataType::is_empty),
                    "row {r} col {c} should be blank, got {:?}",
                    sheet.get_value((r, c))
                );
            }
        }
    }

    #[test]
    fn refund_anomaly_sheet_renders_third_smart_home_section_with_unique_highlight() {
        let sheet = |headers: &[&str], rows: &[&[&str]]| {
            let mut all = vec![headers.iter().map(|v| Data::String((*v).into())).collect()];
            for r in rows {
                all.push(r.iter().map(|v| Data::String((*v).into())).collect());
            }
            SheetData::new(all)
        };
        let empty = |headers: &[&str]| sheet(headers, &[]);
        let refund_headers = &["核销商编", "交易完成时间", "交易参考号"];
        let inputs = CommonInputs {
            sales: empty(&["财务大类", "品牌", "补贴额", "数量", "备注"]),
            app_upload: empty(&["状态", "发票号码", "实时清分UUID", "更新时间"]),
            dig_upload: empty(&["状态", "IMEI1", "IMEI2", "实时清分UUID", "更新时间"]),
            invoices: empty(&[
                "开票时间",
                "开票类型",
                "数电发票号码",
                "购方名称",
                "主要商品名称",
                "备注信息",
                "开票状态",
                "匹配单据号",
            ]),
            app_refund: empty(refund_headers),
            dig_refund: empty(refund_headers),
            smart_home_refund: Some(sheet(
                refund_headers,
                &[
                    &["S1", "", "UNIQ"],
                    &["S2", "", "DUP"],
                    &["S1", "", "DUP"],
                    &["OTHER", "", "SKIP"],
                ],
            )),
            app_store_code: "S1".into(),
            dig_store_code: "S2".into(),
        };
        let colors = AnomalyColors::from_rows([], [], [2, 3, 4, 5], [], []);
        let datasets = AnomalyDatasets::extract(&inputs, &colors).unwrap();
        assert_eq!(datasets.refunds().len(), 3);
        let (_, sh_section) = &datasets.refunds()[2];
        assert_eq!(sh_section.rows().len(), 3);
        // 重复参考号在前（不标黄），唯一参考号在后（标黄）。
        assert_eq!(
            (0..3)
                .map(|i| sh_section.is_highlighted(i))
                .collect::<Vec<_>>(),
            vec![false, false, true]
        );

        let path = crate::test_support::unique_temp_path("refund-anom-sh").with_extension("xlsx");
        let mut wb = Workbook::new();
        build_refund_anomaly_sheet(&mut wb, &StylePool::default(), datasets.refunds()).unwrap();
        wb.save(&path).unwrap();
        let mut book = calamine::open_workbook_auto(&path).unwrap();
        let ws = calamine::Reader::worksheet_range(&mut book, "异常回款明细").unwrap();
        assert!(
            ws.rows()
                .any(|r| r.first() == Some(&Data::String("智能家居异常回款明细".into())))
        );
        assert!(
            ws.rows()
                .any(|r| r.get(2) == Some(&Data::String("UNIQ".into())))
        );
        assert!(
            !ws.rows()
                .any(|r| r.get(2) == Some(&Data::String("SKIP".into())))
        );
        std::fs::remove_file(&path).unwrap();
    }
}
