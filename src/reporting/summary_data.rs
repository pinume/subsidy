use super::data::{CommonInputs, SheetData, UploadSheet};
use super::excel::{is_blank_cell, parse_cell_datetime};
use super::reader::{cell_to_decimal, cell_to_string};
use super::unique_index::UniqueIndex;
use calamine::Data;
use chrono::{Datelike, Days, NaiveDate};
use rust_decimal::Decimal;
use rust_decimal::prelude::ToPrimitive;
use std::collections::{BTreeMap, HashMap, HashSet};

type UploadTotals = HashMap<String, (Decimal, i64)>;

const STD_CATEGORIES: [(&str, &[&str]); 7] = [
    (
        "厨卫",
        &["AO史密斯", "万家乐", "方太", "欧意", "海尔", "美的", "老板"],
    ),
    (
        "洗衣机",
        &["博世", "小鸭", "海尔", "美的", "美菱", "西门子"],
    ),
    ("冰箱", &["博世", "海信", "海尔", "美的", "美菱", "西门子"]),
    ("彩电", &["TCL", "创维", "华为（终端）", "海信", "海尔"]),
    (
        "空调",
        &["TCL", "奥克斯", "格力", "海信", "海尔", "科龙", "美的"],
    ),
    ("小电", &["沁园"]),
    (
        "数码",
        &[
            "IQOO",
            "OPPO",
            "VIVO",
            "一加",
            "作业帮",
            "华为",
            "学而思",
            "小天才",
            "小米",
            "步步高",
            "真我（REALME）",
            "苹果",
            "荣耀",
        ],
    ),
];

pub(crate) fn div_pct(num: Decimal, den: Decimal) -> f64 {
    if den.is_zero() {
        0.0
    } else {
        (num / den).to_f64().unwrap_or(0.0)
    }
}

#[derive(Debug, Clone, Copy, Default)]
pub(crate) struct MetricRow {
    app_amt: Decimal,
    app_cnt: i64,
    dig_amt: Decimal,
    dig_cnt: i64,
}

impl MetricRow {
    pub fn new(app_amt: Decimal, app_cnt: i64, dig_amt: Decimal, dig_cnt: i64) -> Self {
        Self {
            app_amt,
            app_cnt,
            dig_amt,
            dig_cnt,
        }
    }

    fn subtract(self, other: Self) -> Self {
        Self::new(
            self.app_amt - other.app_amt,
            self.app_cnt - other.app_cnt,
            self.dig_amt - other.dig_amt,
            self.dig_cnt - other.dig_cnt,
        )
    }

    fn tot_amt(&self) -> Decimal {
        self.app_amt + self.dig_amt
    }

    /// 按大类归类口径（第3.2节）的（金额，笔数），依次为家电电脑、数码、合计。
    pub fn by_class(&self) -> [(Decimal, i64); 3] {
        [
            (self.app_amt, self.app_cnt),
            (self.dig_amt, self.dig_cnt),
            (self.tot_amt(), self.app_cnt + self.dig_cnt),
        ]
    }
}

/// 汇总表的（总体行，未回款具体情况行），每行为（行名，数值）；两部分之间是提示行。
pub(crate) type SummaryRows<T, const N: usize> = ([(&'static str, T); N], [(&'static str, T); 4]);

#[derive(Debug, Clone)]
pub(crate) struct SummaryMetrics {
    occur: MetricRow,
    paid: MetricRow,
    unpaid: MetricRow,
    pass: MetricRow,
    wait: MetricRow,
    fail: MetricRow,
    unup: MetricRow,
    /// 按实时清分UUID取更新时间最新后去重掉的上传记录数（含同状态重复及已被更新记录取代的旧状态）。
    duplicate_uploads: usize,
}

/// 两份已上传表按 `实时清分UUID` 去重后的结果，由汇总指标与审核失败明细共用。
pub(crate) struct CurrentUploads<'a> {
    app: Vec<&'a Vec<Data>>,
    dig: Vec<&'a Vec<Data>>,
    duplicates: usize,
}

impl<'a> CurrentUploads<'a> {
    pub fn from_sheets(app_up: &'a SheetData, dig_up: &'a SheetData) -> Result<Self, String> {
        let (app, app_dup) = UploadSheet::new(app_up, APPLIANCE_UPLOAD).current()?;
        let (dig, dig_dup) = UploadSheet::new(dig_up, DIGITAL_UPLOAD).current()?;
        Ok(Self {
            app,
            dig,
            duplicates: app_dup + dig_dup,
        })
    }
}

impl SummaryMetrics {
    /// 表一“金额与数量汇总”的行名与数值：（总体，未回款具体情况）。
    pub(crate) fn rows(&self) -> SummaryRows<&MetricRow, 3> {
        (
            [
                ("国补发生额", &self.occur),
                ("国补已回款额", &self.paid),
                ("未回款", &self.unpaid),
            ],
            [
                ("审核通过未回款", &self.pass),
                ("待审核", &self.wait),
                ("审核失败", &self.fail),
                ("未上传", &self.unup),
            ],
        )
    }

    /// 报表规则第4.1.1节：重复记录只计一次并输出告警。
    pub(crate) fn duplicate_warning(&self) -> Option<String> {
        (self.duplicate_uploads > 0).then(|| {
            format!(
                "已上传明细：{} 条同一实时清分UUID的重复记录未计入，汇总金额和笔数按更新时间最新的状态统计",
                self.duplicate_uploads
            )
        })
    }

    /// 表二“结构与比率分析”的行名与比率，依次为家电电脑、数码、合计：
    /// （总体，未回款具体情况）。
    pub(crate) fn ratios(&self) -> SummaryRows<[f64; 3], 4> {
        let combined = MetricRow::new(
            self.paid.app_amt + self.pass.app_amt,
            0,
            self.paid.dig_amt + self.pass.dig_amt,
            0,
        );
        let total = self.occur.tot_amt();
        let ratio = |row: &MetricRow, denominator: &MetricRow| {
            [
                div_pct(row.app_amt, denominator.app_amt),
                div_pct(row.dig_amt, denominator.dig_amt),
                div_pct(row.tot_amt(), denominator.tot_amt()),
            ]
        };
        let overall = [
            // 合计占比也遵循零分母为零的规则。
            (
                "国补发生额及占比",
                [
                    div_pct(self.occur.app_amt, total),
                    div_pct(self.occur.dig_amt, total),
                    div_pct(total, total),
                ],
            ),
            ("国补回款额及回款率", ratio(&self.paid, &self.occur)),
            (
                "回款+审核通过未回款及综合回款率",
                ratio(&combined, &self.occur),
            ),
            ("未回款额", ratio(&self.unpaid, &self.occur)),
        ];
        let unpaid_detail = [
            ("审核通过未回款", ratio(&self.pass, &self.unpaid)),
            ("待审核", ratio(&self.wait, &self.unpaid)),
            ("审核失败", ratio(&self.fail, &self.unpaid)),
            ("未上传", ratio(&self.unup, &self.unpaid)),
        ];
        (overall, unpaid_detail)
    }

    #[cfg(test)]
    pub(crate) fn calculate(
        sales: &SheetData,
        app_up: &SheetData,
        dig_up: &SheetData,
    ) -> Result<Self, String> {
        let uploads = CurrentUploads::from_sheets(app_up, dig_up)?;
        Self::calculate_with_uploads(sales, app_up, dig_up, &uploads)
    }

    pub(crate) fn calculate_with_uploads(
        sales: &SheetData,
        app_up: &SheetData,
        dig_up: &SheetData,
        uploads: &CurrentUploads<'_>,
    ) -> Result<Self, String> {
        let sales_h = &sales.header;
        let cat_idx = sales_h.find(&["财务大类"]).ok_or("销售表缺少财务大类")?;
        let sub_idx = sales_h.find(&["补贴额"]).ok_or("销售表缺少补贴额")?;
        let qty_idx = sales_h.find(&["数量"]).ok_or("销售表缺少数量")?;

        let mut app_gen_amt = Decimal::ZERO;
        let mut app_gen_cnt = Decimal::ZERO;
        let mut dig_gen_amt = Decimal::ZERO;
        let mut dig_gen_cnt = Decimal::ZERO;

        for row in &sales[1..] {
            let cat = cell_to_string(&row[cat_idx]);
            let amt = cell_to_decimal(&row[sub_idx]).unwrap_or(Decimal::ZERO);
            let qty = cell_to_decimal(&row[qty_idx]).unwrap_or(Decimal::ZERO);

            if cat == "数码" {
                dig_gen_amt += amt;
                dig_gen_cnt += qty;
            } else {
                app_gen_amt += amt;
                app_gen_cnt += qty;
            }
        }

        let count_uploaded = |rows: &SheetData,
                              current: &[&Vec<Data>],
                              label: &str|
         -> Result<UploadTotals, String> {
            let fields = UploadSheet::new(rows, label).fields()?;
            let mut totals = UploadTotals::new();
            for row in current {
                let amount = fields.subsidy(row);
                let entry = totals.entry(fields.status(row)).or_default();
                entry.0 += amount;
                entry.1 += 1;
            }
            Ok(totals)
        };

        let app = count_uploaded(app_up, &uploads.app, APPLIANCE_UPLOAD)?;
        let dig = count_uploaded(dig_up, &uploads.dig, DIGITAL_UPLOAD)?;
        let by_status = |status: &str| {
            let (app_amt, app_cnt) = app.get(status).copied().unwrap_or_default();
            let (dig_amt, dig_cnt) = dig.get(status).copied().unwrap_or_default();
            MetricRow::new(app_amt, app_cnt, dig_amt, dig_cnt)
        };
        let occur = MetricRow::new(
            app_gen_amt,
            app_gen_cnt.to_i64().unwrap_or(0),
            dig_gen_amt,
            dig_gen_cnt.to_i64().unwrap_or(0),
        );
        let paid = by_status("已回款");
        let unpaid = occur.subtract(paid);
        let pass = by_status("审核通过未回款");
        let wait = by_status("待审核");
        let fail = by_status("审核失败");
        let unup = unpaid.subtract(pass).subtract(wait).subtract(fail);
        Ok(Self {
            occur,
            paid,
            unpaid,
            pass,
            wait,
            fail,
            unup,
            duplicate_uploads: uploads.duplicates,
        })
    }
}

pub(crate) const SUMMARY_STATUSES: [&str; 6] = [
    "国补发生额",
    "已上传",
    "未上传",
    "昨日上传",
    "今日上传",
    "本月单月累计上传",
];

const UPLOADED_REMARKS: [&str; 4] = ["已回款", "审核通过未回款", "待审核", "审核失败"];

fn summary_status_index(remark: &str) -> Option<usize> {
    if UPLOADED_REMARKS.contains(&remark) {
        Some(0)
    } else if remark == "未上传" {
        Some(1)
    } else {
        None
    }
}

fn align_invoice_brand(brand: &str) -> &str {
    match brand {
        "vivo" => "VIVO",
        "iqoo" => "IQOO",
        other => other,
    }
}

fn project_brand_metrics(
    [uploaded, unuploaded]: [(Decimal, i64); 2],
    [yesterday, today, month]: [(Decimal, i64); 3],
) -> [(Decimal, i64); 6] {
    [
        (uploaded.0 + unuploaded.0, uploaded.1 + unuploaded.1),
        uploaded,
        unuploaded,
        yesterday,
        today,
        month,
    ]
}

#[derive(Default)]
struct BrandTotals {
    sales: [(Decimal, i64); 2],
    uploads: [(Decimal, i64); 3],
}

pub(crate) struct BrandSummary {
    brand: String,
    totals: BrandTotals,
}

impl BrandSummary {
    pub fn brand(&self) -> &str {
        &self.brand
    }

    /// 按 `SUMMARY_STATUSES` 顺序返回（金额，数量）：
    /// 国补发生额（已上传+未上传）、已上传、未上传、昨日上传、今日上传、本月单月累计上传。
    pub fn statuses(&self) -> [(Decimal, i64); 6] {
        project_brand_metrics(self.totals.sales, self.totals.uploads)
    }
}

pub(crate) struct CategorySummary {
    category: String,
    brands: Vec<BrandSummary>,
}

impl CategorySummary {
    pub fn category(&self) -> &str {
        &self.category
    }

    pub fn brands(&self) -> &[BrandSummary] {
        &self.brands
    }

    /// 该财务大类下所有品牌按 `SUMMARY_STATUSES` 顺序汇总的（金额，数量）。
    pub fn totals(&self) -> [(Decimal, i64); 6] {
        let mut sales = [(Decimal::ZERO, 0i64); 2];
        let mut uploads = [(Decimal::ZERO, 0i64); 3];
        for brand in &self.brands {
            for (slot, (amt, cnt)) in sales.iter_mut().zip(brand.totals.sales) {
                slot.0 += amt;
                slot.1 += cnt;
            }
            for (slot, (amt, cnt)) in uploads.iter_mut().zip(brand.totals.uploads) {
                slot.0 += amt;
                slot.1 += cnt;
            }
        }
        project_brand_metrics(sales, uploads)
    }
}

/// 未列入 `STD_CATEGORIES` 的名称排名相同，稳定排序保留 BTreeMap 的文本升序。
fn category_rank(name: &str) -> usize {
    STD_CATEGORIES
        .iter()
        .position(|(category, _)| *category == name)
        .unwrap_or(usize::MAX)
}

fn brand_rank(category: &str, brand: &str) -> usize {
    STD_CATEGORIES
        .iter()
        .find(|(name, _)| *name == category)
        .and_then(|(_, brands)| brands.iter().position(|name| *name == brand))
        .unwrap_or(usize::MAX)
}

fn sort_category_groups<V>(
    categories: BTreeMap<String, BTreeMap<String, V>>,
) -> Vec<(String, Vec<(String, V)>)> {
    let mut groups: Vec<_> = categories
        .into_iter()
        .map(|(category, brands)| {
            let mut brands: Vec<_> = brands.into_iter().collect();
            brands.sort_by_key(|(brand, _)| brand_rank(&category, brand));
            (category, brands)
        })
        .collect();
    groups.sort_by_key(|(category, _)| category_rank(category));
    groups
}

/// 品类品牌汇总：聚合、业务排序与六组指标投影（展示五组）由同一 module 拥有。
/// Excel 格式、单位换算与大类合并由渲染负责。
pub(crate) struct CategoryBrandSummary {
    groups: Vec<CategorySummary>,
}

impl CategoryBrandSummary {
    #[cfg(test)]
    pub fn from_sales(sales: &SheetData) -> Result<Self, String> {
        let mut categories: BTreeMap<String, BTreeMap<String, BrandTotals>> = BTreeMap::new();
        Self::accumulate_sales(sales, &mut categories)?;
        Ok(Self::finalize(categories))
    }

    fn with_uploads(
        sales: &SheetData,
        rows: &[ClassifiedUpload],
        today: NaiveDate,
    ) -> Result<Self, String> {
        let mut categories: BTreeMap<String, BTreeMap<String, BrandTotals>> = BTreeMap::new();
        Self::accumulate_sales(sales, &mut categories)?;
        for item in rows {
            let span = upload_span(item.submit_date, today);
            if !span.yesterday && !span.month {
                continue;
            }
            let slot = categories
                .entry(item.category.clone())
                .or_default()
                .entry(item.brand.clone())
                .or_default();
            // 槽位依次为昨日、今日、本月。
            if span.yesterday {
                slot.uploads[0].0 += item.subsidy;
                slot.uploads[0].1 += 1;
            }
            if span.today {
                slot.uploads[1].0 += item.subsidy;
                slot.uploads[1].1 += 1;
            }
            if span.month {
                slot.uploads[2].0 += item.subsidy;
                slot.uploads[2].1 += 1;
            }
        }
        Ok(Self::finalize(categories))
    }

    fn accumulate_sales(
        sales: &SheetData,
        categories: &mut BTreeMap<String, BTreeMap<String, BrandTotals>>,
    ) -> Result<(), String> {
        let h = &sales.header;
        let cat_idx = h.require("财务大类", "销售用券情况统计.xlsx")?;
        let brand_idx = h.require("品牌", "销售用券情况统计.xlsx")?;
        let sub_idx = h.require("补贴额", "销售用券情况统计.xlsx")?;
        let qty_idx = h.require("数量", "销售用券情况统计.xlsx")?;
        let remark_idx = h.require("备注", "销售用券情况统计.xlsx")?;

        for row in &sales[1..] {
            let cat = cell_to_string(&row[cat_idx]);
            let brand = cell_to_string(&row[brand_idx]);
            let remark = cell_to_string(&row[remark_idx]);
            if remark == "退货-原单" || remark == "退货-退单" {
                continue;
            }
            let totals = categories.entry(cat).or_default().entry(brand).or_default();
            // 非展示状态仍保留实际品类品牌组合，但不计入已上传/未上传数值。
            if let Some(status) = summary_status_index(&remark) {
                totals.sales[status].0 += cell_to_decimal(&row[sub_idx]).unwrap_or(Decimal::ZERO);
                totals.sales[status].1 += cell_to_decimal(&row[qty_idx])
                    .and_then(|d| d.to_i64())
                    .unwrap_or(0);
            }
        }
        Ok(())
    }

    fn finalize(categories: BTreeMap<String, BTreeMap<String, BrandTotals>>) -> Self {
        let groups = sort_category_groups(categories)
            .into_iter()
            .map(|(category, brands)| CategorySummary {
                category,
                brands: brands
                    .into_iter()
                    .map(|(brand, totals)| BrandSummary { brand, totals })
                    .collect(),
            })
            .collect();
        Self { groups }
    }

    pub fn categories(&self) -> &[CategorySummary] {
        &self.groups
    }
}

struct ClassifiedUpload {
    category: String,
    brand: String,
    subsidy: Decimal,
    submit_date: NaiveDate,
}

/// 报表规则第4.2.1节：已上传按参考号取最新并解析品类品牌。今日、昨日、本月由调用方按提交日期筛选。
fn classify_uploads(
    sales: &SheetData,
    app_upload: &SheetData,
    dig_upload: &SheetData,
    uploads: &CurrentUploads<'_>,
    invoices: &SheetData,
) -> Result<(Vec<ClassifiedUpload>, Vec<String>), String> {
    let h = &sales.header;
    let cat_idx = h.require("财务大类", "销售用券情况统计.xlsx")?;
    let brand_idx = h.require("品牌", "销售用券情况统计.xlsx")?;
    let ref_idx = h.find(&["参考号"]);
    let sales_inv_idx = h.find(&["数电发票号码"]);
    let mut sales_by_ref = UniqueIndex::default();
    let mut sales_by_inv = UniqueIndex::default();
    for row in &sales[1..] {
        let cat = cell_to_string(&row[cat_idx]);
        let brand = cell_to_string(&row[brand_idx]);
        if let Some(idx) = ref_idx {
            let key = cell_to_string(&row[idx]);
            if !key.is_empty() {
                sales_by_ref.insert(key, (cat.clone(), brand.clone()));
            }
        }
        if let Some(idx) = sales_inv_idx {
            let key = cell_to_string(&row[idx]);
            if !key.is_empty() {
                sales_by_inv.insert(key, (cat.clone(), brand.clone()));
            }
        }
    }

    let inv_h = &invoices.header;
    let inv_no_idx = inv_h.require("数电发票号码", "发票明细.xlsx")?;
    let inv_cat_idx = inv_h.require("大类", "发票明细.xlsx")?;
    let inv_brand_idx = inv_h.require("品牌", "发票明细.xlsx")?;
    let mut invoice_by_no = UniqueIndex::default();
    for row in &invoices[1..] {
        let no = cell_to_string(&row[inv_no_idx]);
        if !no.is_empty() {
            invoice_by_no.insert(
                no,
                (
                    cell_to_string(&row[inv_cat_idx]),
                    align_invoice_brand(&cell_to_string(&row[inv_brand_idx])).to_string(),
                ),
            );
        }
    }

    // 先使用按 UUID 去重后的已上传行，再跨两表按非空参考号取更新时间最新记录。
    let mut candidates = Vec::new();
    for (sheet, current_rows, label, is_digital) in [
        (app_upload, &uploads.app, APPLIANCE_UPLOAD, false),
        (dig_upload, &uploads.dig, DIGITAL_UPLOAD, true),
    ] {
        let h = &sheet.header;
        let ref_idx = h.require("检索参考号", label)?;
        let inv_idx = h.require("发票号码", label)?;
        let status_idx = h.require("状态", label)?;
        let submit_idx = h.require("提交时间", label)?;
        let updated_idx = h.require("更新时间", label)?;
        let subsidy_idx = h.require("补贴金额", label)?;
        fn cell(row: &[Data], idx: usize) -> &Data {
            row.get(idx).unwrap_or(&Data::Empty)
        }
        for row in current_rows {
            candidates.push(UploadCandidate {
                reference: cell_to_string(cell(row, ref_idx)),
                updated_at: parse_cell_datetime(cell(row, updated_idx)),
                submit: SubmitTime::parse(cell(row, submit_idx)),
                status: cell_to_string(cell(row, status_idx)),
                invoice_no: cell_to_string(cell(row, inv_idx)),
                subsidy: cell_to_decimal(cell(row, subsidy_idx)).unwrap_or(Decimal::ZERO),
                is_digital,
            });
        }
    }

    fn complete(pair: Option<&(String, String)>) -> Option<&(String, String)> {
        pair.filter(|(cat, brand)| !cat.is_empty() && (cat == "数码" || !brand.is_empty()))
    }
    // 最新时间并列时，状态、补贴金额、提交日期不同按未命中，与财务统筹同一索引。
    let mut identity = UniqueIndex::default();
    let mut first_row: BTreeMap<&str, &UploadCandidate> = BTreeMap::new();
    let mut latest = Vec::new();
    for item in crate::utils::latest::latest_by_key(
        &candidates,
        |item| (!item.reference.is_empty()).then_some(item.reference.as_str()),
        |item| item.updated_at,
    ) {
        if item.reference.is_empty() {
            latest.push(item);
            continue;
        }
        identity.insert(
            item.reference.clone(),
            (item.status.clone(), item.subsidy, item.submit.date()),
        );
        // 同为 None 时，只要并列组里有无法解析的提交时间就保留它，避免告警依赖行顺序。
        first_row
            .entry(item.reference.as_str())
            .and_modify(|chosen| {
                if matches!(item.submit, SubmitTime::Unparsed) {
                    *chosen = item;
                }
            })
            .or_insert(item);
    }
    for (reference, row) in &first_row {
        if identity.get(reference).is_some() {
            latest.push(*row);
        }
    }
    let mut warnings = Vec::new();
    if let Some(warning) = identity.warning("昨日上传、今日上传、本月单月累计上传")
    {
        warnings.push(warning);
    }
    let mut classified = Vec::new();
    let mut unparsed_refs = Vec::new();
    for item in latest {
        if !UPLOADED_REMARKS.contains(&item.status.as_str()) {
            continue;
        }
        let SubmitTime::Date(submit_date) = item.submit else {
            if matches!(item.submit, SubmitTime::Unparsed) {
                unparsed_refs.push(item.reference.clone());
            }
            continue;
        };
        let (mut cat, brand) = complete(sales_by_ref.get(&item.reference))
            .or_else(|| complete(sales_by_inv.get(&item.invoice_no)))
            .or_else(|| invoice_by_no.get(&item.invoice_no))
            .map_or_else(
                || (String::new(), String::new()),
                |(c, b)| (c.clone(), b.clone()),
            );
        if cat.is_empty() && item.is_digital {
            cat = "数码".to_string();
        }
        classified.push(ClassifiedUpload {
            category: cat,
            brand,
            subsidy: item.subsidy,
            submit_date,
        });
    }
    if let Some(warning) = unparsed_submit_warning(&unparsed_refs) {
        warnings.push(warning);
    }
    Ok((classified, warnings))
}

/// 品类品牌汇总与收尾表共用一次已上传分类。
pub(crate) fn summaries(
    sales: &SheetData,
    app_upload: &SheetData,
    dig_upload: &SheetData,
    uploads: &CurrentUploads<'_>,
    invoices: &SheetData,
    today: NaiveDate,
) -> Result<(CategoryBrandSummary, ClosingSummary, Vec<String>), String> {
    let (rows, warnings) = classify_uploads(sales, app_upload, dig_upload, uploads, invoices)?;
    Ok((
        CategoryBrandSummary::with_uploads(sales, &rows, today)?,
        ClosingSummary::with_uploads(sales, &rows, today)?,
        warnings,
    ))
}

fn unparsed_submit_warning(references: &[String]) -> Option<String> {
    if references.is_empty() {
        return None;
    }
    let shown: Vec<_> = references
        .iter()
        .take(5)
        .map(|reference| {
            if reference.is_empty() {
                "空参考号"
            } else {
                reference.as_str()
            }
        })
        .collect();
    let samples = if references.len() <= 5 {
        shown.join("、")
    } else {
        format!("前5个：{}", shown.join("、"))
    };
    Some(format!(
        "提交时间：{} 条记录无法解析，未计入昨日上传、今日上传和本月单月累计上传（{samples}）",
        references.len()
    ))
}

#[derive(Clone, Copy)]
enum SubmitTime {
    Blank,
    Unparsed,
    Date(NaiveDate),
}

impl SubmitTime {
    fn parse(cell: &Data) -> Self {
        if let Some(date) = parse_cell_datetime(cell) {
            Self::Date(date.date())
        } else if is_blank_cell(cell) {
            Self::Blank
        } else {
            Self::Unparsed
        }
    }

    /// 空白和无法解析都不参与冲突比较，两者都相当于没有提交日期。
    fn date(self) -> Option<NaiveDate> {
        match self {
            Self::Date(date) => Some(date),
            Self::Blank | Self::Unparsed => None,
        }
    }
}

struct UploadSpan {
    yesterday: bool,
    today: bool,
    month: bool,
}

fn upload_span(date: NaiveDate, today: NaiveDate) -> UploadSpan {
    let month = date.year() == today.year() && date.month() == today.month();
    UploadSpan {
        yesterday: Some(date) == today.checked_sub_days(Days::new(1)),
        today: month && date == today,
        month,
    }
}

struct UploadCandidate {
    reference: String,
    updated_at: Option<chrono::NaiveDateTime>,
    submit: SubmitTime,
    status: String,
    invoice_no: String,
    subsidy: Decimal,
    is_digital: bool,
}

/// 国补收尾工作表的一格金额和台数。
#[derive(Clone, Copy, Default)]
struct AmountCount {
    amount: Decimal,
    count: i64,
}

impl AmountCount {
    fn add(self, amount: Decimal, count: i64) -> Self {
        Self {
            amount: self.amount + amount,
            count: self.count + count,
        }
    }
}

/// 一个财务大类或品牌的收尾指标。槽位依次为 1–11 月、12 月、全年、已回款、审核通过未回款、待审核、审核失败、未上传。上传槽位为昨日、本月累计。
#[derive(Clone, Copy, Default)]
pub(crate) struct ClosingMetrics {
    slots: [AmountCount; 8],
    uploads: [AmountCount; 2],
}

impl ClosingMetrics {
    pub(crate) fn add(self, other: Self) -> Self {
        let mut slots = self.slots;
        for (slot, other) in slots.iter_mut().zip(other.slots) {
            *slot = slot.add(other.amount, other.count);
        }
        let mut uploads = self.uploads;
        for (slot, other) in uploads.iter_mut().zip(other.uploads) {
            *slot = slot.add(other.amount, other.count);
        }
        Self { slots, uploads }
    }

    fn add_upload(&mut self, index: usize, amount: Decimal, count: i64) {
        self.uploads[index] = self.uploads[index].add(amount, count);
    }

    /// 昨日上传、本月累计上传。金额是补贴金额，台数是上传记录条数。
    pub fn uploads(self) -> [(Decimal, i64); 2] {
        self.uploads.map(|slot| (slot.amount, slot.count))
    }

    /// 国补发生额：1–11 月、12 月、全年。月份只看单据日期，不限年份。
    fn add_occurrence(&mut self, month: Option<u32>, amount: Decimal, count: i64) {
        self.slots[2] = self.slots[2].add(amount, count);
        match month {
            Some(12) => self.slots[1] = self.slots[1].add(amount, count),
            Some(1..=11) => self.slots[0] = self.slots[0].add(amount, count),
            _ => {}
        }
    }

    fn add_status(&mut self, status: usize, amount: Decimal, count: i64) {
        self.slots[status] = self.slots[status].add(amount, count);
    }

    /// 金额与台数：1–11 月、12 月、全年、已回款、审核通过未回款、待审核、审核失败、未上传、小计。
    pub fn pairs(self) -> [(Decimal, i64); 9] {
        let subtotal = self.slots[4..]
            .iter()
            .fold(AmountCount::default(), |sum, slot| {
                sum.add(slot.amount, slot.count)
            });
        let mut pairs = [(Decimal::ZERO, 0); 9];
        for (pair, slot) in pairs.iter_mut().zip(self.slots) {
            *pair = (slot.amount, slot.count);
        }
        pairs[8] = (subtotal.amount, subtotal.count);
        pairs
    }
}

pub(crate) struct ClosingBrand {
    brand: String,
    metrics: ClosingMetrics,
}

impl ClosingBrand {
    pub fn brand(&self) -> &str {
        &self.brand
    }

    pub fn metrics(&self) -> ClosingMetrics {
        self.metrics
    }
}

pub(crate) struct ClosingCategory {
    category: String,
    brands: Vec<ClosingBrand>,
}

impl ClosingCategory {
    pub fn category(&self) -> &str {
        &self.category
    }

    pub fn brands(&self) -> &[ClosingBrand] {
        &self.brands
    }

    pub fn totals(&self) -> ClosingMetrics {
        self.brands
            .iter()
            .fold(ClosingMetrics::default(), |sum, brand| {
                sum.add(brand.metrics)
            })
    }
}

/// 国补收尾工作表：销售用券按财务大类、品牌汇总。排序与品类品牌汇总相同。
pub(crate) struct ClosingSummary {
    groups: Vec<ClosingCategory>,
}

impl ClosingSummary {
    /// 报表规则第4.7节。发生额与回款只读销售用券；上传列由 `summaries` 填入。
    #[cfg(test)]
    pub fn from_sales(sales: &SheetData) -> Result<Self, String> {
        Ok(Self::finalize(Self::sales_categories(sales)?))
    }

    fn with_uploads(
        sales: &SheetData,
        rows: &[ClassifiedUpload],
        today: NaiveDate,
    ) -> Result<Self, String> {
        let mut categories = Self::sales_categories(sales)?;
        for item in rows {
            let span = upload_span(item.submit_date, today);
            if !span.yesterday && !span.month {
                continue;
            }
            let metrics = categories
                .entry(item.category.clone())
                .or_default()
                .entry(item.brand.clone())
                .or_default();
            // 槽位依次为昨日、本月累计。
            if span.yesterday {
                metrics.add_upload(0, item.subsidy, 1);
            }
            if span.month {
                metrics.add_upload(1, item.subsidy, 1);
            }
        }
        Ok(Self::finalize(categories))
    }

    fn sales_categories(
        sales: &SheetData,
    ) -> Result<BTreeMap<String, BTreeMap<String, ClosingMetrics>>, String> {
        let h = &sales.header;
        let cat_idx = h.require("财务大类", "销售用券情况统计.xlsx")?;
        let brand_idx = h.require("品牌", "销售用券情况统计.xlsx")?;
        let sub_idx = h.require("补贴额", "销售用券情况统计.xlsx")?;
        let qty_idx = h.require("数量", "销售用券情况统计.xlsx")?;
        let remark_idx = h.require("备注", "销售用券情况统计.xlsx")?;
        let date_idx = h.require("单据日期", "销售用券情况统计.xlsx")?;
        let mut categories: BTreeMap<String, BTreeMap<String, ClosingMetrics>> = BTreeMap::new();
        for row in &sales[1..] {
            let remark = cell_to_string(row.get(remark_idx).unwrap_or(&Data::Empty));
            let cat = cell_to_string(row.get(cat_idx).unwrap_or(&Data::Empty));
            let brand = cell_to_string(row.get(brand_idx).unwrap_or(&Data::Empty));
            let metrics = categories.entry(cat).or_default().entry(brand).or_default();
            let amount =
                cell_to_decimal(row.get(sub_idx).unwrap_or(&Data::Empty)).unwrap_or(Decimal::ZERO);
            let count = cell_to_decimal(row.get(qty_idx).unwrap_or(&Data::Empty))
                .and_then(|value| value.to_i64())
                .unwrap_or(0);
            let month = parse_cell_datetime(row.get(date_idx).unwrap_or(&Data::Empty))
                .map(|date| date.month());
            // 发生额是该月全部明细，含退货正负相抵，不按备注筛选。
            metrics.add_occurrence(month, amount, count);
            if let Some(status) = match remark.as_str() {
                "已回款" => Some(3),
                "审核通过未回款" => Some(4),
                "待审核" => Some(5),
                "审核失败" => Some(6),
                "未上传" => Some(7),
                _ => None,
            } {
                metrics.add_status(status, amount, count);
            }
        }
        Ok(categories)
    }

    fn finalize(categories: BTreeMap<String, BTreeMap<String, ClosingMetrics>>) -> Self {
        let groups = sort_category_groups(categories)
            .into_iter()
            .map(|(category, brands)| ClosingCategory {
                category,
                brands: brands
                    .into_iter()
                    .map(|(brand, metrics)| ClosingBrand { brand, metrics })
                    .collect(),
            })
            .collect();
        Self { groups }
    }

    pub fn categories(&self) -> &[ClosingCategory] {
        &self.groups
    }
}

/// 报表规则第4.6节：固定品牌组（表头、清洗后品牌、财务大类限制），按展示顺序排列。
const OCCURRENCE_GROUPS: [(&str, &str, Option<&str>); 13] = [
    ("海尔系", "海尔", None),
    ("美的系", "美的", None),
    ("海信系", "海信", None),
    ("TCL系", "TCL", None),
    ("博世系", "博世", None),
    ("西门子系", "西门子", None),
    ("老板", "老板", None),
    ("方太", "方太", None),
    // 清洗后的史密斯品牌名为 AO史密斯。
    ("史密斯", "AO史密斯", None),
    ("格力空调", "格力", Some("空调")),
    ("创维电视", "创维", Some("彩电")),
    ("华为（数码+新业务）", "华为", Some("数码")),
    ("小米（新业务）", "小米", Some("数码")),
];

pub(crate) const OCCURRENCE_METRICS: [&str; 4] = ["使用金额", "已回款", "未回款", "其中：未上传"];

/// 国补发生情况：固定品牌组的累计使用金额、已回款与未上传金额。
pub(crate) struct BrandOccurrence {
    totals: [(Decimal, Decimal, Decimal); OCCURRENCE_GROUPS.len()],
}

impl BrandOccurrence {
    pub fn from_sales(sales: &SheetData) -> Result<Self, String> {
        let h = &sales.header;
        let cat_idx = h.require("财务大类", "销售用券情况统计.xlsx")?;
        let brand_idx = h.require("品牌", "销售用券情况统计.xlsx")?;
        let sub_idx = h.require("补贴额", "销售用券情况统计.xlsx")?;
        let remark_idx = h.require("备注", "销售用券情况统计.xlsx")?;
        let mut totals = [(Decimal::ZERO, Decimal::ZERO, Decimal::ZERO); OCCURRENCE_GROUPS.len()];
        for row in &sales[1..] {
            let (cat, brand) = (
                cell_to_string(&row[cat_idx]),
                cell_to_string(&row[brand_idx]),
            );
            let Some(group) = OCCURRENCE_GROUPS
                .iter()
                .position(|(_, b, c)| *b == brand && c.is_none_or(|c| c == cat))
            else {
                continue;
            };
            let amount = cell_to_decimal(&row[sub_idx]).unwrap_or(Decimal::ZERO);
            let (used, paid, unuploaded) = &mut totals[group];
            *used += amount;
            match cell_to_string(&row[remark_idx]).as_str() {
                "已回款" => *paid += amount,
                "未上传" => *unuploaded += amount,
                _ => {}
            }
        }
        Ok(Self { totals })
    }

    /// 按展示顺序返回（表头，[使用金额，已回款，未回款，其中：未上传]）。
    pub fn brand_groups(
        &self,
    ) -> impl Iterator<Item = (&'static str, [Decimal; OCCURRENCE_METRICS.len()])> + '_ {
        OCCURRENCE_GROUPS.iter().zip(&self.totals).map(
            |((label, _, _), &(used, paid, unuploaded))| {
                (*label, [used, paid, used - paid, unuploaded])
            },
        )
    }
}

fn build_invoice_name_index(invoices: &SheetData) -> Result<UniqueIndex<String>, String> {
    let inv_h = &invoices.header;
    let inv_no_idx = inv_h
        .find(&["数电发票号码"])
        .ok_or("发票明细缺少数电发票号码")?;
    let inv_name_idx = inv_h
        .find(&["主要商品名称"])
        .ok_or("发票明细缺少主要商品名称")?;
    let mut index = UniqueIndex::default();
    for row in &invoices[1..] {
        let no = cell_to_string(&row[inv_no_idx]);
        let name = cell_to_string(&row[inv_name_idx]);
        if !no.is_empty() {
            index.insert(no, name);
        }
    }
    Ok(index)
}

#[derive(Default)]
pub(crate) struct AnomalyColors {
    app_pink: HashSet<u32>,
    dig_pink: HashSet<u32>,
    smart_home_pink: HashSet<u32>,
    invoice_yellow: HashSet<u32>,
    invoice_pink: HashSet<u32>,
}

impl AnomalyColors {
    #[cfg(test)]
    pub(crate) fn from_rows(
        app_pink: impl IntoIterator<Item = u32>,
        dig_pink: impl IntoIterator<Item = u32>,
        smart_home_pink: impl IntoIterator<Item = u32>,
        invoice_yellow: impl IntoIterator<Item = u32>,
        invoice_pink: impl IntoIterator<Item = u32>,
    ) -> Self {
        Self {
            app_pink: app_pink.into_iter().collect(),
            dig_pink: dig_pink.into_iter().collect(),
            smart_home_pink: smart_home_pink.into_iter().collect(),
            invoice_yellow: invoice_yellow.into_iter().collect(),
            invoice_pink: invoice_pink.into_iter().collect(),
        }
    }

    /// 记录已清洗表的异常底色行号（Excel 1 基，第 1 行为表头）。
    pub(crate) fn record_table(
        &mut self,
        category: crate::jobs::Category,
        table: &crate::model::Table,
    ) {
        use crate::jobs::Category;
        use crate::model::Fill;
        for (index, row) in table.rows.iter().enumerate() {
            let excel_row = index as u32 + 2;
            match (category, row.fill) {
                (Category::RefundAppliance, Some(Fill::Pink)) => {
                    self.app_pink.insert(excel_row);
                }
                (Category::RefundDigital, Some(Fill::Pink)) => {
                    self.dig_pink.insert(excel_row);
                }
                (Category::RefundSmartHome, Some(Fill::Pink)) => {
                    self.smart_home_pink.insert(excel_row);
                }
                (Category::Invoice, Some(Fill::Yellow)) => {
                    self.invoice_yellow.insert(excel_row);
                }
                (Category::Invoice, Some(Fill::Pink)) => {
                    self.invoice_pink.insert(excel_row);
                }
                _ => {}
            }
        }
    }
}

/// 已选列、已排序的明细区块（报表规则第4.3–4.5节）：渲染只按表头写列并逐行写入，
/// 取哪些行、哪些列及缺列报错都由提取负责。
#[derive(Debug, PartialEq, Clone)]
pub(crate) struct DetailSection {
    headers: Vec<String>,
    rows: Vec<Vec<Data>>,
    /// 需要静态标黄的数据行标记（异常回款中交易参考号唯一且非空的行）。
    highlight_rows: Vec<bool>,
}

const APPLIANCE_UPLOAD: &str = "已上传家电电脑.xlsx";
const DIGITAL_UPLOAD: &str = "已上传数码.xlsx";

/// 审核失败源行及其附加列（商品名称或 IMEI）。
type FailedRows<'a> = Vec<(&'a Vec<Data>, Vec<Data>)>;

const FAILED_FIELDS: [&str; 7] = [
    "交易日期",
    "检索参考号",
    "描述",
    "发票号码",
    "发票金额",
    "购买方名称",
    "S/N码",
];

impl DetailSection {
    pub fn headers(&self) -> &[String] {
        &self.headers
    }

    pub fn rows(&self) -> &[Vec<Data>] {
        &self.rows
    }

    pub fn is_highlighted(&self, index: usize) -> bool {
        self.highlight_rows.get(index).copied().unwrap_or(false)
    }

    /// 固定字段后接各区块附加列。记录已按状态筛成审核失败，不再输出状态列。
    fn failed(
        rows: FailedRows<'_>,
        source: &SheetData,
        label: &str,
        extra_headers: &[&str],
    ) -> Result<Self, String> {
        let mut headers: Vec<String> = FAILED_FIELDS.iter().map(|f| f.to_string()).collect();
        headers.extend(extra_headers.iter().map(|h| h.to_string()));
        // 没有失败记录时不要求固定字段存在。
        let columns = if rows.is_empty() {
            Vec::new()
        } else {
            source.select(FAILED_FIELDS, label)?
        };
        let rows = rows
            .into_iter()
            .map(|(row, extras)| {
                let mut values: Vec<Data> = columns
                    .iter()
                    .map(|column| column.cell(row).clone())
                    .collect();
                values.extend(extras);
                values
            })
            .collect();
        Ok(Self {
            headers,
            rows,
            highlight_rows: Vec::new(),
        })
    }

    /// 家电电脑审核失败行：按发票号码关联商品名称，商品名称升序，空值在后。
    fn appliance_failed_rows<'a>(
        app_up: &'a SheetData,
        current: &[&'a Vec<Data>],
        invoice_names: &UniqueIndex<String>,
    ) -> Result<FailedRows<'a>, String> {
        let status_idx = app_up.header.require("状态", "已上传明细")?;
        let inv_idx = app_up.header.require("发票号码", APPLIANCE_UPLOAD)?;
        let mut rows: FailedRows<'a> = current
            .iter()
            .copied()
            .filter(|row| cell_to_string(&row[status_idx]) == "审核失败")
            .map(|row| {
                let name = invoice_names
                    .get(&cell_to_string(&row[inv_idx]))
                    .cloned()
                    .unwrap_or_default();
                (row, vec![Data::String(name)])
            })
            .collect();
        rows.sort_by_cached_key(|(_, extras)| {
            let name = cell_to_string(&extras[0]);
            (name.is_empty(), name)
        });
        Ok(rows)
    }

    /// 数码审核失败行：保持源顺序，附 IMEI1、IMEI2。
    fn digital_failed_rows<'a>(
        dig_up: &'a SheetData,
        current: &[&'a Vec<Data>],
    ) -> Result<FailedRows<'a>, String> {
        let status_idx = dig_up.header.require("状态", "已上传明细")?;
        let imei1_idx = dig_up.header.require("IMEI1", DIGITAL_UPLOAD)?;
        let imei2_idx = dig_up.header.require("IMEI2", DIGITAL_UPLOAD)?;
        Ok(current
            .iter()
            .copied()
            .filter(|row| cell_to_string(&row[status_idx]) == "审核失败")
            .map(|row| {
                let imei = [imei1_idx, imei2_idx]
                    .map(|idx| Data::String(cell_to_string(&row[idx])))
                    .to_vec();
                (row, imei)
            })
            .collect())
    }

    #[cfg(test)]
    pub(crate) fn failed_appliance(
        app_up: &SheetData,
        invoice_names: &UniqueIndex<String>,
    ) -> Result<Self, String> {
        let (current, _) = UploadSheet::new(app_up, APPLIANCE_UPLOAD).current()?;
        let rows = Self::appliance_failed_rows(app_up, &current, invoice_names)?;
        Self::failed(rows, app_up, APPLIANCE_UPLOAD, &["商品名称"])
    }

    #[cfg(test)]
    pub(crate) fn failed_digital(dig_up: &SheetData) -> Result<Self, String> {
        let (current, _) = UploadSheet::new(dig_up, DIGITAL_UPLOAD).current()?;
        let rows = Self::digital_failed_rows(dig_up, &current)?;
        Self::failed(rows, dig_up, DIGITAL_UPLOAD, &["IMEI1", "IMEI2"])
    }

    /// 源表前 `width` 列原样输出（表头不足时补空）。
    fn leading_columns(source: &SheetData, width: usize, rows: Vec<&Vec<Data>>) -> Self {
        let take = |row: &Vec<Data>| -> Vec<Data> {
            (0..width)
                .map(|col| row.get(col).cloned().unwrap_or(Data::Empty))
                .collect()
        };
        Self {
            headers: take(&source[0]).iter().map(cell_to_string).collect(),
            rows: rows.into_iter().map(take).collect(),
            highlight_rows: Vec::new(),
        }
    }

    /// 异常回款：本店核销商编且粉色填充；重复参考号在前、不重复在后、空值最后，组内升序。
    /// 不重复的非空交易参考号静态标黄（与精确文本排序一致）。
    fn refund(
        refund: &SheetData,
        pink: &HashSet<u32>,
        stores: &[&str],
        file_label: &str,
    ) -> Result<Self, String> {
        let merchant_idx = refund.header.require("核销商编", "回款明细")?;
        let ref_idx = refund
            .header
            .find(&["交易参考号"])
            .ok_or_else(|| format!("{file_label} 缺少交易参考号"))?;
        let mut rows: Vec<&Vec<Data>> = refund
            .iter()
            .enumerate()
            .skip(1)
            .filter(|(index, row)| {
                let merchant = cell_to_string(&row[merchant_idx]);
                stores.contains(&merchant.as_str()) && pink.contains(&refund.excel_row_num(*index))
            })
            .map(|(_, row)| row)
            .collect();
        let reference_counts = rows.iter().fold(HashMap::new(), |mut counts, row| {
            *counts.entry(cell_to_string(&row[ref_idx])).or_insert(0) += 1;
            counts
        });
        rows.sort_by_cached_key(|row| {
            let reference = cell_to_string(&row[ref_idx]);
            (
                reference.is_empty(),
                reference_counts[&reference] == 1,
                reference,
            )
        });
        let highlight_rows: Vec<bool> = rows
            .iter()
            .map(|row| {
                let reference = cell_to_string(&row[ref_idx]);
                !reference.is_empty() && reference_counts[&reference] == 1
            })
            .collect();
        Ok(Self {
            highlight_rows,
            ..Self::leading_columns(refund, 24, rows)
        })
    }

    /// 异常发票行：黄色且非粉色填充，按匹配单据号升序、空值在后。
    fn invoice_rows<'a>(
        invoices: &'a SheetData,
        colors: &AnomalyColors,
    ) -> Result<Vec<&'a Vec<Data>>, String> {
        let doc_no_idx = invoices
            .header
            .find(&["匹配单据号"])
            .ok_or("发票明细缺少匹配单据号")?;
        let mut rows: Vec<&Vec<Data>> = invoices
            .iter()
            .enumerate()
            .skip(1)
            .filter(|(index, _)| {
                let row_num = invoices.excel_row_num(*index);
                colors.invoice_yellow.contains(&row_num) && !colors.invoice_pink.contains(&row_num)
            })
            .map(|(_, row)| row)
            .collect();
        rows.sort_by_cached_key(|row| {
            let doc_no = cell_to_string(&row[doc_no_idx]);
            (doc_no.is_empty(), doc_no)
        });
        Ok(rows)
    }

    /// 异常发票按第 4.5.1 节规定的 8 个字段名定位输出。
    fn invoices(invoices: &SheetData, rows: Vec<&Vec<Data>>) -> Result<Self, String> {
        const HEADERS: [&str; 8] = [
            "开票时间",
            "开票类型",
            "数电发票号码",
            "购方名称",
            "主要商品名称",
            "备注信息",
            "开票状态",
            "匹配单据号",
        ];
        let indices: Vec<usize> = HEADERS
            .iter()
            .map(|name| invoices.header.require(name, "发票明细.xlsx"))
            .collect::<Result<_, _>>()?;
        let rows = rows
            .into_iter()
            .map(|row| {
                indices
                    .iter()
                    .map(|&col| row.get(col).cloned().unwrap_or(Data::Empty))
                    .collect()
            })
            .collect();
        Ok(Self {
            headers: HEADERS.iter().map(|s| (*s).to_string()).collect(),
            rows,
            highlight_rows: Vec::new(),
        })
    }
}

/// 汇总报表第3–5张表的明细区块。
pub(crate) struct AnomalyDatasets {
    failed: [DetailSection; 2],
    refunds: Vec<(&'static str, DetailSection)>,
    invoices: DetailSection,
    warning: Option<String>,
}

impl AnomalyDatasets {
    #[cfg(test)]
    pub fn extract(inputs: &CommonInputs, colors: &AnomalyColors) -> Result<Self, String> {
        let uploads = CurrentUploads::from_sheets(&inputs.app_upload, &inputs.dig_upload)?;
        Self::extract_with_uploads(inputs, colors, &uploads)
    }

    /// 先取行、后选列：多处输入同时出错时，先报的错与按表渲染时一致。
    pub fn extract_with_uploads(
        inputs: &CommonInputs,
        colors: &AnomalyColors,
        uploads: &CurrentUploads<'_>,
    ) -> Result<Self, String> {
        let invoice_names = build_invoice_name_index(&inputs.invoices)?;
        let app_failed =
            DetailSection::appliance_failed_rows(&inputs.app_upload, &uploads.app, &invoice_names)?;
        let dig_failed = DetailSection::digital_failed_rows(&inputs.dig_upload, &uploads.dig)?;
        let mut refunds = vec![
            (
                "家电电脑异常回款明细",
                DetailSection::refund(
                    &inputs.app_refund,
                    &colors.app_pink,
                    &[inputs.app_store_code.as_str()],
                    "回款明细家电电脑.xlsx",
                )?,
            ),
            (
                "数码异常回款明细",
                DetailSection::refund(
                    &inputs.dig_refund,
                    &colors.dig_pink,
                    &[inputs.dig_store_code.as_str()],
                    "回款明细数码.xlsx",
                )?,
            ),
        ];
        if let Some(smart_home) = &inputs.smart_home_refund {
            refunds.push((
                "智能家居异常回款明细",
                DetailSection::refund(
                    smart_home,
                    &colors.smart_home_pink,
                    &[
                        inputs.app_store_code.as_str(),
                        inputs.dig_store_code.as_str(),
                    ],
                    "回款明细智能家居.xlsx",
                )?,
            ));
        }
        let invoice_rows = DetailSection::invoice_rows(&inputs.invoices, colors)?;
        Ok(Self {
            failed: [
                DetailSection::failed(
                    app_failed,
                    &inputs.app_upload,
                    APPLIANCE_UPLOAD,
                    &["商品名称"],
                )?,
                DetailSection::failed(
                    dig_failed,
                    &inputs.dig_upload,
                    DIGITAL_UPLOAD,
                    &["IMEI1", "IMEI2"],
                )?,
            ],
            refunds,
            invoices: DetailSection::invoices(&inputs.invoices, invoice_rows)?,
            warning: invoice_names.warning("发票商品名称索引"),
        })
    }

    /// 审核失败：家电电脑、数码。
    pub fn failed(&self) -> &[DetailSection; 2] {
        &self.failed
    }

    /// 异常回款：家电电脑、数码，存在智能家居回款时追加智能家居区块。
    pub fn refunds(&self) -> &[(&'static str, DetailSection)] {
        &self.refunds
    }

    pub fn invoices(&self) -> &DetailSection {
        &self.invoices
    }

    /// 发票商品名称索引的冲突告警。
    pub fn warning(&self) -> Option<String> {
        self.warning.clone()
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sales(rows: &[&[&str]]) -> SheetData {
        SheetData::new(
            std::iter::once(&["财务大类", "品牌", "补贴额", "数量", "备注"][..])
                .chain(rows.iter().copied())
                .map(|row| {
                    row.iter()
                        .map(|value| Data::String((*value).into()))
                        .collect()
                })
                .collect(),
        )
    }

    /// 报表规则第4.6节：品牌归组、品类限制、已回款口径、退货相抵、无数据组与负未回款。
    #[test]
    fn brand_occurrence_groups_fixed_brands_and_nets_returns() {
        let input = sales(&[
            &["冰箱", "海尔", "100.50", "1", "已回款"],
            &["洗衣机", "海尔", "20", "1", "待审核"],
            &["洗衣机", "海尔", "12.50", "1", "未上传"],
            &["空调", "格力", "30", "1", "已回款"],
            &["冰箱", "格力", "999", "1", "未上传"],
            &["彩电", "创维", "50", "1", "退货-原单"],
            &["彩电", "创维", "-50", "-1", "退货-退单"],
            &["数码", "华为", "10", "1", "已回款"],
            &["彩电", "华为（终端）", "999", "1", "已回款"],
            &["厨卫", "AO史密斯", "40", "1", "已回款"],
            &["厨卫", "AO史密斯", "-40", "-1", "未上传"],
            &["数码", "OPPO", "999", "1", "已回款"],
        ]);
        let groups: Vec<_> = BrandOccurrence::from_sales(&input)
            .unwrap()
            .brand_groups()
            .collect();
        assert_eq!(groups.len(), 13);
        let d = |cents: i64| Decimal::new(cents, 2);
        let expect = |label: &str, used: i64, paid: i64, unpaid: i64, unuploaded: i64| {
            let (_, values) = groups.iter().find(|(name, _)| *name == label).unwrap();
            assert_eq!(
                *values,
                [d(used), d(paid), d(unpaid), d(unuploaded)],
                "{label}"
            );
        };
        expect("海尔系", 13300, 10050, 3250, 1250);
        expect("格力空调", 3000, 3000, 0, 0);
        expect("创维电视", 0, 0, 0, 0);
        expect("华为（数码+新业务）", 1000, 1000, 0, 0);
        expect("史密斯", 0, 4000, -4000, -4000);
        expect("小米（新业务）", 0, 0, 0, 0);
        for (label, [used, paid, unpaid, _]) in &groups {
            assert_eq!(*used, paid + unpaid, "{label}");
        }
    }

    #[test]
    fn category_brand_summary_orders_actual_combinations_and_aggregates_uploaded_and_totals() {
        let input = sales(&[
            &["Z", "B", "900", "1", "其他"],
            &["冰箱", "海尔", "10.25", "1", "已回款"],
            &["冰箱", "海尔", "-2.25", "-1", "已回款"],
            &["冰箱", "博世", "5", "2", "待审核"],
            &["冰箱", "Z", "4", "1", "未上传"],
            &["冰箱", "A", "3", "1", "审核失败"],
            &["冰箱", "", "6", "1", "审核通过未回款"],
            &["A", "", "7", "1", ""],
            &["", "", "8", "1", "未上传"],
            &["退货品类", "退货品牌", "20", "1", " 退货-原单 "],
            &["退货品类", "退货品牌", "-20", "-1", "退货-退单"],
        ]);
        let summary = CategoryBrandSummary::from_sales(&input).unwrap();
        let names: Vec<_> = summary
            .categories()
            .iter()
            .flat_map(|group| {
                group
                    .brands
                    .iter()
                    .map(move |brand| (group.category.as_str(), brand.brand.as_str()))
            })
            .collect();
        assert_eq!(
            names,
            [
                ("冰箱", "博世"),
                ("冰箱", "海尔"),
                ("冰箱", ""),
                ("冰箱", "A"),
                ("冰箱", "Z"),
                ("", ""),
                ("A", ""),
                ("Z", "B")
            ]
        );
        let zero = (Decimal::ZERO, 0);
        let fridge = &summary.categories()[0];
        let brands = &fridge.brands;
        assert_eq!(
            brands[0].statuses(),
            [
                (Decimal::from(5), 2),
                (Decimal::from(5), 2),
                zero,
                zero,
                zero,
                zero
            ]
        );
        assert_eq!(
            brands[1].statuses(),
            [
                (Decimal::from(8), 0),
                (Decimal::from(8), 0),
                zero,
                zero,
                zero,
                zero
            ]
        );
        assert_eq!(
            brands[2].statuses(),
            [
                (Decimal::from(6), 1),
                (Decimal::from(6), 1),
                zero,
                zero,
                zero,
                zero
            ]
        );
        assert_eq!(
            brands[3].statuses(),
            [
                (Decimal::from(3), 1),
                (Decimal::from(3), 1),
                zero,
                zero,
                zero,
                zero
            ]
        );
        assert_eq!(
            brands[4].statuses(),
            [
                (Decimal::from(4), 1),
                zero,
                (Decimal::from(4), 1),
                zero,
                zero,
                zero
            ]
        );
        // 冰箱大类总计：国补发生额 = 26 (数量 5)，已上传 = 22 (数量 4)，未上传 = 4 (数量 1)。
        assert_eq!(
            fridge.totals(),
            [
                (Decimal::from(26), 5),
                (Decimal::from(22), 4),
                (Decimal::from(4), 1),
                zero,
                zero,
                zero,
            ]
        );
        assert_eq!(
            summary.categories()[1].totals(),
            [
                (Decimal::from(8), 1),
                zero,
                (Decimal::from(8), 1),
                zero,
                zero,
                zero
            ]
        );
        assert_eq!(summary.categories()[2].brands[0].statuses(), [zero; 6]);
        assert_eq!(summary.categories()[2].totals(), [zero; 6]);
        assert_eq!(summary.categories()[3].brands[0].statuses(), [zero; 6]);
        assert_eq!(summary.categories()[3].totals(), [zero; 6]);
    }

    #[test]
    fn category_brand_summary_aggregates_today_and_month_uploads() {
        let s = |v: &str| Data::String(v.into());
        let sales = SheetData::new(vec![
            vec![
                s("财务大类"),
                s("品牌"),
                s("补贴额"),
                s("数量"),
                s("备注"),
                s("参考号"),
                s("数电发票号码"),
                s("单据日期"),
            ],
            vec![
                s("冰箱"),
                s("海尔"),
                Data::Int(500),
                Data::Int(1),
                s("已回款"),
                s("REF-1"),
                s("INV-1"),
            ],
            vec![
                s("冰箱"),
                s("海尔"),
                Data::Int(0),
                Data::Int(0),
                s("其他"),
                s("REF-YDAY"),
                s(""),
            ],
        ]);
        let up_header = vec![
            s("实时清分UUID"),
            s("检索参考号"),
            s("发票号码"),
            s("状态"),
            s("提交时间"),
            s("更新时间"),
            s("补贴金额"),
        ];
        let up_row = |uuid: &str, r: &str, inv: &str, st: &str, sub: &str, upd: &str, amt: i64| {
            vec![s(uuid), s(r), s(inv), s(st), s(sub), s(upd), Data::Int(amt)]
        };
        let app_upload = SheetData::new(vec![
            up_header.clone(),
            // 重提：旧提交（本月非今日）被新提交（今日）取代。
            up_row(
                "U1",
                "REF-1",
                "INV-1",
                "审核失败",
                "2026-12-01 09:00:00",
                "2026-12-01 10:00:00",
                500,
            ),
            up_row(
                "U2",
                "REF-1",
                "INV-1",
                "已回款",
                "2026-12-12 09:00:00",
                "2026-12-12 10:00:00",
                500,
            ),
            // 上月提交：不计入本月或今日。
            up_row(
                "U3",
                "REF-OLD",
                "INV-1",
                "已回款",
                "2026-11-30 12:00:00",
                "2026-12-12 10:00:00",
                999,
            ),
            // 审核终止：不计入。
            up_row(
                "U4",
                "REF-TERM",
                "INV-1",
                "审核终止",
                "2026-12-12 09:00:00",
                "2026-12-12 09:00:00",
                888,
            ),
            // 家电表且销售与发票均未命中：归入 ("", "") 新增行（今日）。
            up_row(
                "U6",
                "REF-MISS",
                "INV-MISS",
                "审核通过未回款",
                "2026-12-12 11:00:00",
                "2026-12-12 11:00:00",
                200,
            ),
            // 昨日：计入昨日和本月，不计入今日。
            up_row(
                "U8",
                "REF-YDAY",
                "INV-1",
                "已回款",
                "2026-12-11 08:00:00",
                "2026-12-11 08:00:00",
                40,
            ),
        ]);
        let dig_upload = SheetData::new(vec![
            up_header,
            // 销售用券未命中，兜底发票明细并把 vivo 归一为 VIVO（本月非今日）。
            up_row(
                "U5",
                "REF-DIG",
                "INV-VIVO",
                "待审核",
                "2026-12-05 14:00:00",
                "2026-12-05 14:00:00",
                300,
            ),
            // 数码表且发票大类为空：直接归入数码（今日）。
            up_row(
                "U7",
                "REF-DIG-EMPTY",
                "INV-EMPTY-CAT",
                "待审核",
                "2026-12-12 12:00:00",
                "2026-12-12 12:00:00",
                150,
            ),
        ]);
        let invoices = SheetData::new(vec![
            vec![s("数电发票号码"), s("大类"), s("品牌")],
            vec![s("INV-VIVO"), s("数码"), s("vivo")],
            vec![s("INV-EMPTY-CAT"), s(""), s("OPPO")],
        ]);
        let uploads = CurrentUploads::from_sheets(&app_upload, &dig_upload).unwrap();
        let today = NaiveDate::from_ymd_opt(2026, 12, 12).unwrap();
        let (summary, _, _) =
            summaries(&sales, &app_upload, &dig_upload, &uploads, &invoices, today).unwrap();

        let find = |cat: &str, brand: &str| {
            summary
                .categories()
                .iter()
                .find(|g| g.category() == cat)
                .unwrap()
                .brands()
                .iter()
                .find(|b| b.brand() == brand)
                .unwrap()
                .statuses()
        };
        let zero = (Decimal::ZERO, 0);
        // 冰箱/海尔：昨日 40/1，今日 500/1，本月 540/2（旧失败记录已被更新记录取代）。
        assert_eq!(
            find("冰箱", "海尔"),
            [
                (Decimal::from(500), 1),
                (Decimal::from(500), 1),
                zero,
                (Decimal::from(40), 1),
                (Decimal::from(500), 1),
                (Decimal::from(540), 2),
            ]
        );
        // 数码/VIVO：发票兜底 + vivo→VIVO，昨日 0，今日 0，本月 300/1；数码大类合计含发票大类为空的 U7（今日 150/1，本月 450/2）。
        assert_eq!(
            find("数码", "VIVO"),
            [zero, zero, zero, zero, zero, (Decimal::from(300), 1)]
        );
        let digital = summary
            .categories()
            .iter()
            .find(|g| g.category() == "数码")
            .unwrap();
        assert_eq!(
            digital.totals(),
            [
                zero,
                zero,
                zero,
                zero,
                (Decimal::from(150), 1),
                (Decimal::from(450), 2)
            ]
        );
        // 家电未命中大类/品牌：归入 ("", "")，昨日 0，今日 200/1，本月 200/1。
        assert_eq!(
            find("", ""),
            [
                zero,
                zero,
                zero,
                zero,
                (Decimal::from(200), 1),
                (Decimal::from(200), 1)
            ]
        );
    }

    /// 报表规则第4.2.1节：同一参考号、同一更新时间，内容相同只计一条，内容不同整组不计入。
    #[test]
    fn same_reference_timestamp_counts_once_or_not_at_all() {
        let text = |value: &str| Data::String(value.into());
        let sales = SheetData::new(vec![
            vec![
                text("财务大类"),
                text("品牌"),
                text("补贴额"),
                text("数量"),
                text("备注"),
                text("参考号"),
                text("单据日期"),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("SAME"),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("DIFF"),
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
        let row = |uuid: &str, reference: &str, amount: i64| {
            vec![
                text(uuid),
                text(reference),
                text(""),
                text("已回款"),
                text("2026-12-12 09:00:00"),
                text("2026-12-12 10:00:00"),
                Data::Int(amount),
            ]
        };
        let uploads = SheetData::new(vec![
            header,
            row("U1", "SAME", 500),
            row("U2", "SAME", 500),
            row("U3", "DIFF", 100),
            row("U4", "DIFF", 200),
        ]);
        let empty = SheetData::new(vec![uploads[0].clone()]);
        let invoices = SheetData::new(vec![vec![text("数电发票号码"), text("大类"), text("品牌")]]);
        let current = CurrentUploads::from_sheets(&uploads, &empty).unwrap();
        let (summary, _, warnings) = summaries(
            &sales,
            &uploads,
            &empty,
            &current,
            &invoices,
            NaiveDate::from_ymd_opt(2026, 12, 12).unwrap(),
        )
        .unwrap();
        let haier = summary.categories()[0].brands()[0].statuses();
        assert_eq!(haier[4], (Decimal::from(500), 1));
        assert_eq!(haier[5], (Decimal::from(500), 1));
        assert_eq!(
            warnings,
            vec![
                "昨日上传、今日上传、本月单月累计上传：1 个键对应多条内容不同的记录，已按未命中处理（DIFF）"
                    .to_string()
            ]
        );
    }

    /// 报表规则第4.2.1节：参考号去掉首尾空白后匹配，空格不同仍是同一参考号。
    #[test]
    fn reference_match_ignores_edge_whitespace() {
        let text = |value: &str| Data::String(value.into());
        let sales = SheetData::new(vec![
            vec![text("财务大类"), text("品牌"), text("参考号")],
            vec![text("冰箱"), text("海尔"), text(" REF ")],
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
        let row = |uuid: &str, reference: &str, amount: i64| {
            vec![
                text(uuid),
                text(reference),
                text(""),
                text("已回款"),
                text("2026-12-12 09:00:00"),
                text("2026-12-12 10:00:00"),
                Data::Int(amount),
            ]
        };
        let uploads = SheetData::new(vec![header, row("U1", "REF", 100)]);
        let empty = SheetData::new(vec![uploads[0].clone()]);
        let invoices = SheetData::new(vec![vec![text("数电发票号码"), text("大类"), text("品牌")]]);
        let current = CurrentUploads::from_sheets(&uploads, &empty).unwrap();
        let (classified, _) =
            classify_uploads(&sales, &uploads, &empty, &current, &invoices).unwrap();
        let matched = classified
            .iter()
            .find(|row| row.subsidy == Decimal::from(100))
            .unwrap();
        assert_eq!(
            (matched.category.as_str(), matched.brand.as_str()),
            ("冰箱", "海尔")
        );
    }

    #[test]
    fn unparsed_submit_time_is_omitted_and_warned() {
        let text = |value: &str| Data::String(value.into());
        let sales = SheetData::new(vec![vec![
            text("财务大类"),
            text("品牌"),
            text("补贴额"),
            text("数量"),
            text("备注"),
            text("单据日期"),
        ]]);
        let header = vec![
            text("实时清分UUID"),
            text("检索参考号"),
            text("发票号码"),
            text("状态"),
            text("提交时间"),
            text("更新时间"),
            text("补贴金额"),
        ];
        let row = |uuid: &str, reference: &str, submitted: &str, amount: i64| {
            vec![
                text(uuid),
                text(reference),
                text(""),
                text("已回款"),
                text(submitted),
                text("2026-12-18 10:00:00"),
                Data::Int(amount),
            ]
        };
        let uploads = SheetData::new(vec![
            header.clone(),
            row("U1", "BAD", "2026年12月18日", 100),
            row("U2", "BLANK", "", 50),
        ]);
        let empty = SheetData::new(vec![header.clone()]);
        let invoices = SheetData::new(vec![vec![text("数电发票号码"), text("大类"), text("品牌")]]);
        let current = CurrentUploads::from_sheets(&empty, &uploads).unwrap();
        let (summary, _, warnings) = summaries(
            &sales,
            &empty,
            &uploads,
            &current,
            &invoices,
            NaiveDate::from_ymd_opt(2026, 12, 19).unwrap(),
        )
        .unwrap();
        assert!(summary.categories().is_empty());
        assert_eq!(
            warnings,
            vec![
                "提交时间：1 条记录无法解析，未计入昨日上传、今日上传和本月单月累计上传（BAD）"
                    .to_string()
            ]
        );

        // 空参考号写“空参考号”；超过 5 条时只列前 5 个；并列 Blank 与 Unparsed 不依赖行顺序。
        let many_uploads = SheetData::new(vec![
            header.clone(),
            row("U0", "", "坏日期0", 10),
            row("U1", "TIE", "", 20),
            row("U2", "TIE", "坏日期TIE", 20),
            row("U3", "B1", "坏日期1", 10),
            row("U4", "B2", "坏日期2", 10),
            row("U5", "B3", "坏日期3", 10),
            row("U6", "B4", "坏日期4", 10),
        ]);
        let current = CurrentUploads::from_sheets(&empty, &many_uploads).unwrap();
        let (_, _, warnings) = summaries(
            &sales,
            &empty,
            &many_uploads,
            &current,
            &invoices,
            NaiveDate::from_ymd_opt(2026, 12, 19).unwrap(),
        )
        .unwrap();
        assert_eq!(
            warnings,
            vec![
                "提交时间：6 条记录无法解析，未计入昨日上传、今日上传和本月单月累计上传（前5个：空参考号、B1、B2、B3、B4）"
                    .to_string()
            ]
        );
    }

    #[test]
    fn repeated_exports_count_once_per_uuid_and_status() {
        let text = |value: &str| Data::String(value.into());
        let sales = SheetData::new(vec![vec![text("财务大类"), text("补贴额"), text("数量")]]);
        let header = [
            "实时清分UUID",
            "状态",
            "补贴金额",
            "检索参考号",
            "发票号码",
            "更新时间",
        ];
        let at = |time: &str| Data::DateTimeIso(format!("2026-11-01T{time}"));
        let timed_row = |uuid: &str, status: &str, updated_at: Data| {
            vec![
                text(uuid),
                text(status),
                Data::Int(10),
                text(""),
                text(""),
                updated_at,
            ]
        };
        let row = |uuid: &str, status: &str| timed_row(uuid, status, Data::Empty);
        let uploads = SheetData::new(vec![
            header.iter().map(|name| text(name)).collect(),
            row("A", "待审核"),
            row("A", "待审核"),
            row("A", "审核失败"),
            row("", "待审核"),
            row("", "待审核"),
            // 重新提交后以`更新时间`最新的状态为准。
            timed_row("B", "待审核", at("09:00:00")),
            timed_row("B", "审核失败", at("10:00:00")),
        ]);
        let empty = SheetData::new(vec![header.iter().map(|name| text(name)).collect()]);
        let metrics = SummaryMetrics::calculate(&sales, &uploads, &empty).unwrap();
        // 空 UUID 无法判断重复，全部保留。
        assert_eq!(metrics.wait.app_cnt, 3);
        assert_eq!(metrics.wait.app_amt, Decimal::from(30));
        assert_eq!(metrics.fail.app_cnt, 2);
        assert_eq!(metrics.duplicate_uploads, 2);
        assert_eq!(
            metrics.duplicate_warning().as_deref(),
            Some(
                "已上传明细：2 条同一实时清分UUID的重复记录未计入，汇总金额和笔数按更新时间最新的状态统计"
            )
        );
    }

    #[test]
    fn failed_records_follow_the_same_uuid_dedup_as_metrics() {
        let text = |value: &str| Data::String(value.into());
        let header = [
            "状态",
            "发票号码",
            "实时清分UUID",
            "更新时间",
            "IMEI1",
            "IMEI2",
            "交易日期",
            "检索参考号",
            "描述",
            "发票金额",
            "购买方名称",
            "S/N码",
        ];
        let row = |uuid: &str, status: &str, time: &str| {
            let mut row = vec![
                text(status),
                text(""),
                text(uuid),
                Data::DateTimeIso(format!("2026-11-01T{time}")),
            ];
            row.resize(header.len(), text(""));
            row
        };
        let uploads = SheetData::new(vec![
            header.iter().map(|name| text(name)).collect(),
            row("X", "审核失败", "09:00:00"),
            row("X", "审核失败", "09:00:00"),
            // 失败后重新提交并通过：不再列入失败明细。
            row("Y", "审核失败", "09:00:00"),
            row("Y", "待审核", "10:00:00"),
        ]);
        let names = UniqueIndex::default();
        assert_eq!(
            DetailSection::failed_appliance(&uploads, &names)
                .unwrap()
                .rows()
                .len(),
            1
        );
        assert_eq!(
            DetailSection::failed_digital(&uploads)
                .unwrap()
                .rows()
                .len(),
            1
        );
    }

    #[test]
    fn zero_amount_ratios_are_zero() {
        let zero = MetricRow::default();
        let metrics = SummaryMetrics {
            occur: zero,
            paid: zero,
            unpaid: zero,
            pass: zero,
            wait: zero,
            fail: zero,
            unup: zero,
            duplicate_uploads: 0,
        };
        assert_eq!(metrics.duplicate_warning(), None);
        assert_eq!(div_pct(Decimal::ONE, Decimal::ZERO), 0.0);
        let (overall, unpaid_detail) = metrics.ratios();
        for (_, values) in overall.into_iter().chain(unpaid_detail) {
            assert_eq!(values, [0.0; 3]);
        }
    }

    #[test]
    fn anomaly_datasets_extract_orders_and_groups_sections() {
        // 按表头补齐空单元格。
        let sheet = |rows: &[&[&str]]| {
            let width = rows[0].len();
            SheetData::new(
                rows.iter()
                    .map(|row| {
                        let mut row: Vec<Data> =
                            row.iter().map(|v| Data::String((*v).into())).collect();
                        row.resize(width, Data::String(String::new()));
                        row
                    })
                    .collect(),
            )
        };
        let failed_tail = [
            "实时清分UUID",
            "更新时间",
            "交易日期",
            "检索参考号",
            "描述",
            "发票金额",
            "购买方名称",
            "S/N码",
        ];
        let app_header: Vec<&str> = ["状态", "发票号码"]
            .into_iter()
            .chain(failed_tail)
            .collect();
        let dig_header: Vec<&str> = ["状态", "IMEI1", "IMEI2", "发票号码"]
            .into_iter()
            .chain(failed_tail)
            .collect();
        let refund = sheet(&[
            &["核销商编", "交易参考号"],
            &["S1", "R_SINGLE"],
            &["S1", "R_DUP"],
            &["S1", "R_DUP"],
            &["S1", ""],
            &["OTHER", "R_DUP"],
        ]);
        let mut inputs = CommonInputs {
            sales: sheet(&[&["财务大类"]]),
            app_upload: sheet(&[
                &app_header,
                &["审核失败", "INV2"],
                &["已回款", "INV1"],
                &["审核失败", "INV1"],
                &["审核失败", "INV_NONE"],
            ]),
            dig_upload: sheet(&[
                &dig_header,
                &["审核失败", "EM1", "EM2"],
                &["审核通过", "EM3", "EM4"],
                &["审核失败", "EM5", "EM6"],
            ]),
            invoices: sheet(&[
                &[
                    "匹配单据号",
                    "数电发票号码",
                    "主要商品名称",
                    "开票时间",
                    "开票类型",
                    "购方名称",
                    "备注信息",
                    "开票状态",
                ],
                &["DOC2", "INV2", "美的空调"],
                &["DOC1", "INV1", "海尔冰箱"],
                &[""],
                &["DOC3"],
            ]),
            app_refund: refund,
            dig_refund: sheet(&[&["核销商编", "交易参考号"]]),
            smart_home_refund: None,
            app_store_code: "S1".into(),
            dig_store_code: "S1".into(),
        };
        let colors = AnomalyColors::from_rows([2, 3, 4, 5], [], [], [2, 3, 4, 5], [5]);
        let datasets = AnomalyDatasets::extract(&inputs, &colors).unwrap();
        assert_eq!(datasets.warning(), None);
        let column = |section: &DetailSection, col: usize| -> Vec<String> {
            section
                .rows()
                .iter()
                .map(|row| cell_to_string(&row[col]))
                .collect()
        };

        // 1. App failed sorted by product name (INV1 "海尔冰箱" < INV2 "美的空调" < empty)
        let [app, dig] = datasets.failed();
        assert_eq!(app.headers().len(), 8);
        assert!(!app.headers().iter().any(|header| header == "状态"));
        assert_eq!(column(app, 7), ["海尔冰箱", "美的空调", ""]);

        // 2. Dig failed extracts IMEI1 and IMEI2 in original order
        assert_eq!(&dig.headers()[7..], ["IMEI1", "IMEI2"]);
        assert_eq!(column(dig, 7), ["EM1", "EM5"]);
        assert_eq!(column(dig, 8), ["EM2", "EM6"]);

        // 3. Invoices sorted by doc_no ascending with empty last (DOC1 < DOC2 < empty)
        // 并按 §4.5.1 字段名映射列序（匹配单据号在第 8 列，下标 7）。
        let invoices = datasets.invoices();
        assert_eq!(invoices.headers().len(), 8);
        assert_eq!(invoices.headers()[7], "匹配单据号");
        assert_eq!(column(invoices, 7), ["DOC1", "DOC2", ""]);

        // 4. Refund grouped: duplicates first (R_DUP, R_DUP), singletons second (R_SINGLE), empty last
        let [(_, app_refund), (_, dig_refund)] = datasets.refunds() else {
            panic!("expected 2 refund sections without smart home");
        };
        assert!(!app_refund.is_highlighted(0));
        assert!(!app_refund.is_highlighted(1));
        assert!(app_refund.is_highlighted(2));
        assert!(!app_refund.is_highlighted(3));
        assert_eq!(app_refund.headers().len(), 24);
        assert_eq!(column(app_refund, 1), ["R_DUP", "R_DUP", "R_SINGLE", ""]);
        assert!(dig_refund.rows().is_empty());

        // 多处同时出错时，先报的错与改动前一致：回款缺列先于审核失败缺固定列，
        // 匹配单据号先于发票表头列数。
        let error = |inputs: &CommonInputs| AnomalyDatasets::extract(inputs, &colors).err();
        inputs.app_upload = sheet(&[
            &["状态", "发票号码", "实时清分UUID", "更新时间"],
            &["审核失败", "INV1"],
        ]);
        inputs.dig_refund = sheet(&[&["核销商编"]]);
        assert_eq!(
            error(&inputs).as_deref(),
            Some("回款明细数码.xlsx 缺少交易参考号")
        );
        inputs.dig_refund = sheet(&[&["核销商编", "交易参考号"]]);
        inputs.invoices = sheet(&[&["数电发票号码", "主要商品名称"]]);
        assert_eq!(error(&inputs).as_deref(), Some("发票明细缺少匹配单据号"));
    }

    #[test]
    fn build_invoice_name_index_filters_out_conflicting_names_and_warns() {
        use calamine::Data;
        let rows = vec![
            vec![
                Data::String("数电发票号码".into()),
                Data::String("主要商品名称".into()),
            ],
            vec![Data::String("INV1".into()), Data::String("商品A".into())],
            vec![Data::String("INV1".into()), Data::String("商品B".into())],
            vec![Data::String("INV2".into()), Data::String("商品C".into())],
            vec![Data::String("INV2".into()), Data::String("商品C".into())],
        ];
        let invoices = SheetData::new(rows);
        let index = build_invoice_name_index(&invoices).unwrap();
        assert_eq!(index.get("INV1"), None);
        assert_eq!(index.get("INV2"), Some(&"商品C".to_string()));
        assert_eq!(
            index.warning("发票商品名称索引").as_deref(),
            Some("发票商品名称索引：1 个键对应多条内容不同的记录，已按未命中处理（INV1）")
        );
    }

    /// 报表规则第4.7.1节：昨日是运行日前一天，累计上传是运行日所在月。跨月的昨日只进昨日。
    #[test]
    fn closing_uploads_split_yesterday_from_the_current_month() {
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
                text("数电发票号码"),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-11-01"),
                text("YDAY"),
                text(""),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-12-01"),
                text("TODAY"),
                text(""),
            ],
            vec![
                text("冰箱"),
                text("海尔"),
                text("1"),
                text("1"),
                text("已回款"),
                text("2026-11-01"),
                text("OLD"),
                text(""),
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
            row("U1", "YDAY", "2026-11-30 09:00:00", 10),
            row("U2", "TODAY", "2026-12-01 09:00:00", 20),
            row("U3", "OLD", "2026-11-29 09:00:00", 30),
            row("U4", "NONE", "2026-11-30 09:00:00", 40),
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
            NaiveDate::from_ymd_opt(2026, 12, 1).unwrap(),
        )
        .unwrap();
        let yuan = |amount: i64, count: i64| (Decimal::from(amount), count);
        let haier = summary.categories()[0].brands()[0].metrics();
        assert_eq!(haier.uploads(), [yuan(10, 1), yuan(20, 1)]);
        let missed = summary
            .categories()
            .iter()
            .find(|group| group.category().is_empty())
            .unwrap()
            .brands()[0]
            .metrics();
        assert_eq!(missed.uploads(), [yuan(40, 1), yuan(0, 0)]);
        let counted: i64 = summary
            .categories()
            .iter()
            .flat_map(|group| group.brands())
            .map(|brand| brand.metrics().uploads()[0].0 + brand.metrics().uploads()[1].0)
            .sum::<Decimal>()
            .to_i64()
            .unwrap();
        assert_eq!(counted, 70);
    }

    /// 报表规则第4.7节：发生额按单据日期汇总全部明细，含退货；状态列只计五种备注；无日期只进全年。
    #[test]
    fn closing_summary_splits_december_and_keeps_status_identity() {
        let sheet = |rows: &[&[&str]]| {
            let width = rows[0].len();
            SheetData::new(
                rows.iter()
                    .map(|row| {
                        let mut cells: Vec<_> = row
                            .iter()
                            .map(|value| Data::String((*value).into()))
                            .collect();
                        cells.resize(width, Data::String(String::new()));
                        cells
                    })
                    .collect(),
            )
        };
        let input = sheet(&[
            &["财务大类", "品牌", "补贴额", "数量", "备注", "单据日期"],
            &["冰箱", "海尔", "100", "1", "已回款", "2026-03-01"],
            &["冰箱", "海尔", "40", "1", "审核通过未回款", "2026-12-02"],
            &["冰箱", "海尔", "10", "1", "待审核", "2026-12-03"],
            &["冰箱", "海信", "20", "1", "审核失败", "2026-01-05"],
            &["冰箱", "海信", "5", "1", "未上传", ""],
            &["空调", "格力", "30", "1", "退货-原单", "2026-12-01"],
            &["彩电", "创维", "7", "1", "其他", "2026-06-01"],
            &["数码", "华为", "8", "1", "已回款", "2026-11-01"],
            &["数码", "小米", "2", "1", "未上传", "2026-12-01"],
        ]);
        let summary = ClosingSummary::from_sales(&input).unwrap();
        let names: Vec<_> = summary
            .categories()
            .iter()
            .map(|group| group.category())
            .collect();
        assert_eq!(names, ["冰箱", "彩电", "空调", "数码"]);
        let metrics = |category: &str, brand: &str| {
            summary
                .categories()
                .iter()
                .find(|group| group.category() == category)
                .unwrap()
                .brands()
                .iter()
                .find(|item| item.brand() == brand)
                .unwrap()
                .metrics()
        };
        let yuan = |amount: i64, count: i64| (Decimal::from(amount), count);
        assert_eq!(
            metrics("冰箱", "海尔").pairs(),
            [
                yuan(100, 1),
                yuan(50, 2),
                yuan(150, 3),
                yuan(100, 1),
                yuan(40, 1),
                yuan(10, 1),
                yuan(0, 0),
                yuan(0, 0),
                yuan(50, 2),
            ]
        );
        assert_eq!(
            metrics("冰箱", "海信").pairs(),
            [
                yuan(20, 1),
                yuan(0, 0),
                yuan(25, 2),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(20, 1),
                yuan(5, 1),
                yuan(25, 2),
            ]
        );
        // 其他备注计入 6 月发生额，不计入状态。
        assert_eq!(
            metrics("彩电", "创维").pairs(),
            [
                yuan(7, 1),
                yuan(0, 0),
                yuan(7, 1),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
            ]
        );
        // 12 月退货只计入 12 月发生额和全年，不计入回款或未回款。
        assert_eq!(
            metrics("空调", "格力").pairs(),
            [
                yuan(0, 0),
                yuan(30, 1),
                yuan(30, 1),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
            ]
        );
        let fridge = summary.categories()[0].totals();
        assert_eq!(fridge.pairs()[2], yuan(175, 5));
        assert_eq!(fridge.pairs()[8], yuan(75, 4));
        let digital = summary.categories()[3].totals();
        assert_eq!(
            digital.pairs(),
            [
                yuan(8, 1),
                yuan(2, 1),
                yuan(10, 2),
                yuan(8, 1),
                yuan(0, 0),
                yuan(0, 0),
                yuan(0, 0),
                yuan(2, 1),
                yuan(2, 1),
            ]
        );
    }

    #[test]
    fn anomaly_datasets_adds_smart_home_refund_section_filtering_both_store_codes() {
        let sheet = |rows: &[&[&str]]| {
            SheetData::new(
                rows.iter()
                    .map(|row| row.iter().map(|v| Data::String((*v).into())).collect())
                    .collect(),
            )
        };
        let inputs = CommonInputs {
            sales: sheet(&[&["财务大类", "品牌", "补贴额", "数量", "备注"]]),
            app_upload: sheet(&[&["状态", "发票号码", "实时清分UUID", "更新时间"]]),
            dig_upload: sheet(&[&["状态", "IMEI1", "IMEI2", "实时清分UUID", "更新时间"]]),
            invoices: sheet(&[&[
                "开票时间",
                "开票类型",
                "数电发票号码",
                "购方名称",
                "主要商品名称",
                "备注信息",
                "开票状态",
                "匹配单据号",
            ]]),
            app_refund: sheet(&[&["核销商编", "交易参考号"]]),
            dig_refund: sheet(&[&["核销商编", "交易参考号"]]),
            smart_home_refund: Some(sheet(&[
                &["核销商编", "交易参考号"],
                &["APP_STORE", "SH_REF_A"],
                &["DIG_STORE", "SH_REF_D"],
                &["OTHER", "SH_REF_X"],
            ])),
            app_store_code: "APP_STORE".into(),
            dig_store_code: "DIG_STORE".into(),
        };
        let colors = AnomalyColors::from_rows([], [], [2, 3, 4], [], []);
        let datasets = AnomalyDatasets::extract(&inputs, &colors).unwrap();
        assert_eq!(datasets.refunds().len(), 3);
        let (title, section) = &datasets.refunds()[2];
        assert_eq!(*title, "智能家居异常回款明细");
        let refs: Vec<_> = section
            .rows()
            .iter()
            .map(|r| cell_to_string(&r[1]))
            .collect();
        assert_eq!(refs, ["SH_REF_A", "SH_REF_D"]);
    }
}
