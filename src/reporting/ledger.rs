//! 家电、数码、智能家居台账（§6）：直接读取原始补贴明细，按商户筛选、按拨付批次分组后输出 26 列。
use std::collections::HashMap;
use std::path::Path;

use rust_xlsxwriter::Workbook;

use super::excel::{ReportError, ReportSheetBuilder};
use super::styles::StylePool;
use crate::io::xlsx_reader::RawCell;
use crate::jobs::refund::{self, REFUND_APPLIANCE, REFUND_DIGITAL, REFUND_SMART_HOME};
use crate::jobs::{
    self, Job, MERCHANT_APPLIANCE, MERCHANT_DIGITAL, PipelineContext, invoice, uploaded,
};
use crate::model::{ProcessError, Value};
use crate::utils::product::normalize_sales_brand;

struct Ledger {
    title: &'static str,
    sheet: &'static str,
    merchant: &'static str,
    merchant_field: &'static str,
    fields: [&'static str; 26],
    /// 输出字段的同义源字段；`None` 表示只读同名字段。
    synonyms: fn(&str) -> Option<&'static [&'static str]>,
    /// 与发票`数电发票号码`关联的台账字段（§6.1）。
    invoice_field: &'static str,
    /// 家电：发票金额、购买方名称先读源表，空值按发票补充（§6.2.2）；
    /// 数码：购买方名称只取发票（§6.3.2）。
    fill_invoice_details: bool,
}

const APPLIANCE: Ledger = Ledger {
    title: "2026年家电以旧换新活动商家交易数据台账（线下）",
    sheet: "家电台账",
    merchant: MERCHANT_APPLIANCE,
    merchant_field: "核销商编",
    fields: [
        "拨付批次",
        "发票状态",
        "品牌品类",
        "序号",
        "创建时间",
        "交易完成时间",
        "交易参考号",
        "商户订单号",
        "交易订单号",
        "销售企业名称",
        "核销商编",
        "其他支付",
        "销售金额",
        "实收销售金额",
        "补贴金额",
        "补贴比例",
        "SN码",
        "所在地区",
        "商品编码",
        "能耗等级",
        "编码品类",
        "商品名称",
        "发票金额",
        "发票号",
        "发票头/购买方名称",
        "ID",
    ],
    // 复用家电回款清洗的同义字段及歧义检查。
    synonyms: |field| REFUND_APPLIANCE.source_synonyms(field),
    invoice_field: "发票号",
    fill_invoice_details: true,
};

const DIGITAL: Ledger = Ledger {
    title: "2026年数码以旧换新活动商家交易数据台账（线下）",
    sheet: "数码台账",
    merchant: MERCHANT_DIGITAL,
    merchant_field: "商户编号",
    fields: [
        "拨付批次",
        "发票状态",
        "发票头/购买方名称",
        "序号",
        "提交时间",
        "商户订单号",
        "参考号",
        "销售企业名称",
        "门店名称/县域编码",
        "商户编号",
        "核销日期",
        "商品编码",
        "销售金额",
        "补贴金额",
        "补贴比例/补贴限额",
        "SN码",
        "原始SN码",
        "券号/数据唯一标识",
        "所在地区",
        "类别",
        "商品名称",
        "发票号码",
        "物流单号",
        "备注",
        "ID",
        "客户购买品类",
    ],
    // 只接受 §6.3.1 列出的旧源字段，避免过渡期批次误取其他列。
    synonyms: |field| {
        Some(match field {
            "销售企业名称" => &["销售企业名称", "销方名称"],
            "商户编号" => &["商户编号", "经销商编号"],
            "销售金额" => &["销售金额", "应收销售金额"],
            "补贴金额" => &["补贴金额", "补贴销售金额"],
            "类别" => &["类别", "品类"],
            "商品名称" => &["商品名称", "商品明细"],
            "券号/数据唯一标识" => &["券号/数据唯一标识", "券号"],
            _ => return None,
        })
    },
    invoice_field: "发票号码",
    fill_invoice_details: false,
};

/// §6.4：智能家居家电台账套用家电台账 26 列，同义字段复用智能家居回款清洗（如`参考号`/`类别`/`发票号码`）。
const SMART_HOME_APPLIANCE: Ledger = Ledger {
    title: "2026年智能家居家电以旧换新活动商家交易数据台账（线下）",
    sheet: "智能家居家电台账",
    merchant: MERCHANT_APPLIANCE,
    merchant_field: "核销商编",
    fields: APPLIANCE.fields,
    synonyms: |field| REFUND_SMART_HOME.source_synonyms(field),
    invoice_field: "发票号",
    fill_invoice_details: true,
};

/// §6.4：智能家居数码台账套用数码台账 26 列。
const SMART_HOME_DIGITAL: Ledger = Ledger {
    title: "2026年智能家居数码以旧换新活动商家交易数据台账（线下）",
    sheet: "智能家居数码台账",
    merchant: MERCHANT_DIGITAL,
    merchant_field: "商户编号",
    fields: DIGITAL.fields,
    synonyms: DIGITAL.synonyms,
    invoice_field: "发票号码",
    fill_invoice_details: false,
};

/// 一次台账阶段：绑定一个源目录，各份台账的源数据与发票索引都来自该目录。
pub(crate) struct LedgerBatch<'a> {
    input_dir: &'a Path,
    /// 清洗阶段已成功读取的原始发票记录与回款批次快照（避免重复读盘）。
    cached: Option<&'a PipelineContext>,
    /// 首次成功构建后复用。
    invoices: Option<InvoiceIndex>,
    /// 家电订单号 → 检索参考号索引（供家电台账与智能家居家电台账共用，避免重复读盘）。
    appliance_references: Option<HashMap<String, String>>,
}

impl<'a> LedgerBatch<'a> {
    #[cfg(test)]
    pub(crate) fn new(input_dir: &'a Path) -> Self {
        Self::new_with_context(input_dir, None)
    }

    pub(crate) fn new_with_context(
        input_dir: &'a Path,
        cached: Option<&'a PipelineContext>,
    ) -> Self {
        Self {
            input_dir,
            cached,
            invoices: None,
            appliance_references: None,
        }
    }

    pub(crate) fn generate_appliance(&mut self, output: &Path) -> Result<Vec<String>, String> {
        self.generate_sheets(&[&APPLIANCE], &REFUND_APPLIANCE, output)
    }

    pub(crate) fn generate_digital(&mut self, output: &Path) -> Result<Vec<String>, String> {
        self.generate_sheets(&[&DIGITAL], &REFUND_DIGITAL, output)
    }

    pub(crate) fn generate_smart_home(&mut self, output: &Path) -> Result<Vec<String>, String> {
        self.generate_sheets(
            &[&SMART_HOME_APPLIANCE, &SMART_HOME_DIGITAL],
            &REFUND_SMART_HOME,
            output,
        )
    }

    fn generate_sheets(
        &mut self,
        ledgers: &[&Ledger],
        source: &refund::RefundJob,
        output: &Path,
    ) -> Result<Vec<String>, String> {
        let cached_sheets = self
            .cached
            .and_then(|ctx| ctx.refund_sheets(source.category()));
        let mut sheet_rows = read_rows_for_ledgers(ledgers, source, self.input_dir, cached_sheets)
            .map_err(|e| e.to_string())?;
        for (ledger, rows) in ledgers.iter().zip(&mut sheet_rows) {
            if let Some(target) = ledger.fields.iter().position(|f| *f == "品牌品类") {
                let [name, category] = ["商品名称", "编码品类"].map(|f| position(ledger, f));
                for row in rows.iter_mut() {
                    row[target] =
                        brand_category(row[name].text_or_empty(), row[category].text_or_empty())
                            .map_or(Value::Empty, Value::Text);
                }
            }
            fill_references(ledger, rows, self.input_dir, &mut self.appliance_references)?;
        }
        // 到此处才读取发票；只缓存成功结果，失败时下一次调用重新尝试。
        let invoices = match &mut self.invoices {
            Some(index) => index,
            empty => empty.insert(
                match self.cached.and_then(PipelineContext::invoice_records) {
                    Some(records) => InvoiceIndex::from_records(records)?,
                    None => InvoiceIndex::load(self.input_dir)?,
                },
            ),
        };
        for (ledger, rows) in ledgers.iter().zip(&mut sheet_rows) {
            invoices.fill(ledger, rows);
        }
        write_workbook(ledgers, &sheet_rows, output)?;
        Ok(Vec::new())
    }
}

fn read_rows_for_ledgers(
    ledgers: &[&Ledger],
    source: &refund::RefundJob,
    input_dir: &Path,
    cached_sheets: Option<&[refund::CachedBatchSheet]>,
) -> Result<Vec<Vec<Vec<Value>>>, ProcessError> {
    let merchant_indices: Vec<usize> = ledgers
        .iter()
        .map(|ledger| position(ledger, ledger.merchant_field))
        .collect();
    let mut all_rows: Vec<Vec<Vec<Value>>> = vec![Vec::new(); ledgers.len()];
    source.for_each_batch_sheet(input_dir, cached_sheets, |sheet| {
        let structure = |detail: String| sheet.structure_error(detail);
        let find = |names: &[&str]| jobs::resolve_synonym_column(sheet.header(), names);
        let mut ledger_columns: Vec<(usize, Vec<Option<u32>>)> = Vec::with_capacity(ledgers.len());
        for (ledger, &merchant_index) in ledgers.iter().zip(&merchant_indices) {
            let mut columns = Vec::with_capacity(ledger.fields.len());
            for field in &ledger.fields {
                let names = (ledger.synonyms)(field).unwrap_or(std::slice::from_ref(field));
                let mut column = find(names).map_err(structure)?;
                if column.is_none() && *field == "交易完成时间" {
                    column = find(&["交易时间"]).map_err(structure)?;
                }
                columns.push(column);
            }
            let merchant_column = columns[merchant_index]
                .ok_or_else(|| structure(format!("缺少商户筛选字段 {}", ledger.merchant_field)))?;
            ledger_columns.push((merchant_column as usize, columns));
        }

        sheet.for_each_row(|row| {
            let row_num = row.row_num();
            for ((ledger, (merchant_column, columns)), rows) in
                ledgers.iter().zip(&ledger_columns).zip(&mut all_rows)
            {
                if !row.merchant_matches(*merchant_column as u32, ledger.merchant) {
                    continue;
                }
                let mut values = Vec::with_capacity(ledger.fields.len());
                for (field, column) in ledger.fields.iter().zip(columns) {
                    let value = match (*field, column) {
                        // 由发票补充，不读取源表同名列。
                        ("发票状态" | "品牌品类", _) => Value::Empty,
                        ("发票头/购买方名称", _) if !ledger.fill_invoice_details => {
                            Value::Empty
                        }
                        (_, Some(col)) => {
                            cell_value(field, &row.cell(*col), sheet.file(), sheet.name(), row_num)?
                        }
                        (_, None) => Value::Empty,
                    };
                    values.push(value);
                }
                rows.push(values);
            }
            Ok(())
        })
    })?;
    // §6.1：按拨付批次首次出现的顺序稳定分桶，批次内保持源顺序；序号读取源表并随记录保留。
    Ok(ledgers
        .iter()
        .zip(all_rows)
        .map(|(ledger, rows)| group_by_batch(ledger, rows))
        .collect())
}

fn group_by_batch(ledger: &Ledger, rows: Vec<Vec<Value>>) -> Vec<Vec<Value>> {
    let batch = position(ledger, "拨付批次");
    let mut batch_index: HashMap<String, usize> = HashMap::new();
    let mut buckets: Vec<Vec<Vec<Value>>> = Vec::new();
    for row in rows {
        let key = row[batch].text_or_empty().trim();
        let idx = if let Some(&idx) = batch_index.get(key) {
            idx
        } else {
            let idx = buckets.len();
            batch_index.insert(key.to_string(), idx);
            buckets.push(Vec::new());
            idx
        };
        buckets[idx].push(row);
    }
    buckets.into_iter().flatten().collect()
}

fn position(ledger: &Ledger, field: &str) -> usize {
    ledger
        .fields
        .iter()
        .position(|name| *name == field)
        .unwrap()
}

/// 无法按字段类型解析的值保留原文，不丢弃（如其他支付`-`、补贴限额文本）；
/// 文本/ID 列遇到精度丢失的浮点单元格时按数据异常终止，防止静默损坏单号与发票号。
fn cell_value(
    field: &str,
    cell: &RawCell,
    file: &str,
    sheet_name: &str,
    row: u32,
) -> Result<Value, ProcessError> {
    let original = || Value::Text(cell.to_string());
    match field {
        "创建时间" | "交易完成时间" | "提交时间" => {
            Ok(jobs::cell_datetime_or_text(cell).unwrap_or_else(|_| original()))
        }
        "核销日期" => Ok(
            match jobs::cell_datetime_or_text(cell).unwrap_or_else(|_| original()) {
                Value::DateTime(datetime) => Value::Date(datetime.date()),
                Value::Text(_) => jobs::cell_date_or_text(cell).unwrap_or_else(|_| original()),
                other => other,
            },
        ),
        "其他支付" | "销售金额" | "实收销售金额" | "补贴金额" | "发票金额" => {
            Ok(jobs::cell_amount(cell).map_or_else(|_| original(), jobs::amount_value))
        }
        "补贴比例" | "补贴比例/补贴限额" => Ok(refund::cell_ratio(cell).map_or_else(
            |_| original(),
            |ratio| ratio.map_or(Value::Empty, Value::Ratio),
        )),
        _ => match cell {
            RawCell::Error(_) | RawCell::DateTime(_) => Ok(original()),
            other => jobs::cell_text(other)
                .map(jobs::text_value)
                .map_err(|detail| {
                    jobs::data_error(file, sheet_name, row, field, cell.to_string(), detail)
                }),
        },
    }
}

/// §6.2.3 台账识别的家电品牌写法（原写法，预转小写），避免热循环重复分配。
const APPLIANCE_BRANDS: [(&str, &str); 28] = [
    ("海尔", "海尔"),
    ("卡萨帝", "卡萨帝"),
    ("统帅", "统帅"),
    ("Leader", "leader"),
    ("美的", "美的"),
    ("小天鹅", "小天鹅"),
    ("COLMO", "colmo"),
    ("华凌", "华凌"),
    ("东芝", "东芝"),
    ("海信", "海信"),
    ("Vidda", "vidda"),
    ("格力", "格力"),
    ("晶弘", "晶弘"),
    ("TCL", "tcl"),
    ("创维", "创维"),
    ("美菱", "美菱"),
    ("奥克斯", "奥克斯"),
    ("A.O.史密斯", "a.o.史密斯"),
    ("西门子", "西门子"),
    ("博世", "博世"),
    ("万家乐", "万家乐"),
    ("方太", "方太"),
    ("小鸭", "小鸭"),
    ("科龙", "科龙"),
    ("老板", "老板"),
    ("沁园", "沁园"),
    ("欧意", "欧意"),
    ("华为", "华为"),
];

/// §6.2.3 名称中无品牌时，仅按这些完整型号补充品牌。
const MODEL_BRANDS: [(&str, &str); 5] = [
    ("TNDD20-08AIDE", "小天鹅"),
    ("65A6Q", "海信"),
    ("85A6Q", "海信"),
    ("KFR-50GW/CX2S", "COLMO"),
    ("VL5R-PRO", "Vidda"),
];

/// 文本首或尾唯一出现的品牌写法（忽略大小写）；未出现或多个品牌时为 `None`。
fn edge_brand(text: &str) -> Option<(&'static str, &'static str)> {
    let lower = text.to_lowercase();
    let mut found = APPLIANCE_BRANDS
        .into_iter()
        .filter(|(_, brand_lower)| lower.starts_with(brand_lower) || lower.ends_with(brand_lower));
    match (found.next(), found.next()) {
        (Some(brand), None) => Some(brand),
        _ => None,
    }
}

/// 从品类文本首或尾剥离唯一出现的品牌写法（§6.2.3），避免与商品名称提取的品牌重复拼接。
fn strip_edge_brand<'a>(category: &'a str, brand: &'static str, brand_lower: &str) -> &'a str {
    let len = brand.len(); // 品牌写法为 ASCII 或汉字，小写不改变字节长度。
    if category.to_lowercase().starts_with(brand_lower) {
        category[len..].trim()
    } else {
        category[..category.len() - len].trim()
    }
}

/// §6.2.3：从商品名称与编码品类共同提取品牌和品类。编码品类为空时留空；品牌依次取自
/// 商品名称、编码品类首尾及完整型号，归并后拼接为`品牌品类`；无唯一品牌时只填品类。
fn brand_category(name: &str, code_category: &str) -> Option<String> {
    let code_category = code_category.trim();
    if code_category.is_empty() {
        return None;
    }
    let raw_category = code_category
        .split_once('-')
        .map_or(code_category, |(_, category)| category.trim());
    // 去掉发票式`*品类*`前缀，与发票商品名称清洗一致。
    let name = invoice::clean_product_name(name.trim());
    let name = name.trim();
    let category_brand = edge_brand(raw_category);
    let category = match category_brand {
        Some((brand, brand_lower)) => strip_edge_brand(raw_category, brand, brand_lower),
        None => raw_category,
    };
    let brand = edge_brand(name)
        .map(|(brand, _)| brand)
        .or_else(|| category_brand.map(|(brand, _)| brand))
        .or_else(|| {
            MODEL_BRANDS
                .iter()
                .find(|(model, _)| model.eq_ignore_ascii_case(name))
                .map(|(_, brand)| *brand)
        });
    let result = match brand {
        Some(brand) => format!("{}{category}", ledger_brand(brand)),
        None => category.to_string(),
    };
    (!result.is_empty()).then_some(result)
}

/// 台账专用归并写法，其余沿用销售用券财务归并；不改变其他报表口径。
fn ledger_brand(brand: &str) -> String {
    match brand {
        "A.O.史密斯" => "AO史密斯".to_string(),
        "Leader" => "海尔".to_string(),
        "Vidda" => "海信".to_string(),
        "东芝" => "美的".to_string(),
        other => normalize_sales_brand(other),
    }
}

fn is_blank(value: &Value) -> bool {
    match value {
        Value::Empty => true,
        Value::Text(text) => text.trim().is_empty(),
        _ => false,
    }
}

/// §6.2.4：家电`交易参考号`为空时按`商户订单号`取已上传数据的`检索参考号`；已有值不覆盖。
/// 没有空值时不读取已上传文件；首次加载后在同一 `LedgerBatch` 内复用。
fn fill_references(
    ledger: &Ledger,
    rows: &mut [Vec<Value>],
    input_dir: &Path,
    cache: &mut Option<HashMap<String, String>>,
) -> Result<(), String> {
    let Some(target) = ledger.fields.iter().position(|f| *f == "交易参考号") else {
        return Ok(());
    };
    if !rows.iter().any(|row| is_blank(&row[target])) {
        return Ok(());
    }
    let references = match cache {
        Some(references) => references,
        empty => empty
            .insert(uploaded::appliance_references_by_order(input_dir).map_err(|e| e.to_string())?),
    };
    let order = position(ledger, "商户订单号");
    for row in rows.iter_mut().filter(|row| is_blank(&row[target])) {
        if let Some(reference) = references.get(row[order].text_or_empty().trim()) {
            row[target] = Value::Text(reference.clone());
        }
    }
    Ok(())
}

/// 台账补充用的原始发票索引：去首尾空白的非空`数电发票号码` → 台账所需字段。
struct InvoiceIndex(HashMap<String, InvoiceDetails>);

struct InvoiceDetails {
    status: String,
    buyer_name: String,
    total_amount: Value,
}

impl InvoiceIndex {
    /// 读取并校验最新原始发票；非空号码重复时失败，不比较记录内容。
    fn load(input_dir: &Path) -> Result<Self, String> {
        let records = invoice::load_records(input_dir).map_err(|e| e.to_string())?;
        Self::from_records(&records)
    }

    fn from_records(records: &[invoice::InvoiceRecord]) -> Result<Self, String> {
        let mut by_number = HashMap::new();
        for record in records {
            let number = record.invoice_no().trim();
            if number.is_empty() {
                continue;
            }
            let details = InvoiceDetails {
                status: record.status().to_string(),
                buyer_name: record.buyer_name().to_string(),
                total_amount: record.total_amount().clone(),
            };
            if by_number.insert(number.to_string(), details).is_some() {
                return Err(format!("发票数电发票号码重复，无法唯一补充台账：{number}"));
            }
        }
        Ok(Self(by_number))
    }

    /// §6.1：开票状态为`已红冲`时填写发票状态；购买方名称、家电发票金额只补空值（§6.2.2、§6.3.2）。
    fn fill(&self, ledger: &Ledger, rows: &mut [Vec<Value>]) {
        let number = position(ledger, ledger.invoice_field);
        let status = position(ledger, "发票状态");
        let buyer = position(ledger, "发票头/购买方名称");
        let amount = ledger
            .fill_invoice_details
            .then(|| position(ledger, "发票金额"));
        for row in rows {
            let Value::Text(key) = &row[number] else {
                continue;
            };
            let Some(invoice) = self.0.get(key.trim()) else {
                continue;
            };
            if invoice.status.trim() == "已红冲" {
                row[status] = Value::Text("已红冲".to_string());
            }
            if is_blank(&row[buyer]) {
                row[buyer] = jobs::text_value(invoice.buyer_name.clone());
            }
            if let Some(amount) = amount
                && is_blank(&row[amount])
            {
                row[amount] = invoice.total_amount.clone();
            }
        }
    }
}

fn write_workbook(
    ledgers: &[&Ledger],
    sheet_rows: &[Vec<Vec<Value>>],
    output: &Path,
) -> Result<(), ReportError> {
    let styles = StylePool::default();
    let mut workbook = Workbook::new();
    for (ledger, rows) in ledgers.iter().zip(sheet_rows) {
        write_sheet(&mut workbook, &styles, ledger, rows)?;
    }
    workbook.save(output)?;
    Ok(())
}

fn write_sheet(
    workbook: &mut Workbook,
    styles: &StylePool,
    ledger: &Ledger,
    rows: &[Vec<Value>],
) -> Result<(), ReportError> {
    let mut sheet = ReportSheetBuilder::new(workbook, ledger.sheet, styles)?;
    let last_col = ledger.fields.len() as u16 - 1;
    sheet.ws.set_column_range_width(0, last_col, 18.0)?;
    sheet.ws.set_row_height(0, 30.0)?;
    sheet
        .ws
        .merge_range(0, 0, 0, last_col, ledger.title, &styles.title)?;
    sheet.cur_row = 1;
    sheet.write_headers(&ledger.fields)?;
    sheet.set_freeze_panes(2, 0)?;
    sheet.ws.autofilter(1, 0, 1 + rows.len() as u32, last_col)?;
    for (index, values) in rows.iter().enumerate() {
        let row = 2 + index as u32;
        for (col, value) in values.iter().enumerate() {
            let col = col as u16;
            let ws = &mut *sheet.ws;
            match value {
                Value::Empty => ws.write_blank(row, col, &styles.normal_cells.text_left)?,
                Value::Text(text) => {
                    ws.write_string_with_format(row, col, text, &styles.normal_cells.text_left)?
                }
                Value::Decimal(amount) => {
                    ws.write_with_format(row, col, *amount, &styles.normal_cells.money)?
                }
                Value::Integer(number) => {
                    ws.write_with_format(row, col, *number, &styles.int_count)?
                }
                Value::Ratio(ratio) => {
                    ws.write_with_format(row, col, *ratio, &styles.normal_cells.percent)?
                }
                Value::Date(date) => {
                    ws.write_with_format(row, col, date, &styles.normal_cells.date)?
                }
                Value::DateTime(datetime) => {
                    ws.write_with_format(row, col, datetime, &styles.normal_cells.datetime)?
                }
            };
        }
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use calamine::{Data, DataType, Reader};

    use super::*;
    use crate::test_support::unique_temp_path;

    type Sheet<'a> = (&'a str, &'a [&'a str], Vec<Vec<String>>);

    fn write_book(path: &Path, header_row: u32, sheets: &[Sheet]) {
        let mut book = Workbook::new();
        for (name, header, rows) in sheets {
            let ws = book.add_worksheet();
            ws.set_name(*name).unwrap();
            for (col, field) in header.iter().enumerate() {
                ws.write_string(header_row, col as u16, *field).unwrap();
            }
            for (index, row) in rows.iter().enumerate() {
                for (col, value) in row.iter().enumerate() {
                    ws.write_string(header_row + 1 + index as u32, col as u16, value)
                        .unwrap();
                }
            }
        }
        book.save(path).unwrap();
    }

    fn row(values: &[&str]) -> Vec<String> {
        values.iter().map(|v| v.to_string()).collect()
    }

    /// 发票源表：第6行为30列表头，只填写数电发票号码、购方名称、合计含税金额与开票状态。
    fn write_invoices(dir: &Path, name: &str, records: &[(&str, &str, &str, &str)]) {
        let rows = records
            .iter()
            .map(|(number, buyer, total, status)| {
                let mut values = vec![String::new(); invoice::SOURCE_HEADERS.len()];
                values[8] = number.to_string();
                values[9] = buyer.to_string();
                values[16] = total.to_string();
                values[27] = status.to_string();
                values
            })
            .collect();
        write_book(
            &dir.join(name),
            5,
            &[("发票", &invoice::SOURCE_HEADERS, rows)],
        );
    }

    /// 家电已上传源文件：第2行为标准表头，每张表只填写`(订单号, 检索参考号)`。
    fn write_uploads(path: &Path, sheets: &[(&str, &[(&str, &str)])]) {
        let header: Vec<&str> = uploaded::FRONT_HEADERS
            .iter()
            .copied()
            .chain(uploaded::APPLIANCE_TAIL.iter().map(|f| f.synonyms[0]))
            .collect();
        let sheets: Vec<(&str, Vec<Vec<String>>)> = sheets
            .iter()
            .map(|(name, records)| {
                let rows = records
                    .iter()
                    .map(|(order, reference)| {
                        let mut values = vec![String::new(); header.len()];
                        values[3] = order.to_string();
                        values[6] = reference.to_string();
                        values
                    })
                    .collect();
                (*name, rows)
            })
            .collect();
        let sheets: Vec<Sheet> = sheets
            .into_iter()
            .map(|(name, rows)| (name, header.as_slice(), rows))
            .collect();
        write_book(path, 1, &sheets);
    }

    fn read_output(path: &Path) -> (String, Vec<Vec<Data>>) {
        let mut book: calamine::Xlsx<_> = calamine::open_workbook(path).unwrap();
        let name = book.sheet_names()[0].clone();
        assert_eq!(book.sheet_names().len(), 1);
        // 标题合并 A1:Z1（26列）。
        let merges = book.merge_cells_by_sheet_name(&name).unwrap();
        assert_eq!(
            merges.iter().map(|d| (d.start, d.end)).collect::<Vec<_>>(),
            [((0, 0), (0, 25))]
        );
        let range = book.worksheet_range(&name).unwrap();
        (name, range.rows().map(<[Data]>::to_vec).collect())
    }

    fn text(cell: &Data) -> String {
        match cell {
            Data::String(text) => text.clone(),
            Data::Empty => String::new(),
            other => panic!("expected text, got {other:?}"),
        }
    }

    const OLD_APPLIANCE: [&str; 12] = [
        "序号",
        "拨付批次",
        "交易时间",
        "商户订单号",
        "销方名称",
        " 商户编号 ",
        "应收销售金额",
        "补贴金额",
        "发票号",
        "交易参考号",
        "编码品类",
        "商品名称",
    ];
    const NEW_APPLIANCE: [&str; 12] = [
        "序号",
        "拨付批次",
        "创建时间",
        "交易时间",
        "交易完成时间",
        "商户订单号",
        "核销商编",
        "销售金额",
        "补贴金额",
        "发票金额",
        "发票号",
        "发票头/购买方名称",
    ];

    #[test]
    fn appliance_ledger_filters_maps_headers_and_fills_invoices_without_overwriting() {
        let dir = unique_temp_path("ledger-appliance");
        std::fs::create_dir_all(&dir).unwrap();
        let m = MERCHANT_APPLIANCE;
        write_book(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            0,
            &[
                (
                    "第一批",
                    &OLD_APPLIANCE,
                    vec![
                        row(&[
                            "1-03",
                            "B1",
                            "2026-01-01 10:00:00",
                            "O1",
                            "企业甲",
                            m,
                            "100",
                            "15",
                            "INV1",
                            "0012",
                            "A03-洗衣机",
                            "卡萨帝洗衣机C1",
                        ]),
                        row(&["1-04", "B1", "", "OX", "", "OTHER", "1", "1", "INV1", ""]),
                        row(&[
                            "2-006",
                            "B1",
                            "",
                            "O1",
                            "",
                            m,
                            "100",
                            "15",
                            "INV1",
                            "",
                            "A04-空调",
                            "格兰仕空调",
                        ]),
                    ],
                ),
                ("汇总", &["核销商编"], vec![row(&[m])]),
                (
                    "第七批",
                    &NEW_APPLIANCE,
                    vec![
                        row(&[
                            "7-01",
                            "B7",
                            "7.19-8.4",
                            "2026-01-01 00:00:00",
                            "2026-02-02 08:00:00",
                            "O2",
                            m,
                            "200",
                            "-30",
                            "199",
                            "INV2",
                            "已有买方",
                        ]),
                        row(&["", "B7", "", "", "", "O3", m, "1", "1", "", "MISS", ""]),
                        row(&["7-01", "B7", "", "", "", "O4", m, "1", "1", "", "", ""]),
                    ],
                ),
            ],
        );
        write_invoices(
            &dir,
            "发票_20260101.xlsx",
            &[("INV1", "旧文件买方", "1", ""), ("INV2", "", "", "已红冲")],
        );
        write_invoices(
            &dir,
            "发票_20260201.xlsx",
            &[
                ("INV1", "买方一", "100.5", "已红冲"),
                ("INV2", "买方二", "300", "开票完成"),
                ("", "空号", "9", "已红冲"),
            ],
        );
        write_uploads(&dir.join("MER_89813015722APT1_1.xlsx"), &[("上传", &[])]);
        let output = dir.join("家电台账.xlsx");
        LedgerBatch::new(&dir).generate_appliance(&output).unwrap();

        let (name, rows) = read_output(&output);
        assert_eq!(name, "家电台账");
        assert_eq!(text(&rows[0][0]), APPLIANCE.title);
        assert_eq!(
            rows[1].iter().map(text).collect::<Vec<_>>(),
            APPLIANCE.fields
        );
        let col = |field| position(&APPLIANCE, field);
        let data = &rows[2..];
        // 源顺序、重复记录及负金额保留；其他商户及汇总表排除。
        assert_eq!(
            data.iter()
                .map(|r| text(&r[col("商户订单号")]))
                .collect::<Vec<_>>(),
            ["O1", "O1", "O2", "O3", "O4"]
        );
        assert_eq!(
            data.iter()
                .map(|r| text(&r[col("序号")]))
                .collect::<Vec<_>>(),
            // 源序号原样保留：非连续、前导零、重复；空单元格留空。
            ["1-03", "2-006", "7-01", "", "7-01"]
        );
        assert_eq!(data[2][col("补贴金额")], Data::Float(-30.0));
        assert_eq!(data[0][col("销售金额")], Data::Float(100.0));
        assert_eq!(text(&data[0][col("销售企业名称")]), "企业甲");
        assert_eq!(text(&data[0][col("核销商编")]), m);
        assert_eq!(text(&data[0][col("交易参考号")]), "0012");
        // 品牌品类由商品名称与编码品类共同提取；无唯一品牌只填品类；无编码品类留空。
        assert_eq!(text(&data[0][col("品牌品类")]), "海尔洗衣机");
        assert_eq!(text(&data[1][col("品牌品类")]), "空调");
        assert_eq!(data[2][col("品牌品类")], Data::Empty);
        // 旧表交易时间映射为交易完成时间；新表优先同名字段；创建时间缺失或非日期文本原样。
        assert!(matches!(data[0][col("交易完成时间")], Data::DateTime(_)));
        assert_eq!(
            data[0][col("交易完成时间")]
                .as_datetime()
                .unwrap()
                .to_string(),
            "2026-01-01 10:00:00"
        );
        assert_eq!(
            data[2][col("交易完成时间")]
                .as_datetime()
                .unwrap()
                .to_string(),
            "2026-02-02 08:00:00"
        );
        assert_eq!(data[0][col("创建时间")], Data::Empty);
        assert_eq!(text(&data[2][col("创建时间")]), "7.19-8.4");
        // 发票按最新文件逐列补空，已有值不覆盖，未匹配及空号码留空。
        assert_eq!(data[0][col("发票金额")], Data::Float(100.5));
        assert_eq!(text(&data[0][col("发票头/购买方名称")]), "买方一");
        assert_eq!(data[2][col("发票金额")], Data::Float(199.0));
        assert_eq!(text(&data[2][col("发票头/购买方名称")]), "已有买方");
        for unmatched in &data[3..] {
            assert_eq!(unmatched[col("发票金额")], Data::Empty);
            assert_eq!(unmatched[col("发票头/购买方名称")], Data::Empty);
        }
        // 仅最新发票文件中开票状态为已红冲的号码填写发票状态。
        assert_eq!(
            data.iter()
                .map(|r| text(&r[col("发票状态")]))
                .collect::<Vec<_>>(),
            ["已红冲", "已红冲", "", "", ""]
        );

        write_invoices(
            &dir,
            "发票_20260301.xlsx",
            &[("INV1", "甲", "1", ""), ("INV1", "乙", "2", "")],
        );
        let error = LedgerBatch::new(&dir)
            .generate_appliance(&output)
            .unwrap_err();
        assert!(error.contains("重复") && error.contains("INV1"), "{error}");
        std::fs::remove_file(dir.join("发票_20260301.xlsx")).unwrap();
        std::fs::remove_file(dir.join("发票_20260201.xlsx")).unwrap();
        std::fs::remove_file(dir.join("发票_20260101.xlsx")).unwrap();
        assert!(
            LedgerBatch::new(&dir)
                .generate_appliance(&output)
                .unwrap_err()
                .contains("发票_yyyymmdd")
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    /// §6.2.4：空交易参考号按商户订单号取已上传检索参考号，跨文件、跨工作表匹配；已有值不覆盖。
    #[test]
    fn appliance_ledger_fills_blank_reference_from_uploads_by_order() {
        let dir = unique_temp_path("ledger-reference");
        std::fs::create_dir_all(&dir).unwrap();
        let m = MERCHANT_APPLIANCE;
        let header = ["拨付批次", "核销商编", "商户订单号", "交易参考号"];
        let source = dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_book(
            &source,
            0,
            &[(
                "批次",
                &header,
                vec![
                    row(&["B1", m, "O1", ""]),
                    row(&["B1", m, "O2", "KEEP"]),
                    row(&["B1", m, "", ""]),
                    row(&["B1", m, "O3", ""]),
                    row(&["B1", m, "O4", ""]),
                    row(&["B1", m, " O5 ", ""]),
                ],
            )],
        );
        write_invoices(&dir, "发票_20260201.xlsx", &[]);
        write_uploads(
            &dir.join("MER_89813015722APT1_1.xlsx"),
            &[(
                "一",
                &[("O1", "012345"), ("O2", "R2"), ("", "RX"), ("O4", "")],
            )],
        );
        write_uploads(
            &dir.join("MER_89813015722APT1_2.xlsx"),
            &[("一", &[]), ("二", &[("O5", "R5")])],
        );
        let output = dir.join("家电台账.xlsx");
        LedgerBatch::new(&dir).generate_appliance(&output).unwrap();
        let col = position(&APPLIANCE, "交易参考号");
        let references = |output: &Path| {
            read_output(output).1[2..]
                .iter()
                .map(|r| r[col].clone())
                .collect::<Vec<_>>()
        };
        let s = |v: &str| Data::String(v.to_string());
        // 文本保留前导零；已有值、空订单号、未匹配、空参考号均不补。
        assert_eq!(
            references(&output),
            [
                s("012345"),
                s("KEEP"),
                Data::Empty,
                Data::Empty,
                Data::Empty,
                s("R5")
            ]
        );

        // 需要补空但缺少已上传文件：台账失败。
        std::fs::remove_file(dir.join("MER_89813015722APT1_1.xlsx")).unwrap();
        std::fs::remove_file(dir.join("MER_89813015722APT1_2.xlsx")).unwrap();
        let error = LedgerBatch::new(&dir)
            .generate_appliance(&output)
            .unwrap_err();
        assert!(error.contains("MER_89813015722APT1_"), "{error}");

        // 没有空参考号时不读取已上传文件。
        write_book(
            &source,
            0,
            &[("批次", &header, vec![row(&["B1", m, "O1", "R1"])])],
        );
        LedgerBatch::new(&dir).generate_appliance(&output).unwrap();
        assert_eq!(references(&output), [s("R1")]);
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn digital_ledger_leaves_missing_transition_columns_blank_and_numbers_across_sheets() {
        let dir = unique_temp_path("ledger-digital");
        std::fs::create_dir_all(&dir).unwrap();
        let m = MERCHANT_DIGITAL;
        let old_header = [
            "拨付批次",
            "交易时间",
            "参考号",
            "商户订单号",
            "销方名称",
            "经销商编号",
            "应收销售金额",
            "补贴销售金额",
            "品类",
            "商品明细",
            "券号_旧",
            "发票号码",
        ];
        let new_header = [
            "序号",
            "拨付批次",
            "提交时间",
            "商户订单号",
            "商户编号",
            "核销日期",
            "销售金额",
            "补贴金额",
            "补贴比例/补贴限额",
            "券号",
            "类别",
            "ID",
        ];
        let old_rows = (1..=98)
            .map(|n| {
                row(&[
                    "旧",
                    "2026-01-01 10:00:00",
                    "R",
                    &format!("O{n}"),
                    "企业",
                    m,
                    "10",
                    "1",
                    "手机",
                    "商品",
                    "X",
                    "INV",
                ])
            })
            .collect();
        let new_rows = vec![
            row(&[
                "9-01",
                "新",
                "2026-08-01 14:00:00",
                "N1",
                m,
                "2026-07-02",
                "100",
                "15",
                "0.15",
                "Q1",
                "平板",
                "ID1",
            ]),
            row(&[
                "9-03", "新", "", "N2", m, "", "100", "500", "500元", "Q2", "", "",
            ]),
            row(&["", "新", "", "N3", m, "", "", "", "", "", "", ""]),
        ];
        write_book(
            &dir.join("2026年数码补贴明细已经回款下发.xlsx"),
            0,
            &[
                ("过渡期", &old_header, old_rows),
                ("第九批", &new_header, new_rows),
            ],
        );
        write_invoices(
            &dir,
            "发票_20260201.xlsx",
            &[("INV", "购方甲", "", "已红冲")],
        );
        let output = dir.join("数码台账.xlsx");
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();

        let (name, rows) = read_output(&output);
        assert_eq!(name, "数码台账");
        assert_eq!(text(&rows[0][0]), DIGITAL.title);
        assert_eq!(rows[1].iter().map(text).collect::<Vec<_>>(), DIGITAL.fields);
        let col = |field| position(&DIGITAL, field);
        let data = &rows[2..];
        assert_eq!(data.len(), 101);
        // 源序号随记录读取：旧表缺列留空，新表原样保留，空单元格留空，不补号。
        assert_eq!(
            data[97..]
                .iter()
                .map(|r| text(&r[col("序号")]))
                .collect::<Vec<_>>(),
            ["", "9-01", "9-03", ""]
        );
        let missing = [
            "序号",
            "提交时间",
            "门店名称/县域编码",
            "核销日期",
            "补贴比例/补贴限额",
            "原始SN码",
            "券号/数据唯一标识",
            "物流单号",
            "ID",
            "客户购买品类",
        ];
        for field in missing {
            assert_eq!(data[0][col(field)], Data::Empty, "{field}");
        }
        assert_eq!(text(&data[0][col("销售企业名称")]), "企业");
        assert_eq!(text(&data[0][col("商户编号")]), m);
        assert_eq!(text(&data[0][col("类别")]), "手机");
        assert_eq!(text(&data[0][col("商品名称")]), "商品");
        assert_eq!(text(&data[0][col("参考号")]), "R");
        assert_eq!(data[0][col("补贴金额")], Data::Float(1.0));
        let first_new = &data[98];
        assert!(matches!(first_new[col("提交时间")], Data::DateTime(_)));
        assert_eq!(
            first_new[col("核销日期")].as_date().unwrap().to_string(),
            "2026-07-02"
        );
        assert_eq!(first_new[col("补贴比例/补贴限额")], Data::Float(0.15));
        assert_eq!(text(&first_new[col("券号/数据唯一标识")]), "Q1");
        assert_eq!(text(&data[99][col("补贴比例/补贴限额")]), "500元");
        assert_eq!(data[100][col("销售金额")], Data::Empty);
        // 按发票号码关联开票状态；不补充发票金额等其他字段。
        assert_eq!(text(&data[0][col("发票状态")]), "已红冲");
        assert_eq!(data[98][col("发票状态")], Data::Empty);
        // 购买方名称只来自发票：按发票号码匹配，空号码留空。
        assert_eq!(text(&data[0][col("发票头/购买方名称")]), "购方甲");
        assert_eq!(data[98][col("发票头/购买方名称")], Data::Empty);
        std::fs::remove_file(dir.join("发票_20260201.xlsx")).unwrap();
        assert!(
            LedgerBatch::new(&dir)
                .generate_digital(&output)
                .unwrap_err()
                .contains("发票_yyyymmdd")
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn ledger_groups_by_first_seen_batch_and_keeps_serials_when_batches_append() {
        let dir = unique_temp_path("ledger-batches");
        std::fs::create_dir_all(&dir).unwrap();
        let m = MERCHANT_DIGITAL;
        let header = ["拨付批次", "商户编号", "商户订单号", "序号"];
        // 同一批次分散在两张表；序号重复（O3、O6 均为 0-01）。
        let first = vec![
            row(&["B2", m, "O1", "2-01"]),
            row(&[" B1 ", m, "O2", "1-01"]),
            row(&["", m, "O3", "0-01"]),
            row(&["B2", m, "O4", "2-02"]),
        ];
        let mut second = vec![row(&["B1", m, "O5", "1-02"]), row(&["", m, "O6", "0-01"])];
        second.extend((7..=102).map(|n| row(&["B2", m, &format!("O{n}"), &format!("2-{n:03}")])));
        let source = dir.join("2026年数码补贴明细已经回款下发.xlsx");
        write_book(
            &source,
            0,
            &[
                ("一", &header, first.clone()),
                ("二", &header, second.clone()),
            ],
        );
        write_invoices(&dir, "发票_20260201.xlsx", &[]);
        let output = dir.join("数码台账.xlsx");
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();

        let col = |field| position(&DIGITAL, field);
        let before = read_output(&output).1[2..].to_vec();
        let orders = |rows: &[Vec<Data>]| {
            rows.iter()
                .map(|r| text(&r[col("商户订单号")]))
                .collect::<Vec<_>>()
        };
        let pairs = |rows: &[Vec<Data>]| {
            rows.iter()
                .map(|r| (text(&r[col("商户订单号")]), text(&r[col("序号")])))
                .collect::<Vec<_>>()
        };
        let source_pairs = |sheets: &[&Vec<Vec<String>>]| {
            sheets
                .iter()
                .flat_map(|rows| rows.iter().map(|r| (r[2].clone(), r[3].clone())))
                .collect::<HashMap<_, _>>()
        };
        // 按首次出现顺序 B2、B1、空批次分组，不按名称排序；批次内保持源表及源行顺序。
        let mut expected = vec!["O1".to_string(), "O4".to_string()];
        expected.extend((7..=102).map(|n| format!("O{n}")));
        expected.extend(["O2", "O5", "O3", "O6"].map(String::from));
        assert_eq!(orders(&before), expected);
        // 序号随所属记录移动，分组不串号、不重新编号。
        let expected_pairs = source_pairs(&[&first, &second]);
        for (order, serial) in pairs(&before) {
            assert_eq!(serial, expected_pairs[&order], "{order}");
        }
        assert_eq!(
            pairs(&before[..2]),
            [("O1".into(), "2-01".into()), ("O4".into(), "2-02".into())]
        );

        // 源数据末尾追加新批次：原记录顺序、序号、内容不变，新记录接在末尾。
        second.extend([
            row(&["B3", m, "O103", "3-01"]),
            row(&["B3", m, "O104", "3-01"]),
        ]);
        write_book(
            &source,
            0,
            &[("一", &header, first), ("二", &header, second)],
        );
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();
        let after = read_output(&output).1[2..].to_vec();
        assert_eq!(after[..102], before[..]);
        assert_eq!(
            pairs(&after[102..]),
            [
                ("O103".into(), "3-01".into()),
                ("O104".into(), "3-01".into())
            ]
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    /// 表头不在第1行时按回款清洗的同一规则定位，表头行本身不作为明细。
    #[test]
    fn ledger_reads_below_located_header_row() {
        let dir = unique_temp_path("ledger-header-row");
        std::fs::create_dir_all(&dir).unwrap();
        let m = MERCHANT_DIGITAL;
        write_book(
            &dir.join("2026年数码补贴明细已经回款下发.xlsx"),
            1,
            &[(
                "批次",
                &["序号", "拨付批次", "商户编号", "商户订单号"],
                vec![
                    row(&["9", "B1", m, "O1"]),
                    row(&["10", "B1", "OTHER", "O2"]),
                ],
            )],
        );
        write_invoices(&dir, "发票_20260201.xlsx", &[]);
        let output = dir.join("数码台账.xlsx");
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();
        let rows = read_output(&output).1;
        assert_eq!(rows.len(), 3);
        let col = |field| position(&DIGITAL, field);
        assert_eq!(text(&rows[2][col("商户订单号")]), "O1");
        assert_eq!(text(&rows[2][col("序号")]), "9");

        // 数值型源序号按现有文本转换写为完整整数文本。
        let mut book = Workbook::new();
        let ws = book.add_worksheet();
        for (col, field) in ["序号", "拨付批次", "商户编号", "商户订单号"]
            .iter()
            .enumerate()
        {
            ws.write_string(0, col as u16, *field).unwrap();
        }
        ws.write_number(1, 0, 12.0).unwrap();
        for (col, value) in ["B1", m, "O1"].iter().enumerate() {
            ws.write_string(1, col as u16 + 1, *value).unwrap();
        }
        book.save(dir.join("2026年数码补贴明细已经回款下发.xlsx"))
            .unwrap();
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();
        assert_eq!(text(&read_output(&output).1[2][col("序号")]), "12");
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn ledgers_share_a_successful_invoice_index_and_retry_a_failed_one() {
        let dir = unique_temp_path("ledger-shared-invoices");
        std::fs::create_dir_all(&dir).unwrap();
        for (name, field) in [
            ("2026年家电类以旧换新补贴明细已经回款下发.xlsx", "核销商编"),
            ("2026年数码补贴明细已经回款下发.xlsx", "商户编号"),
        ] {
            write_book(&dir.join(name), 0, &[("批次", &[field], Vec::new())]);
        }
        let output = dir.join("out.xlsx");
        let mut batch = LedgerBatch::new(&dir);

        // 缺少发票：即使本店零行也失败，且不缓存。
        let error = batch.generate_appliance(&output).unwrap_err();
        assert!(error.contains("发票_yyyymmdd.xlsx"), "{error}");

        write_invoices(&dir, "发票_20261001.xlsx", &[]);
        batch.generate_appliance(&output).unwrap();
        // 源文件移走后仍能生成，说明第二份台账没有重新读取发票。
        std::fs::remove_file(dir.join("发票_20261001.xlsx")).unwrap();
        batch.generate_digital(&output).unwrap();
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn brand_category_combines_name_and_code_category() {
        let cases = [
            // 品牌在名称首、尾；`*品类*`前缀；大小写不敏感。
            ("格力空调KFR-35GW", "A04-空调", "格力空调"),
            ("XQG100-606H海尔", "A03-洗衣机", "海尔洗衣机"),
            ("*空调*美的空调 KFR-35GW/N8WF1", "A04-空调", "美的空调"),
            ("leader洗衣机", "A03-洗衣机", "海尔洗衣机"),
            // 归并。
            ("卡萨帝洗衣机", "A03-洗衣机", "海尔洗衣机"),
            ("统帅冰箱", "A02-电冰箱", "海尔电冰箱"),
            ("A.O.史密斯热水器", "A06-热水器", "AO史密斯热水器"),
            ("Vidda电视", "A01-电视机", "海信电视机"),
            ("华凌KFR-35GW", "A04-空调", "美的空调"),
            ("东芝冰箱", "A02-电冰箱", "美的电冰箱"),
            ("小天鹅洗衣机", "A03-洗衣机", "美的洗衣机"),
            ("COLMOKFR-35GW", "A04-空调", "美的空调"),
            // 5 个完整型号；相似型号不推断。
            ("TNDD20-08AIDE", "A03-洗衣机", "美的洗衣机"),
            ("65A6Q", "A01-电视机", "海信电视机"),
            ("85A6Q", "A01-电视机", "海信电视机"),
            ("KFR-50GW/CX2S", "A04-空调", "美的空调"),
            ("VL5R-PRO", "A01-电视机", "海信电视机"),
            // 完整型号忽略大小写（§6.2.3 第 3 项）。
            ("65a6q", "A01-电视机", "海信电视机"),
            ("vl5r-pro", "A01-电视机", "海信电视机"),
            ("65A6Q-PRO", "A01-电视机", "电视机"),
            // 品牌出现在编码品类中，或同时出现在商品名称与编码品类中均不得重复拼接。
            ("XQB100", "A03-小天鹅洗衣机", "美的洗衣机"),
            ("小天鹅洗衣机XQB100", "A03-小天鹅洗衣机", "美的洗衣机"),
            ("海尔洗衣机XQG100", "A03-海尔洗衣机", "海尔洗衣机"),
            // 无唯一品牌只填品类；编码品类无`-`时取整格。
            ("小鸭洗衣机XQB120-TD15EVB", "A03-洗衣机", "小鸭洗衣机"),
            ("科龙空调KFR-72LW/LX1-X1A", "A04-空调", "科龙空调"),
            (
                "老板吸油烟机CXW-260-8359S",
                "JZ79-智能吸油烟机",
                "老板智能吸油烟机",
            ),
            (
                "沁园净水机UR-Q3631",
                "JZ94-智能饮水和净水机",
                "沁园智能饮水和净水机",
            ),
            (
                "欧意智能吸油烟机CXW-300-D363BT",
                "JZ79-智能吸油烟机",
                "欧意智能吸油烟机",
            ),
            (
                "华为电视 华为智慧屏 S7 Pro 75英寸",
                "A01-电视机",
                "华为电视机",
            ),
            ("晶弘冰箱BCD-450", "A02-电冰箱", "格力电冰箱"),
            ("格兰仕洗衣机XQB120", "A03-洗衣机", "洗衣机"),
            ("海尔洗衣机美的", "A03-洗衣机", "洗衣机"),
            ("方太BCD-508W-W", "A02-电冰箱", "方太电冰箱"),
            ("海信电视", "电视机", "海信电视机"),
        ];
        for (name, category, expected) in cases {
            assert_eq!(
                brand_category(name, category).as_deref(),
                Some(expected),
                "{name} / {category}"
            );
        }
        assert_eq!(brand_category("海尔洗衣机", " "), None);
        assert_eq!(brand_category("无品牌", "A03-"), None);
    }

    #[test]
    fn ledger_rejects_precision_lost_float_identifier() {
        let error = cell_value(
            "发票号",
            &RawCell::Float(2.613e19),
            "source.xlsx",
            "批次1",
            3,
        )
        .unwrap_err()
        .to_string();
        assert!(error.contains("超出精度范围"), "{error}");
    }

    #[test]
    fn empty_selection_still_writes_title_and_header_and_missing_merchant_field_fails() {
        let dir = unique_temp_path("ledger-empty");
        std::fs::create_dir_all(&dir).unwrap();
        let source = dir.join("2026年数码补贴明细已经回款下发.xlsx");
        write_book(
            &source,
            0,
            &[("批次", &["商户编号"], vec![row(&["OTHER"])])],
        );
        write_invoices(&dir, "发票_20260201.xlsx", &[]);
        let output = dir.join("数码台账.xlsx");
        LedgerBatch::new(&dir).generate_digital(&output).unwrap();
        assert_eq!(read_output(&output).1.len(), 2);

        write_book(
            &source,
            0,
            &[("批次", &["核销商编"], vec![row(&[MERCHANT_DIGITAL])])],
        );
        let error = LedgerBatch::new(&dir)
            .generate_digital(&output)
            .unwrap_err();
        assert!(error.contains("缺少商户筛选字段"), "{error}");

        // 同一字段的两个同义表头同时出现：结构异常，不任取一列。
        write_book(
            &source,
            0,
            &[(
                "批次",
                &["拨付批次", "商户编号", "经销商编号"],
                vec![row(&["B1", MERCHANT_DIGITAL, MERCHANT_DIGITAL])],
            )],
        );
        let error = LedgerBatch::new(&dir)
            .generate_digital(&output)
            .unwrap_err();
        assert!(error.contains("多个匹配"), "{error}");
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn smart_home_ledger_writes_dual_sheets_with_appliance_and_digital_schemas() {
        let dir = unique_temp_path("ledger-smart-home");
        std::fs::create_dir_all(&dir).unwrap();
        let headers = [
            "端口情况",
            "拨付批次",
            "提交时间",
            "商户订单号",
            "参考号",
            "销售企业名称",
            "门店名称/县域编码",
            "商户编号",
            "核销日期",
            "商品编码",
            "销售金额",
            "补贴金额",
            "补贴比例/补贴限额",
            "SN码",
            "原始SN码",
            "券号",
            "所在地区",
            "类别",
            "商品名称",
            "发票号码",
            "物流单号",
            "备注",
            "ID",
            "客户购买品类",
        ];
        write_book(
            &dir.join("2026智能家居.xlsx"),
            0,
            &[
                (
                    "第一批",
                    &headers,
                    vec![
                        row(&[
                            "2026智能家居",
                            "SH-B1",
                            "2026-09-29 17:06:14",
                            "ORD-APP-1",
                            "REF-APP-1",
                            "北国商城",
                            "130104-桥西区",
                            MERCHANT_APPLIANCE,
                            "20260901",
                            "6937241126982",
                            "1699",
                            "254.85",
                            "0.15",
                            "|SN-APP",
                            "SN-APP",
                            "Q-APP",
                            "智能家居-石家庄",
                            "JZ94-智能饮水和净水机",
                            "卡萨帝净水CKC1200",
                            "INV-APP-1",
                            "",
                            "",
                            "ID-APP-1",
                            "净水",
                        ]),
                        // 参考号为空，验证 §6.2.4 从家电已上传补空。
                        row(&[
                            "2026智能家居",
                            "SH-B1",
                            "2026-09-29 17:06:20",
                            "ORD-APP-2",
                            "",
                            "北国商城",
                            "130104-桥西区",
                            MERCHANT_APPLIANCE,
                            "20260902",
                            "6913356002793",
                            "1950",
                            "292.5",
                            "0.15",
                            "|SN-APP2",
                            "SN-APP2",
                            "Q-APP2",
                            "智能家居-石家庄",
                            "JZ93-智能燃气灶",
                            "老板燃气灶",
                            "INV-APP-2",
                            "",
                            "",
                            "ID-APP-2",
                            "燃气灶",
                        ]),
                        row(&[
                            "2026智能家居",
                            "SH-B1",
                            "2026-11-13 14:46:26",
                            "ORD-DIG-1",
                            "REF-DIG-1",
                            "北国商城",
                            "130108-裕华区",
                            MERCHANT_DIGITAL,
                            "20261107",
                            "6932169398459",
                            "799",
                            "119.85",
                            "0.15",
                            "|SN-DIG",
                            "SN-DIG",
                            "Q-DIG",
                            "智能家居-石家庄",
                            "JZ33-智能耳机",
                            "OPPO耳机",
                            "INV-DIG-1",
                            "",
                            "",
                            "ID-DIG-1",
                            "耳机",
                        ]),
                        row(&[
                            "2026智能家居",
                            "SH-B1",
                            "2026-11-13 14:46:26",
                            "ORD-OTHER",
                            "REF-OTHER",
                            "北国商城",
                            "130108-裕华区",
                            "89813015722APU8",
                            "20261107",
                            "6932169398459",
                            "799",
                            "119.85",
                            "0.15",
                            "SN-O",
                            "SN-O",
                            "Q-O",
                            "石家庄",
                            "JZ33-智能耳机",
                            "他店",
                            "INV-O",
                            "",
                            "",
                            "ID-O",
                            "耳机",
                        ]),
                    ],
                ),
                ("汇总", &["商户编号"], vec![row(&[MERCHANT_APPLIANCE])]),
            ],
        );
        write_invoices(
            &dir,
            "发票_20261228.xlsx",
            &[
                ("INV-APP-1", "买方甲", "1699.00", "已红冲"),
                ("INV-APP-2", "买方乙", "1950.00", "开票完成"),
                ("INV-DIG-1", "买方丙", "799.00", "开票完成"),
            ],
        );
        write_uploads(
            &dir.join("MER_89813015722APT1_20261228_yjhx.xlsx"),
            &[("自主品类", &[("ORD-APP-2", "REF-FROM-UP")])],
        );

        let output = dir.join("智能家居台账.xlsx");
        LedgerBatch::new(&dir).generate_smart_home(&output).unwrap();

        let mut book: calamine::Xlsx<_> = calamine::open_workbook(&output).unwrap();
        assert_eq!(book.sheet_names(), ["智能家居家电台账", "智能家居数码台账"]);

        // Sheet 1：智能家居家电台账（套用家电台账 26 列）
        let app_rows: Vec<Vec<Data>> = book
            .worksheet_range("智能家居家电台账")
            .unwrap()
            .rows()
            .map(<[Data]>::to_vec)
            .collect();
        assert_eq!(text(&app_rows[0][0]), SMART_HOME_APPLIANCE.title);
        assert_eq!(
            app_rows[1].iter().map(text).collect::<Vec<_>>(),
            APPLIANCE.fields
        );
        assert_eq!(app_rows.len(), 4);
        let app_col = |f| position(&SMART_HOME_APPLIANCE, f);
        assert_eq!(text(&app_rows[2][app_col("发票状态")]), "已红冲");
        assert_eq!(
            text(&app_rows[2][app_col("品牌品类")]),
            "海尔智能饮水和净水机"
        );
        assert_eq!(text(&app_rows[2][app_col("交易参考号")]), "REF-APP-1");
        assert_eq!(text(&app_rows[2][app_col("核销商编")]), MERCHANT_APPLIANCE);
        assert_eq!(app_rows[2][app_col("发票金额")], Data::Float(1699.0));
        assert_eq!(text(&app_rows[2][app_col("发票头/购买方名称")]), "买方甲");
        assert_eq!(app_rows[2][app_col("补贴比例")], Data::Float(0.15));
        assert_eq!(app_rows[2][app_col("创建时间")], Data::Empty);
        assert_eq!(app_rows[2][app_col("交易完成时间")], Data::Empty);
        // 第 2 条：参考号从已上传补齐；老板按 §6.2.3 提取品牌与品类。
        assert_eq!(text(&app_rows[3][app_col("交易参考号")]), "REF-FROM-UP");
        assert_eq!(text(&app_rows[3][app_col("品牌品类")]), "老板智能燃气灶");
        assert_eq!(app_rows[3][app_col("发票金额")], Data::Float(1950.0));

        // Sheet 2：智能家居数码台账（套用数码台账 26 列）
        let dig_rows: Vec<Vec<Data>> = book
            .worksheet_range("智能家居数码台账")
            .unwrap()
            .rows()
            .map(<[Data]>::to_vec)
            .collect();
        assert_eq!(text(&dig_rows[0][0]), SMART_HOME_DIGITAL.title);
        assert_eq!(
            dig_rows[1].iter().map(text).collect::<Vec<_>>(),
            DIGITAL.fields
        );
        assert_eq!(dig_rows.len(), 3);
        let dig_col = |f| position(&SMART_HOME_DIGITAL, f);
        assert_eq!(text(&dig_rows[2][dig_col("商户编号")]), MERCHANT_DIGITAL);
        assert_eq!(text(&dig_rows[2][dig_col("发票头/购买方名称")]), "买方丙");
        assert_eq!(text(&dig_rows[2][dig_col("券号/数据唯一标识")]), "Q-DIG");
        assert_eq!(
            dig_rows[2][dig_col("核销日期")]
                .as_date()
                .map(|d| d.to_string()),
            Some("2026-11-07".to_string())
        );

        std::fs::remove_dir_all(dir).unwrap();
    }
}
