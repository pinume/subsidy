use std::collections::HashMap;
use std::path::{Path, PathBuf};
use std::rc::Rc;

use rust_decimal::Decimal;

use crate::io::paths::{excel_stem, list_excel_files};
use crate::io::xlsx_reader::{RawCell, SheetGrid, for_each_sheet};
use crate::model::{Column, ColumnType, DecimalScale, ProcessError, Row, Table, Value};

use super::refund::{REFUND_APPLIANCE, REFUND_DIGITAL, REFUND_SMART_HOME, RefundSubsidyIndex};
use super::{
    ALLOWED_MERCHANTS, Category, Job, MERCHANT_APPLIANCE, MERCHANT_DIGITAL, MultiValueIndex,
    PipelineContext, amount_value, cell_amount, cell_date_or_text, cell_datetime_or_text,
    cell_text, data_error, resolve_synonym_column, text_value,
};

/// 两组数据共用的前25个输出字段。
const FRONT_LEN: usize = 25;
const FIELD_COUNT: usize = 58;
const TAIL_LEN: usize = FIELD_COUNT - FRONT_LEN;

pub(crate) const FRONT_HEADERS: [&str; FRONT_LEN] = [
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
];

const FRONT_COLUMN_TYPES: [ColumnType; FRONT_LEN] = [
    ColumnType::Text,                            // 实时清分UUID
    ColumnType::Text,                            // 商户号
    ColumnType::Text,                            // 商户名称
    ColumnType::Text,                            // 订单号
    ColumnType::Date,                            // 交易日期
    ColumnType::Decimal(DecimalScale::Original), // 交易金额
    ColumnType::Text,                            // 检索参考号
    ColumnType::Text,                            // 模版类型
    ColumnType::Text,                            // 状态
    ColumnType::Text,                            // 描述
    ColumnType::DateTime,                        // 提交时间
    ColumnType::DateTime,                        // 更新时间
    ColumnType::Text,                            // 终端号
    ColumnType::Text,                            // 分店id
    ColumnType::Text,                            // 分店名
    ColumnType::Text,                            // 所在地区
    ColumnType::Text,                            // 详细地址
    ColumnType::Text,                            // 地区编码
    ColumnType::Text,                            // tel
    ColumnType::Text,                            // 发票号码
    ColumnType::Text, // 发票金额（源值含“3000,00”等非标准写法，按文本保留）
    ColumnType::Text, // 购买方名称
    ColumnType::Text, // 图片1（第一次出现）
    ColumnType::Text, // S/N码
    ColumnType::Text, // 是否属于 AI 产品
];

/// 已确认的“自主品类”工作表为 82 列；前 23 列与标准导出相同，`S/N码`和第二个
/// `图片1`位于不同位置，其他未确认可映射字段保持为空。
#[cfg(test)]
const AUTONOMOUS_HEADERS: [&str; 82] = [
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
    "firstClassCategory",
    "secondClassCategory",
    "sellChannel",
    "busClass",
    "productCode",
    "productName",
    "brand",
    "specificationModel",
    "EEG",
    "isForeignCapital",
    "referencePrice",
    "busDivision",
    "busAddress",
    "deliverSituation",
    "签收时间",
    "subsideAmt",
    "invoiceSellName",
    "invoiceUSCI",
    "buyerName",
    "buyerCertNum",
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
    "S/N码",
    "unionPayRef",
    "remark",
    "busErpOrderId",
    "trackingNum",
    "goodsReceiptTime",
    "realPayAmt",
    "img16",
    "img17",
    "img18",
    "img19",
    "img20",
    "img21",
    "img22",
    "img23",
    "img24",
    "img25",
    "ocrModify",
    "modifyStatus",
    "introduceInvoiceFlag",
    "是否交旧",
    "开票日期",
    "物流单号",
    "是否自提",
];

/// 两组数据的专用输出字段，按已确认的源字段名或同义词映射。
pub(crate) struct TailField {
    name: &'static str,
    ty: ColumnType,
    /// 已确认的候选源字段名；第一项为该数据组的标准名称，用于测试生成标准表头。
    pub(crate) synonyms: &'static [&'static str],
    /// 是否为必需字段；`false`表示已知有工作表变体缺少该字段（如“电脑”工作表无
    /// `airConditionerKitInfo`），缺失时留空而非终止处理。
    required: bool,
}

/// 构造一条 `TailField`；未标注 `required: false` 时默认必需。
macro_rules! tail {
    ($name:expr, $ty:expr, [$($syn:expr),+ $(,)?]) => {
        tail!($name, $ty, [$($syn),+], true)
    };
    ($name:expr, $ty:expr, [$($syn:expr),+ $(,)?], $required:expr) => {
        TailField {
            name: $name,
            ty: $ty,
            synonyms: &[$($syn),+],
            required: $required,
        }
    };
}

pub(crate) const APPLIANCE_TAIL: [TailField; TAIL_LEN] = [
    tail!("图片1", ColumnType::Text, ["图片1"]),
    tail!("图片2", ColumnType::Text, ["图片2"]),
    tail!("图片3", ColumnType::Text, ["图片3"]),
    tail!("图片4", ColumnType::Text, ["图片4"]),
    // “电脑”工作表中该字段名为“图片5”，与“家电”工作表的“img5”同义。
    tail!("img5", ColumnType::Text, ["img5", "图片5"]),
    tail!("img6", ColumnType::Text, ["img6"]),
    tail!("img7", ColumnType::Text, ["img7"]),
    tail!("img8", ColumnType::Text, ["img8"]),
    tail!("img9", ColumnType::Text, ["img9"]),
    tail!("img10", ColumnType::Text, ["img10"]),
    tail!("img11", ColumnType::Text, ["img11"]),
    tail!("img12", ColumnType::Text, ["img12"]),
    tail!("img13", ColumnType::Text, ["img13"]),
    tail!("img14", ColumnType::Text, ["img14"]),
    tail!("img15", ColumnType::Text, ["img15"]),
    tail!("签收时间", ColumnType::DateTime, ["签收时间"]),
    tail!("remark", ColumnType::Text, ["remark"]),
    tail!("EEG", ColumnType::Text, ["EEG"]),
    tail!("物流单号", ColumnType::Text, ["物流单号"]),
    tail!("erpOrderNum", ColumnType::Text, ["erpOrderNum"]),
    tail!("ocrModify", ColumnType::Text, ["ocrModify"]),
    tail!("modifyStatus", ColumnType::Text, ["modifyStatus"]),
    tail!(
        "introduceInvoiceFlag",
        ColumnType::Text,
        ["introduceInvoiceFlag"]
    ),
    tail!("是否交旧", ColumnType::Text, ["是否交旧"]),
    tail!("是否自提", ColumnType::Text, ["是否自提"]),
    tail!("receiverName", ColumnType::Text, ["receiverName"]),
    tail!("productCode", ColumnType::Text, ["productCode"]),
    tail!("subsideAmt", ColumnType::Text, ["subsideAmt"]),
    tail!("productName", ColumnType::Text, ["productName"]),
    tail!("交旧品类", ColumnType::Text, ["交旧品类"]),
    tail!(
        "收货地址是否农村地区",
        ColumnType::Text,
        ["收货地址是否农村地区"]
    ),
    // “电脑”工作表没有此字段：缺失时留空，不终止处理。
    tail!(
        "airConditionerKitInfo",
        ColumnType::Text,
        ["airConditionerKitInfo"],
        false
    ),
    tail!("开票日期", ColumnType::Date, ["开票日期"]),
];

pub(crate) const DIGITAL_TAIL: [TailField; TAIL_LEN] = [
    tail!("IMEI1", ColumnType::Text, ["IMEI1"]),
    tail!("IMEI2", ColumnType::Text, ["IMEI2"]),
    tail!("图片1", ColumnType::Text, ["图片1"]),
    tail!("图片2", ColumnType::Text, ["图片2"]),
    tail!("图片3", ColumnType::Text, ["图片3"]),
    tail!("图片4", ColumnType::Text, ["图片4"]),
    tail!("图片5", ColumnType::Text, ["图片5"]),
    tail!("图片6", ColumnType::Text, ["图片6"]),
    tail!("img7", ColumnType::Text, ["img7"]),
    tail!("img8", ColumnType::Text, ["img8"]),
    tail!("img9", ColumnType::Text, ["img9"]),
    tail!("img10", ColumnType::Text, ["img10"]),
    tail!("img11", ColumnType::Text, ["img11"]),
    tail!("img12", ColumnType::Text, ["img12"]),
    tail!("img13", ColumnType::Text, ["img13"]),
    tail!("img14", ColumnType::Text, ["img14"]),
    tail!("img15", ColumnType::Text, ["img15"]),
    tail!("签收时间", ColumnType::DateTime, ["签收时间"]),
    tail!("remark", ColumnType::Text, ["remark"]),
    tail!("物流单号", ColumnType::Text, ["物流单号"]),
    tail!("erpOrderNum", ColumnType::Text, ["erpOrderNum"]),
    tail!("ocrModify", ColumnType::Text, ["ocrModify"]),
    tail!("modifyStatus", ColumnType::Text, ["modifyStatus"]),
    tail!(
        "introduceInvoiceFlag",
        ColumnType::Text,
        ["introduceInvoiceFlag"]
    ),
    tail!("是否交旧", ColumnType::Text, ["是否交旧"]),
    tail!("是否自提", ColumnType::Text, ["是否自提"]),
    tail!("receiverName", ColumnType::Text, ["receiverName"]),
    tail!("productCode", ColumnType::Text, ["productCode"]),
    tail!("subsideAmt", ColumnType::Text, ["subsideAmt"]),
    tail!("productName", ColumnType::Text, ["productName"]),
    tail!("oldExchangeType", ColumnType::Text, ["oldExchangeType"]),
    tail!(
        "收货地址是否农村地区",
        ColumnType::Text,
        ["收货地址是否农村地区"]
    ),
    tail!("开票日期", ColumnType::Date, ["开票日期"]),
];

struct UploadedConfig {
    category: Category,
    title: &'static str,
    output_stem: &'static str,
    merchant_no: &'static str,
    tail: &'static [TailField; TAIL_LEN],
}

const DIGITAL_CONFIG: UploadedConfig = UploadedConfig {
    category: Category::UploadedDigital,
    title: "数码已上传数据",
    output_stem: "已上传数码",
    merchant_no: MERCHANT_DIGITAL,
    tail: &DIGITAL_TAIL,
};

const APPLIANCE_CONFIG: UploadedConfig = UploadedConfig {
    category: Category::UploadedAppliance,
    title: "家电、电脑已上传数据",
    output_stem: "已上传家电电脑",
    merchant_no: MERCHANT_APPLIANCE,
    tail: &APPLIANCE_TAIL,
};

/// 第5.7节：未命中回款明细时，“交易金额×15%”估算补贴金额的封顶值。
fn subsidy_cap(category: Category) -> Decimal {
    match category {
        Category::UploadedDigital => Decimal::new(50000, 2), // 500.00
        Category::UploadedAppliance => Decimal::new(150000, 2), // 1500.00
        other => unreachable!(
            "UploadedConfig 只用于 UploadedAppliance/UploadedDigital，实际为 {other:?}"
        ),
    }
}

pub struct UploadedJob(&'static UploadedConfig);

pub const UPLOADED_DIGITAL: UploadedJob = UploadedJob(&DIGITAL_CONFIG);
pub const UPLOADED_APPLIANCE: UploadedJob = UploadedJob(&APPLIANCE_CONFIG);

impl Job for UploadedJob {
    fn category(&self) -> Category {
        self.0.category
    }

    fn title(&self) -> &'static str {
        self.0.title
    }

    fn output_stem(&self) -> &'static str {
        self.0.output_stem
    }

    fn run_in_context(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Table, ProcessError> {
        run_uploaded(self.0, input_dir, ctx)
    }
    fn run_shared(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Rc<Table>, ProcessError> {
        ctx.cached_table(self.0.category, |ctx| self.run_in_context(input_dir, ctx))
    }
}

/// 文件名须匹配`MER_<商户号>_*`，并使用支持的扩展名。
fn matches_filename(name: &str, merchant_no: &str) -> bool {
    excel_stem(name).is_some_and(|stem| stem.starts_with(&format!("MER_{merchant_no}_")))
}

struct ResolvedColumns {
    front_columns: [Option<u32>; FRONT_LEN],
    tail_columns: Vec<Option<u32>>,
}

fn is_autonomous_header(header: &[String]) -> bool {
    [
        "firstClassCategory",
        "secondClassCategory",
        "busClass",
        "subsideAmt",
    ]
    .into_iter()
    .all(|field| header.iter().any(|name| name == field))
}

/// §5.1：按名称定位字段，两个同名图片列按源表中出现的先后对应。
fn resolve_columns(sheet: &SheetGrid, config: &UploadedConfig) -> Result<ResolvedColumns, String> {
    let header = sheet.row_texts(2);
    let autonomous = is_autonomous_header(&header);
    let images: Vec<_> = header
        .iter()
        .enumerate()
        .filter_map(|(index, name)| (name == "图片1").then_some(index as u32 + 1))
        .collect();
    let [first_image, second_image] = images.as_slice() else {
        return Err(format!(
            "需要两个“图片1”字段，候选列位置（Excel，1基）：{images:?}"
        ));
    };

    let mut front_columns = [None; FRONT_LEN];
    for (column, field) in front_columns.iter_mut().zip(FRONT_HEADERS) {
        *column = match field {
            "图片1" => Some(*first_image),
            "是否属于 AI 产品" if autonomous => None,
            _ => Some(
                resolve_synonym_column(&header, &[field])?
                    .ok_or_else(|| format!("缺少必需字段：{field}"))?,
            ),
        };
    }
    let mut tail_columns = Vec::with_capacity(TAIL_LEN);
    for field in config.tail {
        let resolved = if field.name == "图片1" {
            Some(*second_image)
        } else {
            resolve_synonym_column(&header, field.synonyms)?
        };
        if resolved.is_none() && field.required && !autonomous {
            return Err(format!("缺少必需字段：{}", field.name));
        }
        tail_columns.push(resolved);
    }
    Ok(ResolvedColumns {
        front_columns,
        tail_columns,
    })
}

fn read_typed_cell(
    cell: &RawCell,
    ty: ColumnType,
    field: &str,
    file: &str,
    sheet_name: &str,
    row: u32,
) -> Result<Value, ProcessError> {
    Ok(match ty {
        ColumnType::Date => cell_date_or_text(cell)
            .map_err(|detail| data_error(file, sheet_name, row, field, cell.to_string(), detail))?,
        ColumnType::DateTime => cell_datetime_or_text(cell)
            .map_err(|detail| data_error(file, sheet_name, row, field, cell.to_string(), detail))?,
        ColumnType::Decimal(_) => cell_amount(cell)
            .map(amount_value)
            .map_err(|detail| data_error(file, sheet_name, row, field, cell.to_string(), detail))?,
        _ => text_value(cell_text(cell).map_err(|detail| {
            data_error(file, sheet_name, row, field, cell.to_string(), detail)
        })?),
    })
}

fn read_row(
    sheet: &SheetGrid,
    row: u32,
    config: &UploadedConfig,
    columns: &ResolvedColumns,
    file: &str,
    sheet_name: &str,
) -> Result<Row, ProcessError> {
    let mut values = Vec::with_capacity(FIELD_COUNT);
    for (index, &ty) in FRONT_COLUMN_TYPES.iter().enumerate() {
        values.push(match columns.front_columns[index] {
            Some(col) => read_typed_cell(
                &sheet.cell(row, col),
                ty,
                FRONT_HEADERS[index],
                file,
                sheet_name,
                row,
            )?,
            None => Value::Empty,
        });
    }
    for (index, field) in config.tail.iter().enumerate() {
        let value = match columns.tail_columns[index] {
            None => Value::Empty,
            Some(col) => {
                let cell = sheet.cell(row, col);
                read_typed_cell(&cell, field.ty, field.name, file, sheet_name, row)?
            }
        };
        values.push(value);
    }

    Ok(Row { values, fill: None })
}

fn output_columns(config: &UploadedConfig) -> Vec<Column> {
    FRONT_HEADERS
        .iter()
        .zip(FRONT_COLUMN_TYPES)
        .map(|(&name, ty)| Column { name, ty })
        .chain(config.tail.iter().map(|field| Column {
            name: field.name,
            ty: field.ty,
        }))
        .chain(std::iter::once(Column {
            name: "补贴金额",
            ty: ColumnType::Decimal(DecimalScale::Two),
        }))
        .collect()
}

// 已上传数据前25列固定结构中用于匹配/覆盖的字段位置（0 基，对齐 Row.values）。
const VALUE_COL_ORDER_NO: usize = 3; // 订单号
const VALUE_COL_TRANSACTION_AMOUNT: usize = 5; // 交易金额
const VALUE_COL_REFERENCE: usize = 6; // 检索参考号
const VALUE_COL_STATUS: usize = 8; // 状态
const VALUE_COL_INVOICE_NO: usize = 19; // 发票号码

const VALUE_COL_UPDATED_AT: usize = 11; // 更新时间

/// 第10.12.2节第二阶段命中的键。
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum UploadKey {
    Reference,
    InvoiceNo,
}

/// 一组已上传数据的状态索引（第10.12.2节）：参考号为主键，发票号码为次键。
#[derive(Debug, Default, PartialEq, Eq)]
pub(crate) struct UploadStatusIndex {
    by_reference: MultiValueIndex,
    by_invoice_no: MultiValueIndex,
}

impl UploadStatusIndex {
    pub(crate) fn new(by_reference: MultiValueIndex, by_invoice_no: MultiValueIndex) -> Self {
        Self {
            by_reference,
            by_invoice_no,
        }
    }

    /// 清洗保留重复记录。同一参考号按`latest_by_key`只取`更新时间`最新的记录（重新提交后以最新为准），
    /// 最新记录状态为空时参考号未命中；最新时间相同而状态不同仍为歧义。发票号码兜底也只用这些最新记录，
    /// 已被重新提交取代的旧状态不参与；发票号码可对应多笔交易，不同状态按歧义判定。
    fn from_table(table: &Table) -> Self {
        fn reference_of(row: &Row) -> Option<&str> {
            Some(row.values[VALUE_COL_REFERENCE].text_or_empty()).filter(|r| !r.is_empty())
        }
        let updated_at = |row: &Row| match row.values[VALUE_COL_UPDATED_AT] {
            Value::DateTime(time) => Some(time),
            _ => None,
        };
        let mut by_reference = MultiValueIndex::new();
        let mut by_invoice_no = MultiValueIndex::new();
        for row in crate::utils::latest::latest_by_key(&table.rows, reference_of, updated_at) {
            let status = row.values[VALUE_COL_STATUS].text_or_empty();
            if status.is_empty() {
                continue;
            }
            if let Some(reference) = reference_of(row) {
                by_reference.insert(reference, status);
            }
            let invoice_no = row.values[VALUE_COL_INVOICE_NO].text_or_empty();
            if !invoice_no.is_empty() {
                by_invoice_no.insert(invoice_no, status);
            }
        }
        Self::new(by_reference, by_invoice_no)
    }

    /// 参考号未命中、为空或歧义时降级到发票号码；两键都歧义的记录只给计数器加 1。
    pub(crate) fn matched(
        &self,
        reference: Option<&str>,
        invoice_no: Option<&str>,
        ambiguous_counter: &mut usize,
    ) -> Option<(UploadKey, String)> {
        let mut ambiguous = 0;
        let hit = self
            .by_reference
            .resolve(reference)
            .into_unique(&mut ambiguous)
            .map(|status| (UploadKey::Reference, status))
            .or_else(|| {
                self.by_invoice_no
                    .resolve(invoice_no)
                    .into_unique(&mut ambiguous)
                    .map(|status| (UploadKey::InvoiceNo, status))
            });
        *ambiguous_counter += usize::from(ambiguous > 0);
        hit
    }
}

/// 按对应类别构建状态索引，共享上下文中已缓存的已上传明细。
pub(super) fn status_indices_in_context(
    input_dir: &Path,
    job: &UploadedJob,
    ctx: &mut PipelineContext,
) -> Result<UploadStatusIndex, ProcessError> {
    Ok(UploadStatusIndex::from_table(
        job.run_shared(input_dir, ctx)?.as_ref(),
    ))
}

/// 第5.7节：未命中回款明细时，按“交易金额×15%”估算补贴金额并按`cap`封顶；
/// 交易金额缺失或非数值时无法估算，返回`None`（补贴金额留空，不视为命中回款明细）。
fn estimate_subsidy(transaction_amount: &Value, cap: Decimal) -> Option<Decimal> {
    let Value::Decimal(amount) = transaction_amount else {
        return None;
    };
    let ratio = Decimal::new(15, 2); // 0.15
    Some(crate::utils::numbers::round_cents(*amount * ratio).min(cap))
}

/// 第5.7节状态归一化：仅替换列出的原值，其余原样保留；在回款匹配的“已回款”覆盖之前
/// 执行，命中回款明细时“已回款”仍会覆盖本函数的归并结果。
fn normalize_status(value: String) -> String {
    match value.as_str() {
        "审核通过" => "审核通过未回款".to_string(),
        "同步(已上送)" | "暂存" | "待同步" | "核销成功" => "待审核".to_string(),
        "核销失败" => "审核失败".to_string(),
        _ => value,
    }
}

fn collect_merchant_files(
    input_dir: &Path,
    merchant_no: &str,
) -> Result<Vec<PathBuf>, ProcessError> {
    let all_excel = list_excel_files(input_dir)?;
    for path in &all_excel {
        let name = path.file_name().and_then(|n| n.to_str()).unwrap_or("");
        if let Some(stem) = excel_stem(name)
            && stem.starts_with("MER_")
            && !ALLOWED_MERCHANTS
                .iter()
                .any(|m| stem.starts_with(&format!("MER_{m}_")))
        {
            return Err(ProcessError::Structure {
                file: name.to_string(),
                sheet: String::new(),
                detail: format!(
                    "发现非允许商户号的已上传文件，仅允许处理 {ALLOWED_MERCHANTS:?} 的数据"
                ),
            });
        }
    }

    let mut files: Vec<PathBuf> = all_excel
        .into_iter()
        .filter(|path| {
            path.file_name()
                .and_then(|n| n.to_str())
                .is_some_and(|n| matches_filename(n, merchant_no))
        })
        .collect();
    files.sort();
    Ok(files)
}

/// 报表规则§6.2.4：家电已上传源文件全部工作表的`订单号`→`检索参考号`，供家电台账补空。
/// 复用文件识别与表头校验，只读这两列，不依赖回款清洗；按业务前提同一订单号只对应一个参考号，
/// 遇到多个不同非空参考号时按数据异常终止。订单号或参考号为空的行不入表。
pub(crate) fn appliance_references_by_order(
    input_dir: &Path,
) -> Result<HashMap<String, String>, ProcessError> {
    let config = &APPLIANCE_CONFIG;
    let files = collect_merchant_files(input_dir, config.merchant_no)?;
    if files.is_empty() {
        return Err(ProcessError::NoInput {
            pattern: format!("MER_{}_*（.xlsx 或 .xls）", config.merchant_no),
        });
    }
    let mut references = HashMap::new();
    for path in &files {
        let file_name = path.file_name().unwrap().to_string_lossy().into_owned();
        for_each_sheet(
            path,
            |_| true,
            |sheet| {
                let sheet_name = sheet.name();
                let columns =
                    resolve_columns(&sheet, config).map_err(|detail| ProcessError::Structure {
                        file: file_name.clone(),
                        sheet: sheet_name.to_string(),
                        detail,
                    })?;
                for row in 3..=sheet.last_value_row().unwrap_or(2) {
                    let [order, reference] =
                        [VALUE_COL_ORDER_NO, VALUE_COL_REFERENCE].map(|index| {
                            let Some(col) = columns.front_columns[index] else {
                                return Ok(Value::Empty);
                            };
                            let cell = sheet.cell(row, col);
                            read_typed_cell(
                                &cell,
                                ColumnType::Text,
                                FRONT_HEADERS[index],
                                &file_name,
                                sheet_name,
                                row,
                            )
                        });
                    let (order, reference) = (order?, reference?);
                    let (order, reference) = (
                        order.text_or_empty().trim(),
                        reference.text_or_empty().trim(),
                    );
                    if !order.is_empty() && !reference.is_empty() {
                        match references.entry(order.to_string()) {
                            std::collections::hash_map::Entry::Vacant(entry) => {
                                entry.insert(reference.to_string());
                            }
                            std::collections::hash_map::Entry::Occupied(entry)
                                if entry.get() != reference =>
                            {
                                return Err(data_error(
                                    &file_name,
                                    sheet_name,
                                    row,
                                    FRONT_HEADERS[VALUE_COL_REFERENCE],
                                    reference.to_string(),
                                    format!(
                                        "同一订单号（{order}）存在多个不同的检索参考号（{} 与 {reference}）",
                                        entry.get()
                                    ),
                                ));
                            }
                            std::collections::hash_map::Entry::Occupied(_) => {}
                        }
                    }
                }
                Ok(())
            },
        )?;
    }
    Ok(references)
}

fn run_uploaded(
    config: &UploadedConfig,
    input_dir: &Path,
    ctx: &mut PipelineContext,
) -> Result<Table, ProcessError> {
    let files = collect_merchant_files(input_dir, config.merchant_no)?;
    if files.is_empty() {
        return Err(ProcessError::NoInput {
            pattern: format!("MER_{}_*（.xlsx 或 .xls）", config.merchant_no),
        });
    }

    // 补贴金额匹配的回款明细依赖：缺失或结构异常时同样必须停止，直接复用 RefundJob::run()
    // 的全部校验；若存在同年份智能家居回款，按当前商户号一并纳入正常区域（非粉色）索引。
    let refund_job = match config.category {
        Category::UploadedAppliance => &REFUND_APPLIANCE,
        Category::UploadedDigital => &REFUND_DIGITAL,
        other => unreachable!(
            "UploadedConfig 只用于 UploadedAppliance/UploadedDigital，实际为 {other:?}"
        ),
    };
    let main_refund = refund_job.run_shared(input_dir, ctx)?;
    let smart_home_refund = REFUND_SMART_HOME.run_optional_shared(input_dir, ctx)?;
    let refund_subsidy = RefundSubsidyIndex::from_tables(
        main_refund.as_ref(),
        smart_home_refund.as_deref(),
        config.merchant_no,
    );
    let subsidy_cap = subsidy_cap(config.category);

    let mut rows = Vec::new();

    for path in &files {
        let file_name = path.file_name().unwrap().to_string_lossy().into_owned();
        for_each_sheet(
            path,
            |_| true,
            |sheet| {
                let sheet_name = sheet.name().to_string();

                let columns =
                    resolve_columns(&sheet, config).map_err(|detail| ProcessError::Structure {
                        file: file_name.clone(),
                        sheet: sheet_name.clone(),
                        detail,
                    })?;

                let last_row = sheet.last_value_row().unwrap_or(2);

                for row in 3..=last_row {
                    let mut record_row =
                        read_row(&sheet, row, config, &columns, &file_name, &sheet_name)?;
                    // 数据区中间的整行空白不是记录。
                    if record_row.values.iter().all(|value| *value == Value::Empty) {
                        continue;
                    }
                    if let Value::Text(status) = &record_row.values[VALUE_COL_STATUS] {
                        record_row.values[VALUE_COL_STATUS] =
                            Value::Text(normalize_status(status.clone()));
                    }

                    let subsidy = refund_subsidy.matched(
                        record_row.values[VALUE_COL_ORDER_NO].text_or_empty(),
                        record_row.values[VALUE_COL_REFERENCE].text_or_empty(),
                    );
                    if subsidy.is_some() {
                        record_row.values[VALUE_COL_STATUS] = Value::Text("已回款".to_string());
                    }
                    // 普通未命中回款明细时，按“交易金额×15%”估算并封顶（第5.7节）；估算不改变
                    // 状态，只补充补贴金额，避免与真正命中回款明细的“已回款”混淆。
                    let subsidy = subsidy.or_else(|| {
                        if record_row.values[VALUE_COL_STATUS].text_or_empty() == "审核终止" {
                            None
                        } else {
                            estimate_subsidy(
                                &record_row.values[VALUE_COL_TRANSACTION_AMOUNT],
                                subsidy_cap,
                            )
                        }
                    });
                    record_row
                        .values
                        .push(subsidy.map_or(Value::Empty, Value::Decimal));

                    rows.push(record_row);
                }
                Ok(())
            },
        )?;
    }

    let (mut rows, terminal): (Vec<_>, Vec<_>) = rows
        .into_iter()
        .partition(|row| row.values[VALUE_COL_STATUS].text_or_empty() != "审核终止");
    rows.extend(terminal);
    Ok(Table {
        columns: output_columns(config),
        rows,
    })
}

#[cfg(test)]
mod tests {
    use rust_xlsxwriter::Workbook;

    use super::*;
    use crate::test_support::unique_temp_path;

    /// 按下标取列的常量必须指向同名表头；输出列调整顺序时这里先失败。
    #[test]
    fn value_column_indices_match_headers() {
        for (index, header) in [
            (VALUE_COL_ORDER_NO, "订单号"),
            (VALUE_COL_TRANSACTION_AMOUNT, "交易金额"),
            (VALUE_COL_REFERENCE, "检索参考号"),
            (VALUE_COL_STATUS, "状态"),
            (VALUE_COL_UPDATED_AT, "更新时间"),
            (VALUE_COL_INVOICE_NO, "发票号码"),
        ] {
            assert_eq!(FRONT_HEADERS[index], header);
        }
    }

    /// 第10.12.2节：同一参考号取`更新时间`最新的状态；最新时间相同而状态不同仍为歧义。
    #[test]
    fn reference_status_uses_latest_update() {
        let at = |hour| {
            Value::DateTime(
                chrono::NaiveDate::from_ymd_opt(2026, 11, 1)
                    .unwrap()
                    .and_hms_opt(hour, 0, 0)
                    .unwrap(),
            )
        };
        let row = |reference: &str, status: &str, updated_at: Value| {
            let mut values = vec![Value::Empty; 59];
            values[VALUE_COL_REFERENCE] = Value::Text(reference.into());
            values[VALUE_COL_STATUS] = Value::Text(status.into());
            values[VALUE_COL_UPDATED_AT] = updated_at;
            values[VALUE_COL_INVOICE_NO] = Value::Text(format!("INV-{reference}"));
            Row { values, fill: None }
        };
        let table = Table {
            columns: vec![],
            rows: vec![
                row("A", "已回款", at(10)),
                row("A", "待审核", at(9)),
                row("D", "待审核", at(9)),
                row("D", "", at(10)),
                row("B", "待审核", at(9)),
                row("B", "审核失败", at(9)),
                row("C", "待审核", Value::Empty),
                row("C", "审核失败", at(8)),
            ],
        };
        let index = UploadStatusIndex::from_table(&table);
        let mut ambiguous = 0;
        let hit =
            |reference, ambiguous: &mut usize| index.matched(Some(reference), None, ambiguous);
        assert_eq!(
            hit("A", &mut ambiguous),
            Some((UploadKey::Reference, "已回款".to_string()))
        );
        assert_eq!(hit("B", &mut ambiguous), None);
        // 没有更新时间的记录视为最旧。
        assert_eq!(
            hit("C", &mut ambiguous),
            Some((UploadKey::Reference, "审核失败".to_string()))
        );
        // 最新记录状态为空：参考号未命中，发票号兜底也不使用被取代的旧状态。
        assert_eq!(hit("D", &mut ambiguous), None);
        assert_eq!(index.matched(None, Some("INV-D"), &mut ambiguous), None);
        // 发票号兜底只用最新记录，旧状态不构成歧义。
        assert_eq!(
            index.matched(None, Some("INV-A"), &mut ambiguous),
            Some((UploadKey::InvoiceNo, "已回款".to_string()))
        );
        assert_eq!(ambiguous, 1);
    }

    const REFUND_APPLIANCE_HEADER: [&str; 19] = [
        "拨付批次",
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
        "发票号",
        "ID",
    ];

    const REFUND_DIGITAL_HEADER: [&str; 13] = [
        "拨付批次",
        "参考号",
        "商户订单号",
        "销方名称",
        "经销商编号",
        "应收销售金额",
        "补贴销售金额",
        "SN码",
        "所在地区",
        "商品编码",
        "品类",
        "商品明细",
        "发票号码",
    ];

    /// 构造一份最小合法的回款明细家电电脑样本（单工作表，第1行表头、第2行起明细），
    /// 供补贴金额匹配测试；`rows`为`(交易参考号, 商户订单号, 发票号, 补贴金额)`四元组。
    fn write_refund_appliance_fixture(dir: &Path, rows: &[(&str, &str, &str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        for (col, name) in REFUND_APPLIANCE_HEADER.iter().enumerate() {
            sheet.write_string(0, col as u16, *name).unwrap();
        }
        for (index, (reference, merchant_order, invoice_no, subsidy)) in rows.iter().enumerate() {
            let row = (1 + index) as u32;
            let values = [
                "批次1",
                reference,
                merchant_order,
                "",
                "企业甲",
                "89813015722APT1",
                "0.00",
                "100.00",
                "90.00",
                subsidy,
                "0.15",
                "SN001",
                "地区甲",
                "CODE001",
                "一级",
                "品类甲",
                "商品甲",
                invoice_no,
                "ID001",
            ];
            for (col, value) in values.iter().enumerate() {
                sheet.write_string(row, col as u16, *value).unwrap();
            }
        }
        workbook
            .save(dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"))
            .unwrap();
    }

    /// 构造一份最小合法的回款明细数码样本；`rows`为`(交易参考号, 商户订单号, 发票号, 补贴金额)`四元组。
    fn write_refund_digital_fixture(dir: &Path, rows: &[(&str, &str, &str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        for (col, name) in REFUND_DIGITAL_HEADER.iter().enumerate() {
            sheet.write_string(0, col as u16, *name).unwrap();
        }
        for (index, (reference, merchant_order, invoice_no, subsidy)) in rows.iter().enumerate() {
            let row = (1 + index) as u32;
            let values = [
                "批次1",
                reference,
                merchant_order,
                "企业乙",
                "89813014812B06R",
                "100.00",
                subsidy,
                "SN002",
                "地区乙",
                "CODE002",
                "品类乙",
                "商品乙",
                invoice_no,
            ];
            for (col, value) in values.iter().enumerate() {
                sheet.write_string(row, col as u16, *value).unwrap();
            }
        }
        workbook
            .save(dir.join("2026年数码补贴明细已经回款下发.xlsx"))
            .unwrap();
    }

    fn write_workbook(path: &Path, title: &str, headers: &[&str], rows: &[Vec<&str>]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, title).unwrap();
        for (col, name) in headers.iter().enumerate() {
            sheet.write_string(1, col as u16, *name).unwrap();
        }
        for (row_index, row) in rows.iter().enumerate() {
            for (col, value) in row.iter().enumerate() {
                sheet
                    .write_string((2 + row_index) as u32, col as u16, *value)
                    .unwrap();
            }
        }
        workbook.save(path).unwrap();
    }

    /// 按数据组标准表头（前25列固定 + 该组的尾部字段名）生成表头。
    fn standard_headers(tail: &[TailField]) -> Vec<&'static str> {
        FRONT_HEADERS
            .iter()
            .copied()
            .chain(tail.iter().map(|f| f.synonyms[0]))
            .collect()
    }

    /// 按`APPLIANCE_TAIL`顺序生成一行示例数据；两个`图片1`用不同值验证按位置区分。
    fn appliance_row<'a>(uuid: &'a str, merchant_no: &'a str, order_no: &'a str) -> Vec<&'a str> {
        vec![
            uuid,
            merchant_no,
            "商户甲",
            order_no,
            "20260107",
            "100.00",
            "REF001",
            "模版A",
            "已上传",
            "描述文本",
            "2026-09-14 10:18:09",
            "2026-09-14 10:20:00",
            "T001",
            "STORE001",
            "分店甲",
            "地区甲",
            "详细地址甲",
            "110000",
            "13800000000",
            "INV001",
            "3000,00",
            "购买方甲",
            "PIC_FIRST",
            "SN0001",
            "是",
            "PIC_SECOND",
            "PIC2",
            "PIC3",
            "PIC4",
            "IMG5",
            "IMG6",
            "IMG7",
            "IMG8",
            "IMG9",
            "IMG10",
            "IMG11",
            "IMG12",
            "IMG13",
            "IMG14",
            "IMG15",
            "2026-09-14 12:00:00",
            "备注甲",
            "EEG甲",
            "LOG001",
            "ERP001",
            "ocr甲",
            "状态甲",
            "标记甲",
            "是",
            "否",
            "收件人甲",
            "PC001",
            "",
            "商品甲",
            "品类甲",
            "否",
            "空调信息甲",
            "20260109",
        ]
    }

    /// 按`DIGITAL_TAIL`顺序生成一行示例数据。
    fn digital_row<'a>(uuid: &'a str, merchant_no: &'a str, order_no: &'a str) -> Vec<&'a str> {
        vec![
            uuid,
            merchant_no,
            "商户乙",
            order_no,
            "20260108",
            "200.00",
            "REF002",
            "模版B",
            "已上传",
            "描述文本2",
            "2026-09-15 11:00:00",
            "2026-09-15 11:05:00",
            "T002",
            "STORE002",
            "分店乙",
            "地区乙",
            "详细地址乙",
            "220000",
            "13900000000",
            "INV002",
            "6000,00",
            "购买方乙",
            "PIC_FIRST2",
            "SN0002",
            "否",
            "IMEI0001",
            "IMEI0002",
            "PIC_SECOND2",
            "PIC2",
            "PIC3",
            "PIC4",
            "PIC5",
            "PIC6",
            "IMG7",
            "IMG8",
            "IMG9",
            "IMG10",
            "IMG11",
            "IMG12",
            "IMG13",
            "IMG14",
            "IMG15",
            "2026-09-15 13:00:00",
            "备注乙",
            "LOG002",
            "ERP002",
            "ocr乙",
            "状态乙",
            "标记乙",
            "否",
            "是",
            "收件人乙",
            "PC002",
            "",
            "商品乙",
            "旧换类型乙",
            "是",
            "20260110",
        ]
    }

    #[test]
    fn terminal_unpaid_rows_are_blank_and_stably_last_while_paid_rows_count_as_repaid() {
        let dir = unique_temp_path("uploaded-terminal");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[("REF-PAID", "PAID", "", "23.45")]);
        let mut unpaid = appliance_row("U1", "89813015722APT1", "UNPAID");
        unpaid[8] = "审核终止";
        let mut paid = appliance_row("U2", "89813015722APT1", "PAID");
        paid[8] = "审核终止";
        let mut ordinary = appliance_row("U3", "89813015722APT1", "NORMAL");
        ordinary[8] = "核销成功";
        let mut unpaid2 = appliance_row("U4", "89813015722APT1", "UNPAID2");
        unpaid2[8] = "审核终止";
        write_workbook(
            &dir.join("MER_89813015722APT1_test.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[unpaid, paid, ordinary, unpaid2],
        );
        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table
                .rows
                .iter()
                .map(|r| r.values[3].text_or_empty())
                .collect::<Vec<_>>(),
            ["PAID", "NORMAL", "UNPAID", "UNPAID2"]
        );
        assert_eq!(table.rows[0].values[8], Value::Text("已回款".into()));
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("23.45".parse().unwrap())
        );
        assert_eq!(table.rows[1].values[8], Value::Text("待审核".into()));
        for row in &table.rows[2..] {
            assert_eq!(row.values[8], Value::Text("审核终止".into()));
            assert_eq!(row.values[58], Value::Empty);
            assert_eq!(row.fill, None);
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn ambiguous_reference_amount_does_not_use_invoice_and_terminal_stays_blank() {
        let dir = unique_temp_path("uploaded-reference-ambiguity");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(
            &dir,
            &[
                ("REF001", "ONE", "INV001", "10"),
                ("REF001", "TWO", "INV002", "20"),
            ],
        );
        let ordinary = appliance_row("U1", "89813015722APT1", "NOHIT");
        let mut terminal = appliance_row("U2", "89813015722APT1", "NOHIT2");
        terminal[8] = "审核终止";
        write_workbook(
            &dir.join("MER_89813015722APT1_test.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[terminal, ordinary],
        );
        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[8], Value::Text("已上传".into()));
        assert_eq!(table.rows[0].values[58], Value::Decimal(Decimal::from(15)));
        assert_eq!(table.rows[1].values[8], Value::Text("审核终止".into()));
        assert_eq!(table.rows[1].values[58], Value::Empty);
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn matches_filename_checks_merchant_prefix_and_extension() {
        assert!(matches_filename(
            "MER_89813014812B06R_20260914101809_yjhx.xlsx",
            "89813014812B06R"
        ));
        assert!(matches_filename(
            "MER_89813014812B06R_anything.xlsx",
            "89813014812B06R"
        ));
        assert!(matches_filename(
            "MER_89813015722APT1_20261001105241_yjhx.xlsx",
            "89813015722APT1"
        ));
        assert!(!matches_filename(
            "MER_89813015722APT1_20260914101809_yjhx.xlsx",
            "89813014812B06R"
        ));
        assert!(matches_filename(
            "MER_89813014812B06R_20260914101809_yjhx.xls",
            "89813014812B06R"
        ));
    }

    #[test]
    fn digital_job_reads_59_columns_and_parses_typed_fields() {
        let dir = unique_temp_path("uploaded-digital-happy-path");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_digital_fixture(&dir, &[]); // 回款明细无命中，补贴金额留空
        let mut headers = standard_headers(&DIGITAL_TAIL);
        let mut row = digital_row("UUID-1", "89813014812B06R", "ORDER-1");
        headers.swap(0, 42);
        row.swap(0, 42);
        headers.insert(5, "新增列");
        row.insert(5, "无关值");
        write_workbook(
            &dir.join("MER_89813014812B06R_20260914101809_yjhx.xlsx"),
            "以旧换新数据[手机/其他3C]",
            &headers,
            &[row],
        );

        let table = UPLOADED_DIGITAL.run(&dir).unwrap();

        assert_eq!(table.columns.len(), 59);
        assert_eq!(table.rows.len(), 1);
        let values = &table.rows[0].values;
        assert_eq!(values[0], Value::Text("UUID-1".to_string()));
        assert!(matches!(values[4], Value::Date(_))); // 交易日期
        assert!(matches!(values[10], Value::DateTime(_))); // 提交时间
        assert!(matches!(values[42], Value::DateTime(_))); // 签收时间
        assert!(matches!(values[57], Value::Date(_))); // 开票日期
        assert_eq!(values[20], Value::Text("6000,00".to_string())); // 发票金额：原样保留，不解析为数值
        assert_eq!(values[25], Value::Text("IMEI0001".to_string()));
        assert_eq!(values[26], Value::Text("IMEI0002".to_string()));
        // 两个“图片1”按位置区分，取值不同。
        assert_eq!(values[22], Value::Text("PIC_FIRST2".to_string()));
        assert_eq!(values[27], Value::Text("PIC_SECOND2".to_string()));
        assert_eq!(values[8], Value::Text("已上传".to_string())); // 未命中回款明细，状态保持原值
        // 补贴金额：未命中时按“交易金额×15%”估算；digital_row 交易金额为 200.00 → 30.00。
        assert_eq!(values[58], Value::Decimal("30.00".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn appliance_job_has_59_columns_and_ignores_digital_files() {
        let dir = unique_temp_path("uploaded-appliance-happy-path");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]); // 回款明细无命中，补贴金额留空
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-2", "89813015722APT1", "ORDER-2")],
        );
        // 数码商户的文件必须被家电、电脑数据组忽略。
        write_workbook(
            &dir.join("MER_89813014812B06R_20260914101809_yjhx.xlsx"),
            "数码",
            &standard_headers(&DIGITAL_TAIL),
            &[digital_row("UUID-3", "89813014812B06R", "ORDER-3")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();

        assert_eq!(table.columns.len(), 59);
        assert_eq!(table.rows.len(), 1);
        let values = &table.rows[0].values;
        assert_eq!(values[0], Value::Text("UUID-2".to_string()));
        assert_eq!(values[2], Value::Text("商户甲".to_string())); // 商户名称
        assert!(matches!(values[40], Value::DateTime(_))); // 签收时间（家电结构无 IMEI，位置在40）
        assert_eq!(values[20], Value::Text("3000,00".to_string())); // 发票金额
        assert_eq!(values[22], Value::Text("PIC_FIRST".to_string()));
        assert_eq!(values[25], Value::Text("PIC_SECOND".to_string()));
        // 补贴金额：未命中时按“交易金额×15%”估算；appliance_row 交易金额为 100.00 → 15.00。
        assert_eq!(values[58], Value::Decimal("15.00".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    /// 已知的“电脑”工作表变体：第26列多出`电脑类型`（不输出）、第5张图片改名为`图片5`
    /// （而非`img5`），且没有`airConditionerKitInfo`。必须仍能按名称正确映射到统一输出
    /// 结构，缺失字段留空而不是终止处理。
    #[test]
    fn maps_computer_variant_sheet_by_name_and_leaves_missing_field_blank() {
        let dir = unique_temp_path("uploaded-computer-variant");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);

        let mut headers = standard_headers(&APPLIANCE_TAIL);
        headers.insert(FRONT_LEN, "电脑类型"); // 不属于统一表头的额外字段
        let img5_pos = headers.iter().position(|h| *h == "img5").unwrap();
        headers[img5_pos] = "图片5"; // “电脑”表使用的同义名称
        let ac_pos = headers
            .iter()
            .position(|h| *h == "airConditionerKitInfo")
            .unwrap();
        headers.remove(ac_pos); // “电脑”表没有此字段

        // 行数据与表头做相同的插入/删除，值随其原字段一起移动，位置始终对应正确的表头。
        let mut row = appliance_row("UUID-PC", "89813015722APT1", "ORDER-PC");
        row.insert(FRONT_LEN, "电脑类型值");
        row.remove(ac_pos);

        write_workbook(
            &dir.join("MER_89813015722APT1_20260914102100_yjhx.xlsx"),
            "电脑",
            &headers,
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 1);
        let values = &table.rows[0].values;
        assert_eq!(values[0], Value::Text("UUID-PC".to_string()));
        assert_eq!(values[29], Value::Text("IMG5".to_string())); // img5 通过同义名称“图片5”映射
        assert_eq!(values[56], Value::Empty); // airConditionerKitInfo 缺失，留空
        assert!(matches!(values[57], Value::Date(_))); // 开票日期仍正确映射

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn preserves_merchant_mismatch_between_filename_and_row() {
        let dir = unique_temp_path("uploaded-merchant-mismatch");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-5", "89813014812B06R", "ORDER-5")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 1);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn recognizes_autonomous_headers_after_columns_move() {
        let mut header: Vec<_> = AUTONOMOUS_HEADERS
            .iter()
            .map(|name| name.to_string())
            .collect();
        header.reverse();
        header.insert(1, "新增列".into());
        assert!(is_autonomous_header(&header));

        let mut standard: Vec<_> = FRONT_HEADERS.iter().map(|name| name.to_string()).collect();
        standard.push("firstClassCategory".into());
        assert!(!is_autonomous_header(&standard));
    }

    #[test]
    fn rejects_missing_required_front_field() {
        let dir = unique_temp_path("uploaded-header-mismatch");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        let mut headers = standard_headers(&APPLIANCE_TAIL);
        headers[13] = "门店编号"; // 与规定的“分店id”不一致
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &headers,
            &[appliance_row("UUID-6", "89813015722APT1", "ORDER-6")],
        );

        let error = UPLOADED_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn preserves_duplicate_uuid_across_files() {
        let dir = unique_temp_path("uploaded-duplicate-uuid");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-SAME", "89813015722APT1", "ORDER-8")],
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101900_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-SAME", "89813015722APT1", "ORDER-9")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 2);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn preserves_whole_sheet_duplicate_export_across_files() {
        let dir = unique_temp_path("uploaded-duplicate-sheet");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        let rows = [appliance_row("UUID-DUP", "89813015722APT1", "ORDER-10")];
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &rows,
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101900_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &rows,
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 2);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn unparseable_date_falls_back_to_original_text() {
        let dir = unique_temp_path("uploaded-bad-date");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        let mut row = appliance_row("UUID-11", "89813015722APT1", "ORDER-11");
        row[4] = "不是日期";

        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[4], Value::Text("不是日期".to_string()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_nothing_matches() {
        let dir = unique_temp_path("uploaded-no-input");
        std::fs::create_dir_all(&dir).unwrap();

        let error = UPLOADED_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_refund_source_missing() {
        let dir = unique_temp_path("uploaded-missing-refund");
        std::fs::create_dir_all(&dir).unwrap();
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row(
                "UUID-NOREFUND",
                "89813015722APT1",
                "ORDER-NOREFUND",
            )],
        );

        // 回款明细家电电脑样本文件缺失：必须停止，不得让补贴金额列全部留空后继续输出。
        let error = UPLOADED_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn normalizes_listed_status_values_and_keeps_others() {
        assert_eq!(normalize_status("审核通过".to_string()), "审核通过未回款");
        for original in ["同步(已上送)", "暂存", "待同步"] {
            assert_eq!(normalize_status(original.to_string()), "待审核");
        }
        assert_eq!(normalize_status("核销失败".to_string()), "审核失败");
        assert_eq!(normalize_status("待审核".to_string()), "待审核"); // 未列出，原样保留
        assert_eq!(normalize_status("审核失败".to_string()), "审核失败"); // 未列出，原样保留
    }

    #[test]
    fn unmatched_row_gets_normalized_status() {
        let dir = unique_temp_path("uploaded-status-normalize-unmatched");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]); // 无命中
        let mut row = appliance_row("UUID-G", "89813015722APT1", "ORDER-G");
        row[VALUE_COL_STATUS] = "核销失败";
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[VALUE_COL_STATUS],
            Value::Text("审核失败".to_string())
        );
        // 未命中回款明细，按“交易金额×15%”估算补贴金额；appliance_row 交易金额为 100.00 → 15.00。
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("15.00".parse().unwrap())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn blank_row_inside_data_area_is_skipped() {
        let dir = unique_temp_path("uploaded-blank-row");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        let headers = standard_headers(&APPLIANCE_TAIL);
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &headers,
            &[
                appliance_row("UUID-1", "89813015722APT1", "ORDER-1"),
                vec![""; headers.len()],
                appliance_row("UUID-2", "89813015722APT1", "ORDER-2"),
            ],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table
                .rows
                .iter()
                .map(|row| row.values[VALUE_COL_ORDER_NO].clone())
                .collect::<Vec<_>>(),
            [
                Value::Text("ORDER-1".to_string()),
                Value::Text("ORDER-2".to_string())
            ]
        );
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn refund_match_overrides_normalized_status_with_already_repaid() {
        let dir = unique_temp_path("uploaded-status-normalize-then-match");
        std::fs::create_dir_all(&dir).unwrap();
        // 命中回款明细时“已回款”须覆盖归并结果，即使原状态在归并表中。
        write_refund_appliance_fixture(&dir, &[("NOMATCH-REF", "ORDER-H", "NOMATCH-INV", "9.99")]);
        let mut row = appliance_row("UUID-H", "89813015722APT1", "ORDER-H");
        row[VALUE_COL_STATUS] = "审核通过";
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[VALUE_COL_STATUS],
            Value::Text("已回款".to_string())
        );
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("9.99".parse().unwrap())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn estimate_subsidy_applies_ratio_and_cap() {
        let amount = Value::Decimal("1000.00".parse().unwrap());
        assert_eq!(
            estimate_subsidy(&amount, Decimal::new(150000, 2)),
            Some("150.00".parse().unwrap())
        );
        let big_amount = Value::Decimal("20000.00".parse().unwrap());
        assert_eq!(
            estimate_subsidy(&big_amount, Decimal::new(150000, 2)),
            Some("1500.00".parse().unwrap())
        );
        // 99.90 × 15% = 14.985：逢五进一，银行家舍入会得到 14.98。
        let midpoint = Value::Decimal("99.90".parse().unwrap());
        assert_eq!(
            estimate_subsidy(&midpoint, Decimal::new(150000, 2)),
            Some("14.99".parse().unwrap())
        );
        assert_eq!(
            estimate_subsidy(&Value::Empty, Decimal::new(150000, 2)),
            None
        );
    }

    #[test]
    fn caps_estimated_subsidy_at_appliance_limit() {
        let dir = unique_temp_path("uploaded-refund-estimate-cap-appliance");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]); // 无命中，走估算
        let mut row = appliance_row("UUID-I", "89813015722APT1", "ORDER-I");
        row[VALUE_COL_TRANSACTION_AMOUNT] = "20000.00"; // ×15%=3000.00，超过家电电脑封顶1500
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("1500.00".parse().unwrap())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn caps_estimated_subsidy_at_digital_limit() {
        let dir = unique_temp_path("uploaded-refund-estimate-cap-digital");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_digital_fixture(&dir, &[]); // 无命中，走估算
        let mut row = digital_row("UUID-J", "89813014812B06R", "ORDER-J");
        row[VALUE_COL_TRANSACTION_AMOUNT] = "10000.00"; // ×15%=1500.00，超过数码封顶500
        write_workbook(
            &dir.join("MER_89813014812B06R_20260914101809_yjhx.xlsx"),
            "数码",
            &standard_headers(&DIGITAL_TAIL),
            &[row],
        );

        let table = UPLOADED_DIGITAL.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("500.00".parse().unwrap())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn leaves_subsidy_empty_when_transaction_amount_missing_and_unmatched() {
        let dir = unique_temp_path("uploaded-refund-estimate-missing-amount");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]); // 无命中
        let mut row = appliance_row("UUID-K", "89813015722APT1", "ORDER-K");
        row[VALUE_COL_TRANSACTION_AMOUNT] = ""; // 交易金额缺失，无法估算
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[58], Value::Empty);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn order_no_match_replaces_status_and_fills_subsidy_amount() {
        let dir = unique_temp_path("uploaded-refund-order-hit");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[("NOMATCH-REF", "ORDER-A", "NOMATCH-INV", "88.88")]);
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-A", "89813015722APT1", "ORDER-A")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[VALUE_COL_STATUS], Value::Text("已回款".to_string()));
        assert_eq!(values[58], Value::Decimal("88.88".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn falls_back_to_reference_when_order_no_has_no_hit() {
        let dir = unique_temp_path("uploaded-refund-reference-fallback");
        std::fs::create_dir_all(&dir).unwrap();
        // 商户订单号在回款明细中查无，须降级到检索参考号（次键）；REF001 是 appliance_row
        // 固定写入的检索参考号。
        write_refund_appliance_fixture(
            &dir,
            &[("REF001", "NOMATCH-ORDER", "NOMATCH-INV", "12.34")],
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-B", "89813015722APT1", "ORDER-B")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[VALUE_COL_STATUS], Value::Text("已回款".to_string()));
        assert_eq!(values[58], Value::Decimal("12.34".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn does_not_use_invoice_no_for_refund_matching() {
        let dir = unique_temp_path("uploaded-refund-invoice-fallback");
        std::fs::create_dir_all(&dir).unwrap();
        // 仅发票号命中时仍按未匹配处理。
        write_refund_appliance_fixture(
            &dir,
            &[("NOMATCH-REF", "NOMATCH-ORDER", "INV001", "56.70")],
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-C", "89813015722APT1", "ORDER-C")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[VALUE_COL_STATUS], Value::Text("已上传".to_string()));
        assert_eq!(values[58], Value::Decimal("15.00".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn order_no_match_takes_priority_over_reference_and_invoice_no() {
        let dir = unique_temp_path("uploaded-refund-priority");
        std::fs::create_dir_all(&dir).unwrap();
        // 三个键各自命中不同的补贴金额：主键（订单号）命中的值必须胜出。
        write_refund_appliance_fixture(
            &dir,
            &[
                ("NOMATCH-REF", "ORDER-D", "NOMATCH-INV", "1.00"), // 订单号命中
                ("REF001", "NOMATCH-ORDER-1", "NOMATCH-INV-1", "2.00"), // 检索参考号命中
                ("NOMATCH-REF-2", "NOMATCH-ORDER-2", "INV001", "3.00"), // 发票号码命中
            ],
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-D", "89813015722APT1", "ORDER-D")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[58],
            Value::Decimal("1.00".parse().unwrap())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn uses_last_normal_refund_after_merchant_order_grouping() {
        let dir = unique_temp_path("uploaded-refund-ambiguous");
        std::fs::create_dir_all(&dir).unwrap();
        // 同商户订单号先由回款任务归组，只有最后一条进入正常匹配区域。
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        for (col, name) in REFUND_APPLIANCE_HEADER.iter().enumerate() {
            sheet.write_string(0, col as u16, *name).unwrap();
        }
        let rows: [[&str; 19]; 3] = [
            [
                "批次1",
                "NOMATCH-REF-1",
                "ORDER-E",
                "TXN-1",
                "企业甲",
                "89813015722APT1",
                "0.00",
                "100.00",
                "90.00",
                "1.00",
                "0.15",
                "SN001",
                "地区甲",
                "CODE001",
                "一级",
                "品类甲",
                "商品甲",
                "NOMATCH-INV-1",
                "ID001",
            ],
            [
                "批次1",
                "NOMATCH-REF-2",
                "ORDER-E",
                "TXN-2",
                "企业甲",
                "89813015722APT1",
                "0.00",
                "100.00",
                "90.00",
                "2.00",
                "0.15",
                "SN001",
                "地区甲",
                "CODE001",
                "一级",
                "品类甲",
                "商品甲",
                "NOMATCH-INV-2",
                "ID001",
            ],
            [
                "批次1",
                "REF001",
                "NOMATCH-ORDER",
                "TXN-3",
                "企业甲",
                "89813015722APT1",
                "0.00",
                "100.00",
                "90.00",
                "3.00",
                "0.15",
                "SN001",
                "地区甲",
                "CODE001",
                "一级",
                "品类甲",
                "商品甲",
                "NOMATCH-INV-3",
                "ID001",
            ],
        ];
        for (index, row) in rows.iter().enumerate() {
            let excel_row = (1 + index) as u32;
            for (col, value) in row.iter().enumerate() {
                sheet.write_string(excel_row, col as u16, *value).unwrap();
            }
        }
        workbook
            .save(dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"))
            .unwrap();
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-E", "89813015722APT1", "ORDER-E")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[VALUE_COL_STATUS], Value::Text("已回款".to_string()));
        assert_eq!(values[58], Value::Decimal("2.00".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn excludes_pink_sunk_refund_records_from_matching_pool() {
        let dir = unique_temp_path("uploaded-refund-pink-excluded");
        std::fs::create_dir_all(&dir).unwrap();
        // 两条回款明细共享同一商户订单号（交易订单号留空，按7.5.1节分组依据降级到商户
        // 订单号）；补贴金额合计为0，按7.5.2节整组沉底并标记粉色，不得进入匹配索引。
        write_refund_appliance_fixture(
            &dir,
            &[
                ("NOMATCH-REF-1", "ORDER-F", "NOMATCH-INV-1", "10.00"),
                ("NOMATCH-REF-2", "ORDER-F", "NOMATCH-INV-2", "-10.00"),
            ],
        );
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &standard_headers(&APPLIANCE_TAIL),
            &[appliance_row("UUID-F", "89813015722APT1", "ORDER-F")],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[VALUE_COL_STATUS], Value::Text("已上传".to_string())); // 未命中，状态保持原值
        // 沉底记录不参与匹配，按“交易金额×15%”估算补贴金额；appliance_row 交易金额为 100.00 → 15.00。
        assert_eq!(values[58], Value::Decimal("15.00".parse().unwrap()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_unallowed_merchant_mer_filename_in_input_dir() {
        let dir = unique_temp_path("uploaded-unallowed-merchant-file");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_digital_fixture(&dir, &[]);
        write_workbook(
            &dir.join("MER_89813014812B1L3_20260914101809_yjhx.xlsx"),
            "数码",
            &standard_headers(&DIGITAL_TAIL),
            &[digital_row("UUID-1", "89813014812B1L3", "ORDER-1")],
        );

        let error = UPLOADED_DIGITAL.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn preserves_row_merchant_mismatch_with_config() {
        let dir = unique_temp_path("uploaded-merchant-mismatch-row");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_digital_fixture(&dir, &[]);
        write_workbook(
            &dir.join("MER_89813014812B06R_20260914101809_yjhx.xlsx"),
            "数码",
            &standard_headers(&DIGITAL_TAIL),
            &[digital_row("UUID-1", "89813015722APT1", "ORDER-1")],
        );

        let table = UPLOADED_DIGITAL.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 1);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn appliance_job_reads_autonomous_category_sheet() {
        let dir = unique_temp_path("uploaded-appliance-autonomous-category");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);

        let normal = appliance_row("UUID-AUTO", "89813015722APT1", "ORDER-AUTO");
        let mut row = vec![""; AUTONOMOUS_HEADERS.len()];
        row[..23].copy_from_slice(&normal[..23]);
        row[37] = "2026-09-15 13:00:00"; // 签收时间
        row[38] = "30.00"; // subsideAmt
        row[43] = "PIC_SECOND_AUTO"; // 第二个 图片1
        row[58] = "SN-AUTO"; // S/N码
        row[60] = "备注自主品类";
        row[75] = "ocr自动";
        row[76] = "状态自动";
        row[77] = "标记自动";
        row[78] = "是";
        row[79] = "20260110";
        row[81] = "否";
        let mut headers = AUTONOMOUS_HEADERS.to_vec();
        headers.swap(23, 58);
        row.swap(23, 58);
        headers.insert(0, "新增列");
        row.insert(0, "无关值");
        write_workbook(
            &dir.join("MER_89813015722APT1_20260928132906_yjhx.xlsx"),
            "自主品类",
            &headers,
            &[row],
        );

        let table = UPLOADED_APPLIANCE.run(&dir).unwrap();
        let values = &table.rows[0].values;
        assert_eq!(values[23], Value::Text("SN-AUTO".to_string()));
        assert_eq!(values[24], Value::Empty);
        assert_eq!(values[25], Value::Text("PIC_SECOND_AUTO".to_string()));
        assert!(matches!(values[40], Value::DateTime(_)));
        assert_eq!(values[41], Value::Text("备注自主品类".to_string()));
        assert_eq!(values[44], Value::Empty);
        assert!(matches!(values[57], Value::Date(_)));

        std::fs::remove_dir_all(&dir).unwrap();
    }
    #[test]
    fn duplicate_names_and_synonyms_report_actual_columns() {
        let dir = unique_temp_path("uploaded-duplicate-headers");
        std::fs::create_dir(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        let path = dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx");
        for duplicate in ["img5", "图片5", "图片1"] {
            let mut headers = standard_headers(&APPLIANCE_TAIL);
            headers.push(duplicate);
            write_workbook(&path, "电脑", &headers, &[]);
            let error = UPLOADED_APPLIANCE.run(&dir).unwrap_err().to_string();
            assert!(
                error.contains(path.file_name().unwrap().to_str().unwrap()),
                "{error}"
            );
            assert!(
                error.contains("Sheet1") && error.contains("候选列位置"),
                "{error}"
            );
            assert!(error.contains("59"), "{error}");
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn appliance_references_by_order_rejects_conflicting_references() {
        let dir = unique_temp_path("uploaded-order-ref-conflict");
        std::fs::create_dir(&dir).unwrap();
        let headers = standard_headers(&APPLIANCE_TAIL);
        let mut row1 = appliance_row("UUID-1", "89813015722APT1", "ORD-1");
        row1[VALUE_COL_REFERENCE] = "11111111111N";
        let mut row2 = appliance_row("UUID-2", "89813015722APT1", "ORD-1");
        row2[VALUE_COL_REFERENCE] = "22222222222N";
        write_workbook(
            &dir.join("MER_89813015722APT1_20260914101809_yjhx.xlsx"),
            "家电",
            &headers,
            &[row1, row2],
        );

        let error = appliance_references_by_order(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Data { .. }), "{error}");
        assert!(error.to_string().contains("ORD-1"), "{error}");
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn uploaded_matches_same_year_smart_home_by_merchant_and_rejects_broken_smart_home() {
        let dir = unique_temp_path("uploaded-smart-home");
        std::fs::create_dir_all(&dir).unwrap();
        write_refund_appliance_fixture(&dir, &[]);
        write_refund_digital_fixture(&dir, &[]);

        // 家电与数码已上传各有一条“审核通过”记录，主回款均未命中，需靠同年份智能家居命中。
        let app_headers = standard_headers(&APPLIANCE_TAIL);
        let mut app_row = appliance_row("UUID-APP", MERCHANT_APPLIANCE, "ORD-SH-APP");
        app_row[VALUE_COL_REFERENCE] = "REF-SH-APP";
        app_row[VALUE_COL_STATUS] = "审核通过";
        app_row[VALUE_COL_TRANSACTION_AMOUNT] = "2000.00";
        write_workbook(
            &dir.join("MER_89813015722APT1_20261228_yjhx.xlsx"),
            "自主品类",
            &app_headers,
            &[app_row],
        );
        let dig_headers = standard_headers(&DIGITAL_TAIL);
        let mut dig_row = digital_row("UUID-DIG", MERCHANT_DIGITAL, "ORD-SH-DIG");
        dig_row[VALUE_COL_REFERENCE] = "REF-SH-DIG";
        dig_row[VALUE_COL_STATUS] = "审核通过";
        dig_row[VALUE_COL_TRANSACTION_AMOUNT] = "799.00";
        write_workbook(
            &dir.join("MER_89813014812B06R_20261228_yjhx.xlsx"),
            "自主品类",
            &dig_headers,
            &[dig_row],
        );

        let sh_headers = [
            "拨付批次",
            "商户订单号",
            "参考号",
            "销售企业名称",
            "商户编号",
            "商品编码",
            "销售金额",
            "补贴金额",
            "SN码",
            "所在地区",
            "类别",
            "商品名称",
            "发票号码",
        ];
        let write_sh = |filename: &str, rows: &[&[&str]]| {
            let mut book = Workbook::new();
            let ws = book.add_worksheet();
            ws.set_name("智能家居批次").unwrap();
            for (c, h) in sh_headers.iter().enumerate() {
                ws.write_string(0, c as u16, *h).unwrap();
            }
            for (r, row) in rows.iter().enumerate() {
                for (c, v) in row.iter().enumerate() {
                    ws.write_string(1 + r as u32, c as u16, *v).unwrap();
                }
            }
            book.save(dir.join(filename)).unwrap();
        };

        // 2025 智能家居不应命中 2026 主回款。
        write_sh(
            "2025智能家居.xlsx",
            &[&[
                "B0",
                "ORD-SH-APP",
                "REF-SH-APP",
                "企业",
                MERCHANT_APPLIANCE,
                "C1",
                "2000",
                "254.85",
                "SN1",
                "石家庄",
                "JZ79-烟机",
                "商品",
                "INV1",
            ]],
        );
        let before = UPLOADED_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            before.rows[0].values[VALUE_COL_STATUS],
            Value::Text("审核通过未回款".into())
        );

        // 放入同年份 2026智能家居.xlsx：按商编分别命中家电与数码。
        write_sh(
            "2026智能家居.xlsx",
            &[
                &[
                    "B1",
                    "ORD-SH-APP",
                    "REF-SH-APP",
                    "企业",
                    MERCHANT_APPLIANCE,
                    "C1",
                    "2000",
                    "254.85",
                    "SN1",
                    "石家庄",
                    "JZ79-烟机",
                    "商品",
                    "INV1",
                ],
                &[
                    "B1",
                    "ORD-SH-DIG",
                    "REF-SH-DIG",
                    "企业",
                    MERCHANT_DIGITAL,
                    "C2",
                    "799",
                    "119.85",
                    "SN2",
                    "石家庄",
                    "JZ33-智能耳机",
                    "耳机",
                    "INV2",
                ],
            ],
        );
        let mut ctx = PipelineContext::new();
        let app_table = UPLOADED_APPLIANCE.run_in_context(&dir, &mut ctx).unwrap();
        assert_eq!(
            app_table.rows[0].values[VALUE_COL_STATUS],
            Value::Text("已回款".into())
        );
        assert_eq!(
            app_table.rows[0].values[58],
            Value::Decimal(Decimal::new(25485, 2))
        );
        let dig_table = UPLOADED_DIGITAL.run_in_context(&dir, &mut ctx).unwrap();
        assert_eq!(
            dig_table.rows[0].values[VALUE_COL_STATUS],
            Value::Text("已回款".into())
        );
        assert_eq!(
            dig_table.rows[0].values[58],
            Value::Decimal(Decimal::new(11985, 2))
        );

        // 同年份 2026智能家居.xlsx 结构损坏时，已上传必须报错终止，不得静默退回估算。
        let mut broken = Workbook::new();
        broken
            .add_worksheet()
            .write_string(0, 0, "拨付批次")
            .unwrap();
        broken.save(dir.join("2026智能家居.xlsx")).unwrap();
        assert!(UPLOADED_APPLIANCE.run(&dir).is_err());
        assert!(UPLOADED_DIGITAL.run(&dir).is_err());

        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn appliance_references_by_order_trims_reference_whitespace_before_conflict_check() {
        let dir = unique_temp_path("uploaded-ref-trim");
        std::fs::create_dir_all(&dir).unwrap();
        let headers = standard_headers(&APPLIANCE_TAIL);
        let mut row1 = appliance_row("UUID-1", MERCHANT_APPLIANCE, "ORD-1");
        row1[VALUE_COL_REFERENCE] = "16867252734N";
        let mut row2 = appliance_row("UUID-2", MERCHANT_APPLIANCE, " ORD-1 ");
        row2[VALUE_COL_REFERENCE] = " 16867252734N ";
        write_workbook(
            &dir.join(format!("MER_{MERCHANT_APPLIANCE}_1.xlsx")),
            "家电",
            &headers,
            &[row1],
        );
        write_workbook(
            &dir.join(format!("MER_{MERCHANT_APPLIANCE}_2.xlsx")),
            "家电",
            &headers,
            &[row2],
        );
        let refs = appliance_references_by_order(&dir).unwrap();
        assert_eq!(refs.get("ORD-1").map(String::as_str), Some("16867252734N"));
        std::fs::remove_dir_all(dir).unwrap();
    }
}
