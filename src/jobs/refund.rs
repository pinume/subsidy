use std::collections::{HashMap, HashSet};
use std::path::{Path, PathBuf};
use std::rc::Rc;
use std::str::FromStr;

use rust_decimal::Decimal;
use rust_decimal::prelude::FromPrimitive;

use crate::io::paths::{excel_stem, list_excel_files};
use crate::io::xlsx_reader::{RawCell, SheetGrid, for_each_sheet};
use crate::model::{Column, ColumnType, DecimalScale, Fill, ProcessError, Row, Table, Value};

use super::{
    ALLOWED_MERCHANTS, Category, Job, MERCHANT_APPLIANCE, MERCHANT_DIGITAL, MultiValueIndex,
    PipelineContext, PriorityOutcome, amount_value, cell_amount, cell_text, data_error,
    pick_latest, resolve_synonym_column, text_value,
};

pub(crate) const OUTPUT_FIELDS: [&str; 24] = [
    "拨付批次",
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
    "退回原因",
    "原拨付批次",
];

const COLUMN_TYPES: [ColumnType; 24] = [
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Decimal(DecimalScale::Two),
    ColumnType::Decimal(DecimalScale::Two),
    ColumnType::Decimal(DecimalScale::Two),
    ColumnType::Decimal(DecimalScale::Two),
    ColumnType::Ratio,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Decimal(DecimalScale::Two),
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
    ColumnType::Text,
];

// 24 列固定顺序中的关键索引（0 基）。
const REFERENCE: usize = 2;
const MERCHANT_ORDER: usize = 3;
const OTHER_PAYMENT: usize = 7;
const SUBSIDY_AMOUNT: usize = 10;
const RATIO: usize = 11;
const DEALER_CODE: usize = 6; // 核销商编

struct RefundConfig {
    category: Category,
    title: &'static str,
    output_stem: &'static str,
    /// 文件名后缀，如`年家电类以旧换新补贴明细已经回款下发.xlsx`；前面须为 4 位数字年份。
    filename_suffix: &'static str,
    short_filename_suffix: &'static str,
    /// 每个统一字段（按 24 列顺序）对应的已确认同义源字段名候选集合。
    field_synonyms: [&'static [&'static str]; 24],
    /// 判定"批次明细表"的基础字段索引；缺失任一项即为待映射异常，终止处理。
    required_indices: &'static [usize],
    /// 只保留`核销商编`精确等于集合中任一商户号的明细行，其余门店编码的记录在读取阶段即排除，
    /// 不参与后续合并、去重或输出。
    dealer_codes: &'static [&'static str],
}

const APPLIANCE_SYNONYMS: [&[&str]; 24] = [
    &["拨付批次"],
    &["交易完成时间"],
    &["交易参考号"],
    &["商户订单号"],
    &["交易订单号"],
    &["销方名称", "销售企业名称"],
    &["商户编号", "核销商编", "商户号", "经销商编号"],
    &["其他支付"],
    &["应收销售金额", "销售金额"],
    &["实收销售金额"],
    &["补贴金额"],
    &["补贴比例"],
    &["SN码"],
    &["所在地区"],
    &["商品编码"],
    &["能耗等级"],
    &["编码品类"],
    &["商品名称"],
    &["发票金额"],
    &["发票号"],
    &["发票头/购买方名称"],
    &["ID"],
    &["退回原因"],
    &["原拨付批次"],
];

const APPLIANCE_REQUIRED: [usize; 19] = [
    0, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 19, 21,
];

const APPLIANCE_CONFIG: RefundConfig = RefundConfig {
    category: Category::RefundAppliance,
    title: "家电电脑回款明细",
    output_stem: "回款明细家电电脑",
    filename_suffix: "年家电类以旧换新补贴明细已经回款下发",
    short_filename_suffix: "年以旧换新补贴明细",
    field_synonyms: APPLIANCE_SYNONYMS,
    required_indices: &APPLIANCE_REQUIRED,
    dealer_codes: &[MERCHANT_APPLIANCE],
};

const DIGITAL_SYNONYMS: [&[&str]; 24] = [
    &["拨付批次"],
    &["交易完成时间"],
    &["参考号", "交易参考号"],
    &["商户订单号"],
    &["订单号", "交易订单号"],
    &["销方名称", "销售企业名称"],
    &["经销商编号", "商户编号", "核销商编", "商户号"],
    &["其他支付"],
    &["应收销售金额", "销售金额"],
    &["实收销售金额"],
    &["补贴销售金额", "补贴金额"],
    &["补贴比例/补贴限额", "补贴比例"],
    &["SN码"],
    &["所在地区"],
    &["商品编码"],
    &["能耗等级"],
    &["品类", "类别", "编码品类"],
    &["商品明细", "商品名称"],
    &["发票金额"],
    &["发票号码", "发票号"],
    &["发票头/购买方名称"],
    &["ID"],
    &["退回原因"],
    &["原拨付批次"],
];

const DIGITAL_REQUIRED: [usize; 13] = [0, 2, 3, 5, 6, 8, 10, 12, 13, 14, 16, 17, 19];

const DIGITAL_CONFIG: RefundConfig = RefundConfig {
    category: Category::RefundDigital,
    title: "数码回款明细",
    output_stem: "回款明细数码",
    filename_suffix: "年数码补贴明细已经回款下发",
    short_filename_suffix: "年数码补贴明细",
    field_synonyms: DIGITAL_SYNONYMS,
    required_indices: &DIGITAL_REQUIRED,
    dealer_codes: &[MERCHANT_DIGITAL],
};

const SMART_HOME_SUFFIX: &str = "智能家居";

const SMART_HOME_CONFIG: RefundConfig = RefundConfig {
    category: Category::RefundSmartHome,
    title: "智能家居回款明细",
    output_stem: "回款明细智能家居",
    filename_suffix: SMART_HOME_SUFFIX,
    short_filename_suffix: SMART_HOME_SUFFIX,
    field_synonyms: DIGITAL_SYNONYMS,
    required_indices: &DIGITAL_REQUIRED,
    dealer_codes: &ALLOWED_MERCHANTS,
};

pub struct RefundJob(&'static RefundConfig);

pub const REFUND_APPLIANCE: RefundJob = RefundJob(&APPLIANCE_CONFIG);
pub const REFUND_DIGITAL: RefundJob = RefundJob(&DIGITAL_CONFIG);
pub const REFUND_SMART_HOME: RefundJob = RefundJob(&SMART_HOME_CONFIG);

impl Job for RefundJob {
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
        let path = source_file(self.0, input_dir)?;
        let (table, sheets) = run_refund_on_file(self.0, &path)?;
        ctx.store_refund_sheets(self.0.category, sheets);
        Ok(table)
    }

    fn run_shared(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Rc<Table>, ProcessError> {
        ctx.cached_table(self.0.category, |ctx| self.run_in_context(input_dir, ctx))
    }

    fn run_optional_shared(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Option<Rc<Table>>, ProcessError> {
        if self.0.category == Category::RefundSmartHome {
            let Some(path) = smart_home_source_file(input_dir)? else {
                return Ok(None);
            };
            ctx.cached_table(Category::RefundSmartHome, |ctx| {
                let (table, sheets) = run_refund_on_file(self.0, &path)?;
                ctx.store_refund_sheets(Category::RefundSmartHome, sheets);
                Ok(table)
            })
            .map(Some)
        } else {
            self.run_shared(input_dir, ctx).map(Some)
        }
    }
}

/// 文件名须为`<4 位年份><后缀>`，如`2026年家电类以旧换新补贴明细已经回款下发.xlsx`。
fn filename_year<'a>(name: &'a str, suffix: &str) -> Option<&'a str> {
    excel_stem(name)?
        .strip_suffix(suffix)
        .filter(|year| year.len() == 4 && year.bytes().all(|b| b.is_ascii_digit()))
}

/// 比例字段：接受十进制数值，或带`%`的文本（按 100 换算为底层比例）。
pub(crate) fn cell_ratio(cell: &RawCell) -> Result<Option<Decimal>, String> {
    match cell {
        RawCell::Empty => Ok(None),
        RawCell::Text(t) if t.trim().is_empty() => Ok(None),
        RawCell::Text(t) => {
            let trimmed = t.trim();
            let (numeric, is_percent) = match trimmed.strip_suffix('%') {
                Some(rest) => (rest.trim(), true),
                None => (trimmed, false),
            };
            let value: Decimal = numeric
                .parse()
                .map_err(|_| format!("文本“{t}”无法解析为比例"))?;
            Ok(Some(if is_percent {
                value / Decimal::from(100)
            } else {
                value
            }))
        }
        RawCell::Int(n) => Ok(Some(Decimal::from(*n))),
        RawCell::Float(f) => Decimal::from_f64(*f)
            .map(Some)
            .ok_or_else(|| format!("数值 {f} 无法转换为比例")),
        other => Err(format!("比例字段出现非数值内容：{other}")),
    }
}

/// 其他支付：把文本`-`原样保留为`Value::Text("-")`，否则按普通数值字段处理。
fn read_other_payment(cell: &RawCell) -> Result<Value, String> {
    if let RawCell::Text(t) = cell
        && t.trim() == "-"
    {
        return Ok(Value::Text("-".to_string()));
    }
    cell_amount(cell).map(amount_value)
}

/// 文本字段：与共享的`cell_text`相比，遇到 Excel 错误值（如`#N/A`）时原样保留为文本，
/// 不终止处理——已确认：源表文本字段可能出现查找失败等错误值，按原样输出，不做推断。
/// `核销商编`已在读取阶段按商户号过滤为匹配值，不会经此路径遇到错误值。
fn cell_text_tolerant(cell: &RawCell) -> Result<String, String> {
    match cell {
        RawCell::Error(_) => Ok(cell.to_string()),
        other => cell_text(other),
    }
}

fn read_row(
    sheet: &BatchSheet<'_>,
    row: &BatchRow<'_>,
    columns: &[Option<u32>],
) -> Result<Vec<Value>, ProcessError> {
    let (file, sheet_name, row_num) = (sheet.file(), sheet.name(), row.row_num());
    let cell_at = |index: usize| columns[index].map_or(RawCell::Empty, |col| row.cell(col));

    let mut values = Vec::with_capacity(24);
    for index in 0..24 {
        let cell = cell_at(index);
        let field = OUTPUT_FIELDS[index];
        let value = if index == OTHER_PAYMENT {
            read_other_payment(&cell).map_err(|detail| {
                data_error(file, sheet_name, row_num, field, cell.to_string(), detail)
            })?
        } else if index == SUBSIDY_AMOUNT {
            let amount = cell_amount(&cell)
                .map_err(|detail| {
                    data_error(file, sheet_name, row_num, field, cell.to_string(), detail)
                })?
                .ok_or_else(|| {
                    data_error(
                        file,
                        sheet_name,
                        row_num,
                        field,
                        cell.to_string(),
                        "补贴金额为空或无法解析，不得参与求和".to_string(),
                    )
                })?;
            Value::Decimal(amount)
        } else if index == RATIO {
            cell_ratio(&cell)
                .map(|ratio| ratio.map_or(Value::Empty, Value::Ratio))
                .map_err(|detail| {
                    data_error(file, sheet_name, row_num, field, cell.to_string(), detail)
                })?
        } else if matches!(COLUMN_TYPES[index], ColumnType::Decimal(_)) {
            cell_amount(&cell).map(amount_value).map_err(|detail| {
                data_error(file, sheet_name, row_num, field, cell.to_string(), detail)
            })?
        } else {
            text_value(cell_text_tolerant(&cell).map_err(|detail| {
                data_error(file, sheet_name, row_num, field, cell.to_string(), detail)
            })?)
        };
        values.push(value);
    }
    Ok(values)
}

fn subsidy_amount(values: &[Value]) -> Decimal {
    match &values[SUBSIDY_AMOUNT] {
        Value::Decimal(amount) => *amount,
        _ => unreachable!("补贴金额在读取阶段已确保为 Decimal"),
    }
}

/// 第 7.5/8.6 节：跨批次统一分组、按补贴金额合计沉底；未沉底记录在前，沉底记录在后，
/// 两个区域内部均保持合并后的原相对顺序。
fn classify_and_sink(records: Vec<Vec<Value>>) -> Vec<Row> {
    let mut groups: HashMap<String, Vec<usize>> = HashMap::new();
    for (index, values) in records.iter().enumerate() {
        if let Value::Text(key) = &values[MERCHANT_ORDER] {
            groups
                .entry(key.trim().to_string())
                .or_default()
                .push(index);
        }
    }

    let mut duplicate_members: HashSet<usize> = HashSet::new();
    let mut sink: HashSet<usize> = HashSet::new();
    for indices in groups.values() {
        if indices.len() < 2 {
            continue;
        }
        duplicate_members.extend(indices.iter().copied());
        let total = indices
            .iter()
            .fold(Decimal::ZERO, |acc, &i| acc + subsidy_amount(&records[i]));
        if total <= Decimal::ZERO {
            sink.extend(indices.iter().copied());
        } else {
            let last = *indices.iter().max().unwrap();
            sink.extend(indices.iter().copied().filter(|&i| i != last));
        }
    }
    for (index, values) in records.iter().enumerate() {
        if !duplicate_members.contains(&index) && subsidy_amount(values) < Decimal::ZERO {
            sink.insert(index);
        }
    }

    let mut normal = Vec::new();
    let mut sunk = Vec::new();
    for (index, values) in records.into_iter().enumerate() {
        if sink.contains(&index) {
            sunk.push(Row {
                values,
                fill: Some(Fill::Pink),
            });
        } else {
            normal.push(Row { values, fill: None });
        }
    }
    normal.into_iter().chain(sunk).collect()
}

fn output_columns() -> Vec<Column> {
    OUTPUT_FIELDS
        .iter()
        .zip(COLUMN_TYPES)
        .map(|(&name, ty)| Column { name, ty })
        .collect()
}

impl RefundJob {
    /// 逐张遍历本类别原始补贴明细的批次表；回款清洗与台账共用同一读取规则。
    /// 优先复用清洗阶段已捕获的本店批次快照，缺失时直接读盘。
    pub(crate) fn for_each_batch_sheet(
        &self,
        input_dir: &Path,
        cached: Option<&[CachedBatchSheet]>,
        mut visit: impl FnMut(&BatchSheet<'_>) -> Result<(), ProcessError>,
    ) -> Result<(), ProcessError> {
        if let Some(sheets) = cached {
            for sheet in sheets {
                visit(&sheet.as_batch_sheet())?;
            }
            return Ok(());
        }
        for_each_batch_sheet(self.0, input_dir, visit)
    }

    /// 统一输出字段（`OUTPUT_FIELDS`）在本类别原始表中的同义源字段；非输出字段返回 `None`。
    pub(crate) fn source_synonyms(&self, field: &str) -> Option<&'static [&'static str]> {
        let index = OUTPUT_FIELDS.iter().position(|name| *name == field)?;
        Some(self.0.field_synonyms[index])
    }
}

/// 清洗阶段捕获的本店原始批次表快照（只保留命中的本店行），供台账直接复用、避免重复读盘。
#[derive(Debug)]
pub(crate) struct CachedBatchSheet {
    file: String,
    name: String,
    header: Vec<String>,
    rows: Vec<(u32, Vec<RawCell>)>,
}

impl CachedBatchSheet {
    fn as_batch_sheet(&self) -> BatchSheet<'_> {
        BatchSheet {
            file: &self.file,
            name: &self.name,
            header: &self.header,
            cells: BatchCells::Cached(&self.rows),
        }
    }
}

/// 原始补贴明细中的一张批次表：已排除`汇总`，已定位表头（§7.1）。
/// 字段映射与必需字段校验由调用方按各自输出完成。
pub(crate) struct BatchSheet<'a> {
    file: &'a str,
    name: &'a str,
    header: &'a [String],
    cells: BatchCells<'a>,
}

enum BatchCells<'a> {
    Live {
        grid: &'a SheetGrid,
        header_row: u32,
    },
    Cached(&'a [(u32, Vec<RawCell>)]),
}

pub(crate) enum BatchRow<'a> {
    Live { grid: &'a SheetGrid, row: u32 },
    Cached { row: u32, cells: &'a [RawCell] },
}

impl BatchRow<'_> {
    pub(crate) fn row_num(&self) -> u32 {
        match self {
            Self::Live { row, .. } | Self::Cached { row, .. } => *row,
        }
    }

    pub(crate) fn cell(&self, col: u32) -> RawCell {
        match self {
            Self::Live { grid, row } => grid.cell(*row, col),
            Self::Cached { cells, .. } => col
                .checked_sub(1)
                .and_then(|idx| cells.get(idx as usize))
                .cloned()
                .unwrap_or(RawCell::Empty),
        }
    }

    /// 该行商户编码（去首尾空白）精确等于`merchant`。
    pub(crate) fn merchant_matches(&self, col: u32, merchant: &str) -> bool {
        self.merchant_matches_any(col, &[merchant])
    }

    /// 该行商户编码（去首尾空白）命中集合中的任一商户号。
    pub(crate) fn merchant_matches_any(&self, col: u32, merchants: &[&str]) -> bool {
        let value = self.cell(col).to_string();
        let trimmed = value.trim();
        merchants.contains(&trimmed)
    }
}

impl BatchSheet<'_> {
    pub(crate) fn file(&self) -> &str {
        self.file
    }

    pub(crate) fn name(&self) -> &str {
        self.name
    }

    /// 实际表头，首尾空白已去除；列位置为 Excel 列号减 1。
    pub(crate) fn header(&self) -> &[String] {
        self.header
    }

    /// 按源顺序遍历表头之后的明细行（缓存快照仅含已命中的本店行）。
    pub(crate) fn for_each_row(
        &self,
        mut visit: impl FnMut(&BatchRow<'_>) -> Result<(), ProcessError>,
    ) -> Result<(), ProcessError> {
        match self.cells {
            BatchCells::Live { grid, header_row } => {
                for row in header_row + 1..=grid.last_value_row().unwrap_or(header_row) {
                    visit(&BatchRow::Live { grid, row })?;
                }
            }
            BatchCells::Cached(rows) => {
                for (row, cells) in rows {
                    visit(&BatchRow::Cached { row: *row, cells })?;
                }
            }
        }
        Ok(())
    }

    pub(crate) fn structure_error(&self, detail: String) -> ProcessError {
        ProcessError::Structure {
            file: self.file.to_string(),
            sheet: self.name.to_string(),
            detail,
        }
    }
}

/// 每张批次表处理完即释放原始单元格区域；`汇总`表不读取。跨表规则由调用方在遍历后执行。
fn for_each_batch_sheet(
    config: &RefundConfig,
    input_dir: &Path,
    visit: impl FnMut(&BatchSheet<'_>) -> Result<(), ProcessError>,
) -> Result<(), ProcessError> {
    let path = source_file(config, input_dir)?;
    for_each_batch_sheet_in_file(config, &path, visit)
}

fn for_each_batch_sheet_in_file(
    config: &RefundConfig,
    path: &Path,
    mut visit: impl FnMut(&BatchSheet<'_>) -> Result<(), ProcessError>,
) -> Result<(), ProcessError> {
    let file = path.file_name().unwrap().to_string_lossy().into_owned();
    let mut batch_sheets = 0usize;
    for_each_sheet(
        path,
        |name| name.trim() != "汇总",
        |grid| {
            batch_sheets += 1;
            let header_row =
                locate_header(&grid, config).map_err(|detail| ProcessError::Structure {
                    file: file.clone(),
                    sheet: grid.name().to_string(),
                    detail,
                })?;
            // 表头首尾空白不计入字段名，与表头定位一致。
            let header: Vec<String> = grid
                .row_texts(header_row)
                .iter()
                .map(|name| name.trim().to_string())
                .collect();
            let sheet = BatchSheet {
                file: &file,
                name: grid.name(),
                header: &header,
                cells: BatchCells::Live {
                    grid: &grid,
                    header_row,
                },
            };
            visit(&sheet)
        },
    )?;
    if batch_sheets == 0 {
        return Err(ProcessError::Structure {
            file,
            sheet: String::new(),
            detail: "工作簿排除“汇总”后缺少任何批次明细工作表".to_string(),
        });
    }
    Ok(())
}

const HEADER_SCAN_ROWS: u32 = 20;

/// §7.1、§8.1：前20行中优先取唯一含`拨付批次`的行（源表第1行可能是缺该字段的模板行，
/// 不与实际表头拼接）；没有时取唯一含已确认商户字段的行。同级多候选或无候选为结构异常。
/// 字段完整性仍由调用方校验。
fn locate_header(sheet: &SheetGrid, config: &RefundConfig) -> Result<u32, String> {
    let merchant_names = config.field_synonyms[DEALER_CODE];
    for names in [&["拨付批次"][..], merchant_names] {
        let rows: Vec<u32> = (1..=HEADER_SCAN_ROWS)
            .filter(|&row| {
                sheet
                    .row_texts(row)
                    .iter()
                    .any(|text| names.contains(&text.trim()))
            })
            .collect();
        match rows.as_slice() {
            [] => continue,
            [row] => return Ok(*row),
            _ => {
                return Err(format!(
                    "前{HEADER_SCAN_ROWS}行中有多行包含字段 {names:?}，无法唯一确定表头行：{rows:?}"
                ));
            }
        }
    }
    Err(format!(
        "前{HEADER_SCAN_ROWS}行中未找到包含“拨付批次”或商户字段 {merchant_names:?} 的表头行"
    ))
}

/// 计算输入目录中主回款表（家电电脑、数码）的最新 4 位年份（若有）。
fn latest_main_refund_year(files: &[PathBuf]) -> Option<u32> {
    files
        .iter()
        .filter_map(|path| {
            let name = path.file_name()?.to_str()?;
            for config in [&APPLIANCE_CONFIG, &DIGITAL_CONFIG] {
                if let Some(year) = filename_year(name, config.filename_suffix)
                    .or_else(|| filename_year(name, config.short_filename_suffix))
                    && let Ok(year) = year.parse::<u32>()
                {
                    return Some(year);
                }
            }
            None
        })
        .max()
}

/// 查找可选的智能家居回款源文件（§11）：
/// 若目录存在主回款表则限定为最新主回款年份（防止混入旧年份），
/// 否则在全部 `yyyy智能家居` 候选中取最新年份；无匹配文件时返回 `Ok(None)`。
pub(crate) fn smart_home_source_file(input_dir: &Path) -> Result<Option<PathBuf>, ProcessError> {
    let files = list_excel_files(input_dir)?;
    let year_filter = latest_main_refund_year(&files);
    let candidates: Vec<_> = files
        .into_iter()
        .filter_map(|path| {
            let name = path.file_name()?.to_str()?;
            let year = filename_year(name, SMART_HOME_SUFFIX)?
                .parse::<u32>()
                .ok()?;
            if year_filter.is_some_and(|expected| year != expected) {
                return None;
            }
            Some((path, year))
        })
        .collect();
    if candidates.is_empty() {
        return Ok(None);
    }
    Ok(Some(pick_latest(candidates)))
}

/// §7.1、§8.1：先比较年份，同年优先选择“已经回款下发”。
fn source_file(config: &RefundConfig, input_dir: &Path) -> Result<PathBuf, ProcessError> {
    if config.category == Category::RefundSmartHome {
        return smart_home_source_file(input_dir)?.ok_or_else(|| ProcessError::NoInput {
            pattern: format!("yyyy{SMART_HOME_SUFFIX}（.xlsx 或 .xls）"),
        });
    }
    let candidates: Vec<_> = list_excel_files(input_dir)?
        .into_iter()
        .filter_map(|path| {
            let name = path.file_name()?.to_str()?;
            let (year, paid_out) = filename_year(name, config.filename_suffix)
                .map(|year| (year, true))
                .or_else(|| {
                    filename_year(name, config.short_filename_suffix).map(|year| (year, false))
                })?;
            let year = year.parse::<u32>().ok()?;
            Some((path, (year, paid_out)))
        })
        .collect();

    if candidates.is_empty() {
        return Err(ProcessError::NoInput {
            pattern: format!(
                "yyyy{} 或 yyyy{}（.xlsx 或 .xls）",
                config.filename_suffix, config.short_filename_suffix
            ),
        });
    }
    Ok(candidates
        .into_iter()
        .max_by_key(|(_, key)| *key)
        .expect("candidates non-empty")
        .0)
}

fn run_refund_on_file(
    config: &RefundConfig,
    path: &Path,
) -> Result<(Table, Vec<CachedBatchSheet>), ProcessError> {
    let mut records: Vec<Vec<Value>> = Vec::new();
    let mut cached_sheets: Vec<CachedBatchSheet> = Vec::new();

    for_each_batch_sheet_in_file(config, path, |sheet| {
        let mut columns: Vec<Option<u32>> = Vec::with_capacity(24);
        for synonyms in &config.field_synonyms {
            columns.push(
                resolve_synonym_column(sheet.header(), synonyms)
                    .map_err(|e| sheet.structure_error(e))?,
            );
        }

        let missing: Vec<&str> = config
            .required_indices
            .iter()
            .filter(|&&i| columns[i].is_none())
            .map(|&i| OUTPUT_FIELDS[i])
            .collect();
        if !missing.is_empty() {
            return Err(
                sheet.structure_error(format!("待映射异常：缺少基础字段 {}", missing.join("、")))
            );
        }

        let dealer_col = columns[DEALER_CODE].expect("核销商编在 required_indices 中");
        let order_col = columns[MERCHANT_ORDER].expect("商户订单号为必需字段");
        let width = sheet.header().len();
        let mut matched_rows: Vec<(u32, Vec<RawCell>)> = Vec::new();

        sheet.for_each_row(|row| {
            if !row.merchant_matches_any(dealer_col, config.dealer_codes) {
                return Ok(());
            }
            if row.cell(order_col).to_string().trim().is_empty() {
                return Err(data_error(
                    sheet.file(),
                    sheet.name(),
                    row.row_num(),
                    "商户订单号",
                    String::new(),
                    "筛选后的商户订单号不能为空".to_string(),
                ));
            }
            records.push(read_row(sheet, row, &columns)?);
            let raw_cells = (1..=width as u32).map(|col| row.cell(col)).collect();
            matched_rows.push((row.row_num(), raw_cells));
            Ok(())
        })?;

        cached_sheets.push(CachedBatchSheet {
            file: sheet.file().to_string(),
            name: sheet.name().to_string(),
            header: sheet.header().to_vec(),
            rows: matched_rows,
        });
        Ok(())
    })?;

    let rows = classify_and_sink(records);
    Ok((
        Table {
            columns: output_columns(),
            rows,
        },
        cached_sheets,
    ))
}

/// 按`商户订单号`、`交易参考号`分别汇总回款明细"正常区域"（排除第7.5/8.6/11节
/// 沉底的粉色重复记录）全部`补贴金额`（未去重，归一化尾随零后转文本比较，不静默舍入超两位小数）。
pub(crate) struct RefundSubsidyIndex {
    by_order: MultiValueIndex,
    by_reference: MultiValueIndex,
}

impl RefundSubsidyIndex {
    /// 只索引回款正常区域（非粉色）的补贴金额。
    #[cfg(test)]
    pub(super) fn from_table(refund_table: &Table) -> Self {
        Self::from_tables(refund_table, None, "")
    }

    /// 合并索引主回款明细与可选同年份智能家居回款（按 `merchant` 筛选核销商编）的正常区域（非粉色）。
    pub(super) fn from_tables(
        main_refund: &Table,
        smart_home_refund: Option<&Table>,
        merchant: &str,
    ) -> Self {
        let mut index = Self {
            by_order: MultiValueIndex::new(),
            by_reference: MultiValueIndex::new(),
        };
        index.insert_table(main_refund, None);
        if let Some(smart_home) = smart_home_refund {
            index.insert_table(smart_home, Some(merchant));
        }
        index
    }

    fn insert_table(&mut self, refund_table: &Table, merchant_filter: Option<&str>) {
        for row in refund_table
            .rows
            .iter()
            .filter(|r| r.fill != Some(Fill::Pink))
        {
            if let Some(merchant) = merchant_filter
                && row.values[DEALER_CODE].text_or_empty().trim() != merchant
            {
                continue;
            }
            let Value::Decimal(subsidy) = &row.values[SUBSIDY_AMOUNT] else {
                continue;
            };
            // 归一化尾随零后再转文本，避免 100 与 100.00 被当成不同金额，同时不静默舍入超两位小数。
            let subsidy_text = subsidy.normalize().to_string();

            if let Value::Text(order_no) = &row.values[MERCHANT_ORDER] {
                let key = order_no.trim();
                if !key.is_empty() {
                    self.by_order.insert(key.to_string(), subsidy_text.clone());
                }
            }
            if let Value::Text(reference) = &row.values[REFERENCE] {
                let key = reference.trim();
                if !key.is_empty() {
                    self.by_reference
                        .insert(key.to_string(), subsidy_text.clone());
                }
            }
        }
    }

    /// 按`订单号`（主键，去首尾空白）→`检索参考号`（次键，去首尾空白）依次在回款明细索引中查找
    /// 唯一命中的`补贴金额`；命中即停，同级歧义立即停止、不再尝试下一级。
    pub(super) fn matched(&self, order_no: &str, reference: &str) -> Option<Decimal> {
        for (index, key) in [
            (&self.by_order, order_no.trim()),
            (&self.by_reference, reference.trim()),
        ] {
            match index.resolve(Some(key)) {
                PriorityOutcome::Unique(value) => return Decimal::from_str(&value).ok(),
                PriorityOutcome::Ambiguous => return None,
                PriorityOutcome::NoHit => {}
            }
        }
        None
    }
}

#[cfg(test)]
mod tests {
    use rust_xlsxwriter::{Formula, Workbook};

    use super::*;
    use crate::io::xlsx_reader::open_sheets;
    use crate::test_support::unique_temp_path;

    /// 按下标取列的常量必须指向同名输出字段；输出列调整顺序时这里先失败。
    #[test]
    fn column_indices_match_output_fields() {
        for (index, field) in [
            (REFERENCE, "交易参考号"),
            (MERCHANT_ORDER, "商户订单号"),
            (DEALER_CODE, "核销商编"),
            (OTHER_PAYMENT, "其他支付"),
            (SUBSIDY_AMOUNT, "补贴金额"),
            (RATIO, "补贴比例"),
        ] {
            assert_eq!(OUTPUT_FIELDS[index], field);
        }
    }

    #[test]
    fn equal_subsidies_with_different_scales_are_one_value() {
        let row = |amount: Decimal| {
            let mut values = vec![Value::Empty; OUTPUT_FIELDS.len()];
            values[MERCHANT_ORDER] = Value::Text("order-1".into());
            values[SUBSIDY_AMOUNT] = Value::Decimal(amount);
            Row { values, fill: None }
        };
        let table = Table {
            columns: vec![],
            rows: vec![row(Decimal::new(100, 0)), row(Decimal::new(10000, 2))],
        };
        let index = RefundSubsidyIndex::from_table(&table);
        assert_eq!(index.matched("order-1", ""), Some(Decimal::new(10000, 2)));
    }

    type SheetSpec<'a> = (&'a str, &'a [&'a str], &'a [Vec<String>]);

    fn write_workbook(path: &Path, sheets: &[SheetSpec]) {
        let mut workbook = Workbook::new();
        for (name, header, rows) in sheets {
            let sheet = workbook.add_worksheet();
            sheet.set_name(*name).unwrap();
            for (col, value) in header.iter().enumerate() {
                sheet.write_string(0, col as u16, *value).unwrap();
            }
            for (row_index, row) in rows.iter().enumerate() {
                for (col, value) in row.iter().enumerate() {
                    sheet
                        .write_string((1 + row_index) as u32, col as u16, value.as_str())
                        .unwrap();
                }
            }
        }
        workbook.save(path).unwrap();
    }

    const APPLIANCE_HEADER: [&str; 19] = [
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

    /// 按`APPLIANCE_HEADER`顺序生成一行；`label`写入拨付批次，便于测试用它识别行。
    fn appliance_row<'a>(
        label: &'a str,
        merchant_order_no: &'a str,
        transaction_order_no: &'a str,
        subsidy: &'a str,
    ) -> Vec<String> {
        vec![
            label.to_string(),
            String::new(),
            merchant_order_no.to_string(),
            transaction_order_no.to_string(),
            "企业甲".to_string(),
            APPLIANCE_CONFIG.dealer_codes[0].to_string(),
            "0.00".to_string(),
            "100.00".to_string(),
            "90.00".to_string(),
            subsidy.to_string(),
            "0.15".to_string(),
            "SN001".to_string(),
            "地区甲".to_string(),
            "CODE001".to_string(),
            "一级".to_string(),
            "品类甲".to_string(),
            "商品甲".to_string(),
            "INV001".to_string(),
            "ID001".to_string(),
        ]
    }

    fn label_of(row: &Row) -> &str {
        match &row.values[0] {
            Value::Text(text) => text.as_str(),
            _ => panic!("expected text"),
        }
    }

    #[test]
    fn groups_only_by_merchant_order_and_preserves_blank_references() {
        let dir = unique_temp_path("refund-order-only");
        std::fs::create_dir_all(&dir).unwrap();
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次",
                &APPLIANCE_HEADER,
                &[
                    appliance_row("first", "ORDER", "T1", "10"),
                    appliance_row("last", "ORDER", "T2", "20"),
                    appliance_row("other", "OTHER", "T2", "30"),
                ],
            )],
        );
        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows.iter().map(label_of).collect::<Vec<_>>(),
            ["last", "other", "first"]
        );
        assert_eq!(table.rows[2].fill, Some(Fill::Pink));
        assert!(
            table
                .rows
                .iter()
                .all(|r| r.values[REFERENCE] == Value::Empty)
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn requires_merchant_order_only_after_filtering_and_reports_location() {
        let dir = unique_temp_path("refund-order-required");
        std::fs::create_dir_all(&dir).unwrap();
        let mut excluded = appliance_row("excluded", "", "T1", "10");
        excluded[5] = "OTHER".into();
        let path = dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_workbook(
            &path,
            &[(
                "批次甲",
                &APPLIANCE_HEADER,
                &[excluded.clone(), appliance_row("valid", "ORDER", "", "10")],
            )],
        );
        assert_eq!(REFUND_APPLIANCE.run(&dir).unwrap().rows.len(), 1);
        write_workbook(
            &path,
            &[(
                "批次甲",
                &APPLIANCE_HEADER,
                &[excluded, appliance_row("invalid", " ", "T2", "10")],
            )],
        );
        let error = REFUND_APPLIANCE.run(&dir).unwrap_err().to_string();
        assert!(
            error.contains("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            "{error}"
        );
        assert!(
            error.contains("批次甲") && error.contains("3") && error.contains("商户订单号"),
            "{error}"
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn digital_groups_by_order_instead_of_shared_reference_or_invoice() {
        let dir = unique_temp_path("refund-digital-order");
        std::fs::create_dir_all(&dir).unwrap();
        let make = |label: &str, order: &str, amount: &str| {
            let mut row = vec![String::new(); 24];
            for (index, value) in [
                (0, label),
                (2, "SAME-REF"),
                (3, order),
                (6, DIGITAL_CONFIG.dealer_codes[0]),
                (10, amount),
                (19, "SAME-INVOICE"),
            ] {
                row[index] = value.into();
            }
            row
        };
        let path = dir.join("2026年数码补贴明细已经回款下发.xlsx");
        write_workbook(
            &path,
            &[(
                "批次",
                &OUTPUT_FIELDS,
                &[
                    make("A", "ONE", "10"),
                    make("B", "TWO", "20"),
                    make("C", "ONE", "30"),
                ],
            )],
        );
        let table = REFUND_DIGITAL.run(&dir).unwrap();
        assert_eq!(
            table.rows.iter().map(label_of).collect::<Vec<_>>(),
            ["B", "C", "A"]
        );
        assert_eq!(table.rows[2].fill, Some(Fill::Pink));
        write_workbook(
            &path,
            &[("缺单号", &OUTPUT_FIELDS, &[make("bad", "", "10")])],
        );
        let error = REFUND_DIGITAL.run(&dir).unwrap_err().to_string();
        assert!(error.contains("缺单号 第2行 [商户订单号]"), "{error}");
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn filename_year_requires_four_digit_year_prefix() {
        assert_eq!(
            filename_year(
                "2026年家电类以旧换新补贴明细已经回款下发.xls",
                "年家电类以旧换新补贴明细已经回款下发"
            ),
            Some("2026")
        );
        assert!(
            filename_year(
                "26年家电类以旧换新补贴明细已经回款下发.xlsx",
                "年家电类以旧换新补贴明细已经回款下发"
            )
            .is_none()
        );
        assert!(
            filename_year(
                "2026年数码补贴明细已经回款下发.xlsx",
                "年家电类以旧换新补贴明细已经回款下发"
            )
            .is_none()
        );
    }

    #[test]
    fn merges_batches_with_synonym_headers_and_excludes_summary_sheet() {
        let dir = unique_temp_path("refund-appliance-happy-path");
        std::fs::create_dir_all(&dir).unwrap();

        // 第一批次用“销方名称”，第二批次用“销售企业名称”——同义字段必须都能映射。
        let mut header_batch1 = APPLIANCE_HEADER;
        header_batch1[4] = "销方名称";

        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[
                (
                    "批次一",
                    &header_batch1,
                    &[appliance_row("R1", "M1", "T1", "10.00")],
                ),
                (
                    "批次二",
                    &APPLIANCE_HEADER,
                    &[appliance_row("R2", "M2", "T2", "20.00")],
                ),
                ("汇总", &["其他列"], &[vec!["不应被读取".to_string()]]),
            ],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();

        assert_eq!(table.columns.len(), 24);
        assert_eq!(table.rows.len(), 2);
        assert_eq!(label_of(&table.rows[0]), "R1");
        assert_eq!(label_of(&table.rows[1]), "R2");
        // 退回原因、原拨付批次源表无对应字段，留空。
        assert_eq!(table.rows[0].values[22], Value::Empty);
        assert_eq!(table.rows[0].values[23], Value::Empty);
        // 销方名称已统一映射为销售企业名称的值。
        assert_eq!(table.rows[0].values[5], Value::Text("企业甲".to_string()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn maps_new_optional_fields_when_present_and_blank_when_absent() {
        let dir = unique_temp_path("refund-optional-new-fields");
        std::fs::create_dir_all(&dir).unwrap();

        let mut header_with_new_fields = APPLIANCE_HEADER.to_vec();
        header_with_new_fields.insert(1, "交易完成时间");
        header_with_new_fields.insert(18, "发票金额"); // 插入到“发票号”之前
        header_with_new_fields.insert(20, "发票头/购买方名称"); // 插入到“ID”之前

        let mut row_with_new_fields = appliance_row("WITH", "M1", "T1", "10.00");
        row_with_new_fields.insert(1, "2026-01-01 20:14:22".to_string());
        row_with_new_fields.insert(18, "6129".to_string());
        row_with_new_fields.insert(20, "王惠霞".to_string());

        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[
                ("有新字段", &header_with_new_fields, &[row_with_new_fields]),
                (
                    "无新字段",
                    &APPLIANCE_HEADER,
                    &[appliance_row("WITHOUT", "M2", "T2", "10.00")],
                ),
            ],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        let with_row = table.rows.iter().find(|r| label_of(r) == "WITH").unwrap();
        assert_eq!(
            with_row.values[1],
            Value::Text("2026-01-01 20:14:22".to_string())
        );
        assert_eq!(with_row.values[18], Value::Decimal("6129".parse().unwrap()));
        assert_eq!(with_row.values[20], Value::Text("王惠霞".to_string()));

        let without_row = table
            .rows
            .iter()
            .find(|r| label_of(r) == "WITHOUT")
            .unwrap();
        assert_eq!(without_row.values[1], Value::Empty);
        assert_eq!(without_row.values[18], Value::Empty);
        assert_eq!(without_row.values[20], Value::Empty);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn drops_rows_whose_dealer_code_does_not_match_configured_merchant() {
        let dir = unique_temp_path("refund-dealer-code-filter");
        std::fs::create_dir_all(&dir).unwrap();

        let mut other_dealer_row = appliance_row("OTHER", "M2", "T2", "20.00");
        other_dealer_row[5] = "89813015722APOTHER".to_string();

        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("KEEP", "M1", "T1", "10.00"), other_dealer_row],
            )],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();

        assert_eq!(table.rows.len(), 1);
        assert_eq!(label_of(&table.rows[0]), "KEEP");

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn excel_error_value_in_text_field_is_preserved_instead_of_erroring() {
        let dir = unique_temp_path("refund-na-preserved");
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx");

        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("批次一").unwrap();
        for (col, header) in APPLIANCE_HEADER.iter().enumerate() {
            sheet.write_string(0, col as u16, *header).unwrap();
        }
        let row = appliance_row("R1", "M1", "T1", "10.00");
        for (col, value) in row.iter().enumerate() {
            sheet.write_string(1, col as u16, value.as_str()).unwrap();
        }
        // 所在地区（第 13 列，0 基列号 12）：真实数据中曾在文本字段出现过的查找失败错误值；
        // 核销商编本身已由商户号过滤保证为匹配值，不会是错误值，故用其他文本字段验证容错。
        sheet
            .write_formula(1, 12, Formula::new("=NA()").set_result("#N/A"))
            .unwrap();
        workbook.save(&path).unwrap();

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[13], Value::Text("#N/A".to_string()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    /// 同一字段的两个同义表头同时出现时为结构异常，不按列位置任取一列。
    #[test]
    fn rejects_conflicting_synonym_headers() {
        let dir = unique_temp_path("refund-synonym-conflict");
        std::fs::create_dir_all(&dir).unwrap();
        let mut header = APPLIANCE_HEADER.to_vec();
        header.push("销方名称"); // 与“销售企业名称”同义
        let mut values = appliance_row("R1", "M1", "T1", "10");
        values.push("企业乙".into());
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[("批次一", &header, &[values])],
        );
        let error = REFUND_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }), "{error}");
        let error = error.to_string();
        assert!(
            error.contains("批次一") && error.contains("多个匹配"),
            "{error}"
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn reports_first_failing_sheet_in_source_order() {
        let dir = unique_temp_path("refund-error-order");
        std::fs::create_dir(&dir).unwrap();
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[
                (
                    "第一批",
                    &APPLIANCE_HEADER,
                    &[appliance_row("A", "ORDER1", "T1", "")],
                ),
                ("无表头", &["其他"], &[]),
            ],
        );

        let error = REFUND_APPLIANCE.run(&dir).unwrap_err();

        assert!(
            matches!(&error, ProcessError::Data { sheet, row: 2, field, .. }
                if sheet == "第一批" && field == "补贴金额"),
            "{error}"
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn rejects_missing_required_field() {
        let dir = unique_temp_path("refund-missing-field");
        std::fs::create_dir_all(&dir).unwrap();
        let mut header = APPLIANCE_HEADER.to_vec();
        header.pop(); // 去掉 ID
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &header,
                &[appliance_row("R1", "M1", "T1", "10.00")
                    .into_iter()
                    .take(header.len())
                    .collect()],
            )],
        );

        let error = REFUND_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_empty_subsidy_amount() {
        let dir = unique_temp_path("refund-empty-subsidy");
        std::fs::create_dir_all(&dir).unwrap();
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("R1", "M1", "T1", "")],
            )],
        );

        let error = REFUND_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Data { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn groups_across_sheets_and_sinks_standalone_negative_records() {
        let dir = unique_temp_path("refund-grouping");
        std::fs::create_dir_all(&dir).unwrap();

        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[
                (
                    "批次一",
                    &APPLIANCE_HEADER,
                    &[
                        appliance_row("A", "DUP1", "T1", "10.00"),
                        appliance_row("B", "DUP1", "T2", "-20.00"), // 组内合计 -10 <= 0，全部沉底
                        appliance_row("C", "DUP2", "T3", "30.00"),
                    ],
                ),
                (
                    "批次二",
                    &APPLIANCE_HEADER,
                    &[
                        appliance_row("D", "DUP2", "T4", "40.00"), // 跨批次同组，合计 70 > 0，保留最后一次（D）
                        appliance_row("E", "UNIQUE1", "", "5.00"), // 单条记录不受影响
                        appliance_row("F", "UNIQUE3", "CROSS", "1.00"), // 交易订单号=CROSS
                        appliance_row("G", "CROSS", "", "1.00"), // 商户订单号=CROSS，字段类型不同，不得与 F 同组
                        appliance_row("H", "UNIQUE2", "", "-5.00"), // 未形成重复组的负数记录沉底
                    ],
                ),
            ],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 8);

        let labels: Vec<&str> = table.rows.iter().map(label_of).collect();
        assert_eq!(labels, vec!["D", "E", "F", "G", "A", "B", "C", "H"]);

        for label in ["D", "E", "F", "G"] {
            let row = table.rows.iter().find(|r| label_of(r) == label).unwrap();
            assert_eq!(row.fill, None, "{label} 不应沉底");
        }
        for label in ["A", "B", "C", "H"] {
            let row = table.rows.iter().find(|r| label_of(r) == label).unwrap();
            assert_eq!(row.fill, Some(Fill::Pink), "{label} 应沉底");
        }

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn parses_ratio_from_percent_text() {
        let dir = unique_temp_path("refund-ratio-percent");
        std::fs::create_dir_all(&dir).unwrap();
        let mut row = appliance_row("R1", "M1", "T1", "10.00");
        row[10] = "15%".to_string();
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[("批次一", &APPLIANCE_HEADER, &[row])],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        match table.rows[0].values[RATIO] {
            Value::Ratio(ratio) => assert_eq!(ratio, "0.15".parse().unwrap()),
            _ => panic!("expected ratio"),
        }

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn other_payment_dash_is_allowed_for_both_categories() {
        let appliance_dir = unique_temp_path("refund-dash-appliance");
        std::fs::create_dir_all(&appliance_dir).unwrap();
        let mut row = appliance_row("R1", "M1", "T1", "10.00");
        row[6] = "-".to_string();
        write_workbook(
            &appliance_dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[("批次一", &APPLIANCE_HEADER, &[row])],
        );
        let table = REFUND_APPLIANCE.run(&appliance_dir).unwrap();
        assert_eq!(
            table.rows[0].values[OTHER_PAYMENT],
            Value::Text("-".to_string())
        );
        std::fs::remove_dir_all(&appliance_dir).unwrap();

        let digital_header: [&str; 14] = [
            "拨付批次",
            "参考号",
            "商户订单号",
            "销售企业名称",
            "核销商编",
            "其他支付",
            "销售金额",
            "补贴金额",
            "SN码",
            "所在地区",
            "商品编码",
            "编码品类",
            "商品名称",
            "发票号",
        ];
        let digital_row = vec![
            "R1".to_string(),
            "REF1".to_string(),
            "M1".to_string(),
            "企业甲".to_string(),
            DIGITAL_CONFIG.dealer_codes[0].to_string(),
            "-".to_string(),
            "100.00".to_string(),
            "10.00".to_string(),
            "SN001".to_string(),
            "地区甲".to_string(),
            "CODE001".to_string(),
            "品类甲".to_string(),
            "商品甲".to_string(),
            "INV001".to_string(),
        ];
        let digital_dir = unique_temp_path("refund-dash-digital");
        std::fs::create_dir_all(&digital_dir).unwrap();
        write_workbook(
            &digital_dir.join("2026年数码补贴明细已经回款下发.xlsx"),
            &[("批次一", &digital_header, &[digital_row])],
        );
        let table = REFUND_DIGITAL.run(&digital_dir).unwrap();
        assert_eq!(
            table.rows[0].values[OTHER_PAYMENT],
            Value::Text("-".to_string())
        );
        std::fs::remove_dir_all(&digital_dir).unwrap();
    }

    #[test]
    fn selects_latest_year_and_ignores_earlier_files() {
        let dir = unique_temp_path("refund-multiple-years");
        std::fs::create_dir_all(&dir).unwrap();
        write_workbook(
            &dir.join("2025年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("OLD", "M1", "T1", "10.00")],
            )],
        );
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("NEW", "M2", "T2", "10.00")],
            )],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 1);
        assert_eq!(label_of(&table.rows[0]), "NEW");

        std::fs::remove_dir_all(&dir).unwrap();
    }

    /// 逐行写入（第1行起），用于模拟新源表的模板行与实际表头。
    fn write_grid(path: &Path, sheets: &[(&str, Vec<Vec<String>>)]) {
        let mut workbook = Workbook::new();
        for (name, rows) in sheets {
            let sheet = workbook.add_worksheet();
            sheet.set_name(*name).unwrap();
            for (row, values) in rows.iter().enumerate() {
                for (col, value) in values.iter().enumerate() {
                    sheet
                        .write_string(row as u32, col as u16, value.as_str())
                        .unwrap();
                }
            }
        }
        workbook.save(path).unwrap();
    }

    fn strings(values: &[&str]) -> Vec<String> {
        values.iter().map(|v| v.to_string()).collect()
    }

    /// 新源表：第1行是缺`拨付批次`的模板（含`核销商编`），第2行起才是实际表头；
    /// 两张批次表列位置不同，第一批用`交易时间`且缺`发票金额`。
    #[test]
    fn reads_new_layout_below_template_row_with_moved_columns() {
        let dir = unique_temp_path("refund-template-row");
        std::fs::create_dir_all(&dir).unwrap();
        let template = strings(&["序号", "交易完成时间", "核销商编", "发票金额"]);
        let mut first_header = vec!["序号", "门店"];
        first_header.extend(APPLIANCE_HEADER);
        first_header[7] = "商户编号";
        first_header.push("交易时间");
        let mut first_row = vec![String::new(), "门店甲".into()];
        first_row.extend(appliance_row("第一批", "O1", "T1", "10"));
        first_row.push("2026-01-01 10:00:00".into());
        // 第二批：整体右移一列并带交易完成时间、发票金额。
        let mut second_header = vec!["序号", "门店", "端口"];
        second_header.extend(APPLIANCE_HEADER);
        second_header.extend(["交易完成时间", "发票金额"]);
        let mut second_row = vec![String::new(), "门店乙".into(), "x".into()];
        second_row.extend(appliance_row("第二批", "O2", "T2", "20"));
        second_row.extend(["2026-02-01 10:00:00".into(), "99".into()]);
        write_grid(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[
                (
                    "第一批",
                    vec![template.clone(), strings(&first_header), first_row],
                ),
                (
                    "第二批",
                    vec![template, strings(&second_header), second_row],
                ),
                ("汇总", vec![strings(&["商户编号", "门店名称"])]),
            ],
        );
        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(
            table.rows.iter().map(label_of).collect::<Vec<_>>(),
            ["第一批", "第二批"]
        );
        let first = &table.rows[0].values;
        assert_eq!(first[DEALER_CODE], Value::Text(MERCHANT_APPLIANCE.into()));
        assert_eq!(first[1], Value::Empty, "交易时间不得映射为交易完成时间");
        assert_eq!(first[18], Value::Empty, "缺发票金额时留空");
        let second = &table.rows[1].values;
        assert_eq!(second[1], Value::Text("2026-02-01 10:00:00".into()));
        assert_eq!(second[18], Value::Decimal(Decimal::new(99, 0)));
        assert_eq!(second[SUBSIDY_AMOUNT], Value::Decimal(Decimal::new(20, 0)));
        std::fs::remove_dir_all(dir).unwrap();
    }

    /// 表头带首尾空白时仍按字段名映射，不得报缺列或把值输出为空。
    #[test]
    fn maps_header_names_with_surrounding_whitespace() {
        let dir = unique_temp_path("refund-header-whitespace");
        std::fs::create_dir_all(&dir).unwrap();
        let mut header = APPLIANCE_HEADER.to_vec();
        header[0] = " 拨付批次 ";
        header.push(" 发票金额 ");
        let mut values = appliance_row("批次", "O1", "T1", "10");
        values.push("99".into());
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[("批次", &header, &[values])],
        );
        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(label_of(&table.rows[0]), "批次");
        assert_eq!(
            table.rows[0].values[18],
            Value::Decimal(Decimal::new(99, 0))
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn locates_header_by_batch_field_then_merchant_field_and_rejects_ambiguity() {
        let dir = unique_temp_path("refund-locate-header");
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("book.xlsx");
        let blank = Vec::new();
        write_grid(
            &path,
            &[
                // 表头下移到第3行，第1行模板含商户字段：仍取含拨付批次的行。
                (
                    "下移",
                    vec![
                        strings(&["核销商编"]),
                        blank.clone(),
                        strings(&["拨付批次", "商户编号"]),
                    ],
                ),
                // 无拨付批次：取唯一含商户字段的行。
                ("兜底", vec![strings(&["标题"]), strings(&["经销商编号"])]),
                (
                    "多候选",
                    vec![strings(&["拨付批次"]), strings(&[" 拨付批次 "])],
                ),
                (
                    "商户多候选",
                    vec![strings(&["核销商编"]), strings(&["商户号"])],
                ),
                ("无候选", vec![strings(&["序号", "门店"])]),
                (
                    "超出范围",
                    (0..20)
                        .map(|_| Vec::new())
                        .chain([strings(&["拨付批次"])])
                        .collect(),
                ),
            ],
        );
        let sheets = open_sheets(&path).unwrap();
        let located: Vec<_> = sheets
            .iter()
            .map(|sheet| locate_header(sheet, &DIGITAL_CONFIG))
            .collect();
        assert_eq!(located[0], Ok(3));
        assert_eq!(located[1], Ok(2));
        assert!(located[2].as_ref().unwrap_err().contains("多行"));
        assert!(located[3].as_ref().unwrap_err().contains("多行"));
        assert!(located[4].as_ref().unwrap_err().contains("未找到"));
        assert!(located[5].as_ref().unwrap_err().contains("未找到"));
        std::fs::remove_dir_all(dir).unwrap();
    }

    /// §7.1、§8.1：两种文件名都可用，先比较年份，同年优先选择“已经回款下发”。
    #[test]
    fn selects_latest_source_across_both_filename_formats() {
        for (config, short_name, long_name) in [
            (
                &APPLIANCE_CONFIG,
                "2026年以旧换新补贴明细.xlsx",
                "2026年家电类以旧换新补贴明细已经回款下发.xlsx",
            ),
            (
                &DIGITAL_CONFIG,
                "2026年数码补贴明细.xlsx",
                "2026年数码补贴明细已经回款下发.xlsx",
            ),
        ] {
            let dir = unique_temp_path("refund-source-names");
            std::fs::create_dir_all(&dir).unwrap();
            let short = dir.join(short_name);
            let long = dir.join(long_name);
            let older_long = dir.join(long_name.replacen("2026", "2025", 1));
            std::fs::File::create(&older_long).unwrap();
            std::fs::File::create(&short).unwrap();
            assert_eq!(source_file(config, &dir).unwrap(), short);
            std::fs::File::create(&long).unwrap();
            assert_eq!(source_file(config, &dir).unwrap(), long);
            std::fs::remove_dir_all(dir).unwrap();
        }
    }

    #[test]
    fn reports_no_input_when_nothing_matches() {
        let dir = unique_temp_path("refund-no-input");
        std::fs::create_dir_all(&dir).unwrap();

        let error = REFUND_APPLIANCE.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    fn write_mer_file(dir: &Path, merchant_no: &str, rows: &[(&str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, "以旧换新数据").unwrap();
        for (col, name) in crate::jobs::uploaded::FRONT_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *name).unwrap();
        }
        for (row_index, (order_no, reference)) in rows.iter().enumerate() {
            let row = (2 + row_index) as u32;
            sheet
                .write_string(row, 0, format!("UUID-{row_index}"))
                .unwrap();
            sheet.write_string(row, 1, merchant_no).unwrap();
            sheet.write_string(row, 2, "商户名").unwrap();
            sheet.write_string(row, 3, *order_no).unwrap();
            sheet.write_string(row, 4, "20260101").unwrap();
            sheet.write_string(row, 5, "100.00").unwrap();
            sheet.write_string(row, 6, *reference).unwrap();
        }
        workbook
            .save(dir.join(format!("MER_{merchant_no}_20260914101809yjhx.xlsx")))
            .unwrap();
    }

    #[test]
    fn preserves_blank_reference_even_when_uploaded_source_has_match() {
        let dir = unique_temp_path("refund-fill-ref-match");
        std::fs::create_dir_all(&dir).unwrap();

        write_mer_file(
            &dir,
            APPLIANCE_CONFIG.dealer_codes[0],
            &[("M1", "REF-MATCH-123")],
        );
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("R1", "M1", "T1", "10.00")],
            )],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[2], Value::Empty);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn ambiguous_uploaded_reference_no_leaves_field_empty() {
        let dir = unique_temp_path("refund-ambiguous-ref");
        std::fs::create_dir_all(&dir).unwrap();

        write_mer_file(
            &dir,
            APPLIANCE_CONFIG.dealer_codes[0],
            &[("M1", "REF-A"), ("M1", "REF-B")],
        );
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(
                "批次一",
                &APPLIANCE_HEADER,
                &[appliance_row("R1", "M1", "T1", "10.00")],
            )],
        );

        let table = REFUND_APPLIANCE.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[2], Value::Empty);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn subsidy_index_normalizes_trailing_zeros_without_rounding_sub_cent_values() {
        let make_row = |order: &str, reference: &str, amount: &str| {
            let mut values = vec![Value::Empty; OUTPUT_FIELDS.len()];
            values[MERCHANT_ORDER] = Value::Text(order.to_string());
            values[REFERENCE] = Value::Text(reference.to_string());
            values[SUBSIDY_AMOUNT] = Value::Decimal(Decimal::from_str(amount).unwrap());
            Row { values, fill: None }
        };
        let table = Table {
            columns: output_columns(),
            rows: vec![
                make_row("ORD-SAME", "REF-SAME", "100"),
                make_row("ORD-SAME", "REF-SAME", "100.00"),
                make_row("ORD-DIFF", "REF-DIFF", "100.004"),
                make_row("ORD-DIFF", "REF-DIFF", "100.001"),
            ],
        };
        let index = RefundSubsidyIndex::from_table(&table);
        assert_eq!(
            index.matched("ORD-SAME", ""),
            Some(Decimal::from_str("100").unwrap())
        );
        // 超过两位小数的不同金额不得经静默舍入合并为一个无歧义值。
        assert_eq!(index.matched("ORD-DIFF", ""), None);
    }

    #[test]
    fn classify_and_sink_trims_order_key_and_keeps_standalone_zero_unsunk() {
        let make = |order: &str, subsidy: &str| {
            let mut values = vec![Value::Empty; OUTPUT_FIELDS.len()];
            values[MERCHANT_ORDER] = Value::Text(order.to_string());
            values[SUBSIDY_AMOUNT] = Value::Decimal(Decimal::from_str(subsidy).unwrap());
            values
        };
        let rows = classify_and_sink(vec![
            make("DUP1", "100.00"),
            make(" DUP1 ", "-100.00"),
            make("ZERO1", "0.00"),
            make("NEG1", "-50.00"),
        ]);
        // 独立 0.00 不沉底；去空格后同单号 DUP1 正负抵消成组沉底；独立负数沉底。
        assert_eq!(rows[0].values[MERCHANT_ORDER], Value::Text("ZERO1".into()));
        assert_eq!(rows[0].fill, None);
        assert_eq!(rows[1].values[MERCHANT_ORDER], Value::Text("DUP1".into()));
        assert_eq!(rows[1].fill, Some(Fill::Pink));
        assert_eq!(rows[2].values[MERCHANT_ORDER], Value::Text(" DUP1 ".into()));
        assert_eq!(rows[2].fill, Some(Fill::Pink));
        assert_eq!(rows[3].values[MERCHANT_ORDER], Value::Text("NEG1".into()));
        assert_eq!(rows[3].fill, Some(Fill::Pink));

        // §5.7：回款索引按商户订单号去首尾空白匹配。
        let normal_table = Table {
            columns: output_columns(),
            rows: vec![Row {
                values: make(" ORD-TRIM ", "88.00"),
                fill: None,
            }],
        };
        let index = RefundSubsidyIndex::from_table(&normal_table);
        assert_eq!(
            index.matched("ORD-TRIM", ""),
            Some(Decimal::from_str("88.00").unwrap())
        );
        assert_eq!(
            index.matched(" ORD-TRIM ", ""),
            Some(Decimal::from_str("88.00").unwrap())
        );

        // §5.7：第二级同样去掉首尾空白，输出里的参考号原值不变。
        let reference_table = Table {
            columns: output_columns(),
            rows: vec![Row {
                values: {
                    let mut values = make("", "66.00");
                    values[REFERENCE] = Value::Text(" REF-TRIM ".into());
                    values
                },
                fill: None,
            }],
        };
        let index = RefundSubsidyIndex::from_table(&reference_table);
        assert_eq!(
            index.matched("", "REF-TRIM"),
            Some(Decimal::from_str("66.00").unwrap())
        );
        assert_eq!(
            index.matched("OTHER", " REF-TRIM "),
            Some(Decimal::from_str("66.00").unwrap())
        );
    }

    #[test]
    fn summary_only_refund_workbook_fails_as_structure_error() {
        let dir = unique_temp_path("refund-summary-only");
        std::fs::create_dir_all(&dir).unwrap();
        write_workbook(
            &dir.join("2026年家电类以旧换新补贴明细已经回款下发.xlsx"),
            &[(" 汇总 ", &["统计"], &[vec!["100".to_string()]])],
        );
        let err = REFUND_APPLIANCE.run(&dir).unwrap_err();
        assert!(
            matches!(err, ProcessError::Structure { .. }),
            "expected structure error, got {err:?}"
        );
        assert!(err.to_string().contains("缺少任何批次明细工作表"), "{err}");
        std::fs::remove_dir_all(&dir).unwrap();
    }

    const SMART_HOME_HEADER: [&str; 16] = [
        "端口情况",
        "拨付批次",
        "提交时间",
        "商户订单号",
        "参考号",
        "销售企业名称",
        "商户编号",
        "核销日期",
        "商品编码",
        "销售金额",
        "补贴金额",
        "补贴比例/补贴限额",
        "SN码",
        "所在地区",
        "类别",
        "商品名称",
    ];

    fn smart_home_full_header() -> Vec<&'static str> {
        let mut h = SMART_HOME_HEADER.to_vec();
        h.extend(["发票号码", "ID"]);
        h
    }

    fn smart_home_row(
        batch: &str,
        order: &str,
        reference: &str,
        merchant: &str,
        subsidy: &str,
        category_and_product: (&str, &str),
        invoice: &str,
    ) -> Vec<String> {
        let (category, product) = category_and_product;
        vec![
            "2026智能家居".into(),
            batch.into(),
            "2026-09-29 17:06:14".into(),
            order.into(),
            reference.into(),
            "北国商城股份有限公司".into(),
            merchant.into(),
            "20260901".into(),
            "6937241126982".into(),
            "1699.00".into(),
            subsidy.into(),
            "0.15".into(),
            "SN001".into(),
            "智能家居-石家庄".into(),
            category.into(),
            product.into(),
            invoice.into(),
            "ID001".into(),
        ]
    }

    #[test]
    fn smart_home_keeps_both_own_merchants_sinks_duplicates_and_matches_same_year() {
        let dir = unique_temp_path("refund-smart-home");
        std::fs::create_dir_all(&dir).unwrap();
        let header = smart_home_full_header();

        // 无文件时可选跳过。
        assert_eq!(smart_home_source_file(&dir).unwrap(), None);
        assert!(
            REFUND_SMART_HOME
                .run_optional_shared(&dir, &mut PipelineContext::new())
                .unwrap()
                .is_none()
        );

        // 存在 2026 主回款（即使混有 2025 数码主回款）时统一忽略旧年份 2025智能家居（§11.1）。
        write_workbook(
            &dir.join("2026年以旧换新补贴明细.xlsx"),
            &[("批次1", &APPLIANCE_HEADER, &[])],
        );
        write_workbook(
            &dir.join("2025年数码补贴明细.xlsx"),
            &[("批次1", &header, &[])],
        );
        write_workbook(&dir.join("2025智能家居.xlsx"), &[("第一批", &header, &[])]);
        assert_eq!(smart_home_source_file(&dir).unwrap(), None);

        // 放入同年份 2026智能家居.xlsx：保留两个本店商编，排除他店与汇总，跨批次沉底标粉。
        write_workbook(
            &dir.join("2026智能家居.xlsx"),
            &[
                (
                    "第一批",
                    &header,
                    &[
                        smart_home_row(
                            "B1",
                            "ORD-DUP",
                            "REF-DUP",
                            MERCHANT_APPLIANCE,
                            "100.00",
                            ("JZ79-智能吸油烟机", "海尔烟机"),
                            "INV-1",
                        ),
                        smart_home_row(
                            "B1",
                            "ORD-OTHER",
                            "REF-OTHER",
                            "89813015722APU8",
                            "50.00",
                            ("JZ79-智能吸油烟机", "他店商品"),
                            "INV-X",
                        ),
                    ],
                ),
                (
                    "第二批",
                    &header,
                    &[
                        smart_home_row(
                            "B2",
                            "ORD-DUP",
                            "REF-DUP",
                            MERCHANT_APPLIANCE,
                            "100.00",
                            ("JZ79-智能吸油烟机", "海尔烟机"),
                            "INV-1",
                        ),
                        smart_home_row(
                            "B2",
                            "ORD-DIG",
                            "REF-DIG",
                            MERCHANT_DIGITAL,
                            "119.85",
                            ("JZ33-智能耳机", "OPPO耳机"),
                            "INV-2",
                        ),
                        smart_home_row(
                            "B2",
                            "ORD-NEG",
                            "REF-NEG",
                            MERCHANT_APPLIANCE,
                            "-50.00",
                            ("JZ94-智能饮水和净水机", "海尔净水"),
                            "INV-3",
                        ),
                    ],
                ),
                ("汇总", &["商户编号"], &[vec![MERCHANT_APPLIANCE.into()]]),
            ],
        );

        let mut ctx = PipelineContext::new();
        let table = REFUND_SMART_HOME
            .run_optional_shared(&dir, &mut ctx)
            .unwrap()
            .expect("should load 2026智能家居.xlsx");
        assert_eq!(table.columns.len(), 24);
        // 4 条本店记录：正常区 2 条（B2 的 ORD-DUP 与 ORD-DIG），粉色沉底 2 条（B1 的 ORD-DUP 与 ORD-NEG）。
        assert_eq!(table.rows.len(), 4);
        assert_eq!(
            table
                .rows
                .iter()
                .map(|r| (
                    r.values[0].text_or_empty(),
                    r.values[MERCHANT_ORDER].text_or_empty(),
                    r.values[DEALER_CODE].text_or_empty(),
                    r.fill,
                ))
                .collect::<Vec<_>>(),
            vec![
                ("B2", "ORD-DUP", MERCHANT_APPLIANCE, None),
                ("B2", "ORD-DIG", MERCHANT_DIGITAL, None),
                ("B1", "ORD-DUP", MERCHANT_APPLIANCE, Some(Fill::Pink)),
                ("B2", "ORD-NEG", MERCHANT_APPLIANCE, Some(Fill::Pink)),
            ]
        );
        // 核对字段映射：参考号、编码品类、发票号、比例。
        assert_eq!(
            table.rows[1].values[REFERENCE],
            Value::Text("REF-DIG".into())
        );
        assert_eq!(
            table.rows[1].values[16],
            Value::Text("JZ33-智能耳机".into())
        );
        assert_eq!(table.rows[1].values[19], Value::Text("INV-2".into()));
        assert_eq!(
            table.rows[1].values[RATIO],
            Value::Ratio(Decimal::new(15, 2))
        );

        // RefundSubsidyIndex 按商户号过滤智能家居正常区，且跨表冲突按歧义处理。
        let make_main_row = |order: &str, reference: &str, subsidy: Decimal| {
            let mut values = vec![Value::Empty; 24];
            values[REFERENCE] = Value::Text(reference.into());
            values[MERCHANT_ORDER] = Value::Text(order.into());
            values[DEALER_CODE] = Value::Text(MERCHANT_APPLIANCE.into());
            values[SUBSIDY_AMOUNT] = Value::Decimal(subsidy);
            Row { values, fill: None }
        };
        let main_with_conflict = Table {
            columns: output_columns(),
            rows: vec![
                // 与智能家居 ORD-DUP 金额不同（200.00 vs 100.00）→ 跨表冲突按歧义返回 None。
                make_main_row("ORD-DUP", "REF-MAIN", Decimal::new(20000, 2)),
                // 与智能家居 ORD-SH-APP 金额相同（254.85）→ 去重后唯一命中。
                make_main_row("ORD-SH-APP", "REF-SH-APP", Decimal::new(25485, 2)),
            ],
        };
        let app_idx =
            RefundSubsidyIndex::from_tables(&main_with_conflict, Some(&table), MERCHANT_APPLIANCE);
        assert_eq!(app_idx.matched("ORD-DUP", ""), None); // 跨表不同金额冲突 → 歧义
        assert_eq!(
            app_idx.matched("ORD-SH-APP", ""),
            Some(Decimal::new(25485, 2))
        );
        assert_eq!(app_idx.matched("ORD-DIG", "REF-DIG"), None); // 数码商编不混入家电索引
        assert_eq!(app_idx.matched("ORD-NEG", "REF-NEG"), None); // 粉色沉底行不入索引

        let empty_main = Table {
            columns: output_columns(),
            rows: vec![],
        };
        let dig_idx = RefundSubsidyIndex::from_tables(&empty_main, Some(&table), MERCHANT_DIGITAL);
        assert_eq!(dig_idx.matched("ORD-DIG", ""), Some(Decimal::new(11985, 2)));
        assert_eq!(dig_idx.matched("ORD-DUP", "REF-DUP"), None);

        // 缓存复用：重复调用命中同一份 Rc<Table>，且同时缓存了原始批次快照。
        let cached = REFUND_SMART_HOME
            .run_optional_shared(&dir, &mut ctx)
            .unwrap()
            .unwrap();
        assert!(Rc::ptr_eq(&table, &cached));
        assert!(ctx.refund_sheets(Category::RefundSmartHome).is_some());
        std::fs::remove_dir_all(&dir).unwrap();
    }
}
