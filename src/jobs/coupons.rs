use std::collections::HashSet;
use std::path::Path;
use std::sync::LazyLock;

use regex::Regex;
use rust_decimal::Decimal;

use crate::io::paths::{find_excel_file, find_optional_csv_file};
use crate::io::xlsx_reader::{RawCell, SheetGrid, open_sheets};
use crate::model::{Column, ColumnType, Fill, ProcessError, Row, Table, Value};
use crate::utils::{numbers, text};

use super::uploaded::{self, UploadKey, UploadStatusIndex};
use super::{
    AmbiguityKind, Category, HitKind, Job, MatchStats, MultiValueIndex, PipelineContext,
    PriorityOutcome, build_match_doc_no, cell_amount, cell_text, data_error, parse_date_field,
    required_columns, text_value,
};

const SOURCE_STEM: &str = "销售用券情况统计";
const REFERENCE_FIX_STEM: &str = "参考号修正";
#[cfg(test)]
const FILE_NAME: &str = "销售用券情况统计.xlsx";
const TITLE: &str = "销售用券情况统计";

#[cfg(test)]
const SOURCE_HEADERS: [&str; 28] = [
    "供应商",
    "原始供应商",
    "单据号",
    "单据日期",
    "收款员",
    "商品名称",
    "商品简码",
    "品牌",
    "销售部门",
    "销售员",
    "业绩成本",
    "业绩利润",
    "价格类型名称",
    "库存类型",
    "财务大类",
    "顾客姓名",
    "备注",
    "明细摘要",
    "收款日期",
    "销售成本",
    "不含券收入",
    "其它",
    "本期尾款",
    "销售单价",
    "含券收入",
    "2026家电国补（计入收入）",
    "2026数码国补（计入收入）",
    "合计",
];

// 测试夹具的源表列位置（1 基）。
#[cfg(test)]
const COL_DOC_NO: u32 = 3;
#[cfg(test)]
const COL_DOC_DATE: u32 = 4;
#[cfg(test)]
const COL_PRODUCT_NAME: u32 = 6;
#[cfg(test)]
const COL_BRAND: u32 = 8;
#[cfg(test)]
const COL_FINANCE_CATEGORY: u32 = 15;
#[cfg(test)]
const COL_SUMMARY: u32 = 18;
#[cfg(test)]
const COL_TOTAL: u32 = 28;

struct SourceColumns {
    doc_no: u32,
    doc_date: u32,
    product_name: u32,
    brand: u32,
    finance_category: u32,
    summary: u32,
    total: u32,
}

impl SourceColumns {
    fn from_header(header: &[String]) -> Result<Self, String> {
        let [
            doc_no,
            doc_date,
            product_name,
            brand,
            finance_category,
            summary,
            total,
        ] = required_columns(
            header,
            [
                "单据号",
                "单据日期",
                "商品名称",
                "品牌",
                "财务大类",
                "明细摘要",
                "合计",
            ],
        )?;
        Ok(Self {
            doc_no,
            doc_date,
            product_name,
            brand,
            finance_category,
            summary,
            total,
        })
    }
}

#[derive(Debug, Clone)]
struct CouponRecord {
    doc_no: String,
    doc_date: Value,
    product_name: String,
    brand: String,
    finance_category: String,
    subsidy: Decimal,
    summary: String,
}

pub struct CouponsJob;

impl Job for CouponsJob {
    fn category(&self) -> Category {
        Category::Coupons
    }

    fn title(&self) -> &'static str {
        "销售用券情况统计"
    }

    fn output_stem(&self) -> &'static str {
        "销售用券情况统计"
    }

    fn run_in_context(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Table, ProcessError> {
        // 10.1 节：先校验本任务自身输入文件的结构，再进入依赖外部数据源的字段生成步骤，
        // 确保输入文件本身的问题不会被外部依赖缺失的错误提示掩盖。
        let path = find_excel_file(input_dir, SOURCE_STEM)?;
        let file = path.file_name().unwrap().to_string_lossy();
        let sheets = open_sheets(&path)?;
        if sheets.len() != 1 {
            return Err(ProcessError::Structure {
                file: file.to_string(),
                sheet: String::new(),
                detail: format!("工作表数量异常：应为 1 个，实际为 {} 个", sheets.len()),
            });
        }
        let sheet = &sheets[0];
        let sheet_name = sheet.name().to_string();

        if !sheet.row_texts(1).iter().any(|value| value == TITLE) {
            return Err(ProcessError::Structure {
                file: file.to_string(),
                sheet: sheet_name,
                detail: format!("第1行缺少“{TITLE}”标题"),
            });
        }

        let columns = SourceColumns::from_header(&sheet.row_texts(2)).map_err(|detail| {
            ProcessError::Structure {
                file: file.to_string(),
                sheet: sheet_name.clone(),
                detail: format!("第2行表头：{detail}"),
            }
        })?;

        let last_row = sheet.last_value_row().unwrap_or(2);
        if last_row < 3
            || !sheet
                .row_texts(last_row)
                .iter()
                .any(|value| value == "合计")
        {
            return Err(ProcessError::Structure {
                file: file.to_string(),
                sheet: sheet_name,
                detail: "最后一个实际有值行缺少“合计”标记".to_string(),
            });
        }

        // 10.6：可选参考号修正表（最高优先级，绝对正确）；文件缺失或数据为空时跳过。
        let reference_fixes = load_reference_fixes(input_dir)?;
        // 10.6.1：权威校验集缺失、结构异常或无法完整读取时必须停止，不得绕过校验；
        // 直接复用 unionpay::load_records 的全部校验（文件发现、表头、首尾结构）。
        let authority = ctx.authority(input_dir)?;
        // 数电发票号码：缺失或结构异常时同样必须停止，直接复用 invoice::load_records
        // 的全部校验（最新文件选择、表头、逐行解析）。
        let invoice_index = ctx.invoice_index(input_dir)?;
        // 备注：缺失或结构异常时同样必须停止，直接复用 receipts::load_records 的全部
        // 校验（表头、末行合计结构）及其已算好的第 9.5 节退货链备注。
        let receipts_index = ctx.receipts_index(input_dir)?;
        // 备注兜底：缺失或结构异常时同样必须停止，直接复用已上传家电电脑/已上传数码
        // 两个 Job 各自的全部校验（文件发现、表头、第26列起字段解析）。
        let appliance =
            uploaded::status_indices_in_context(input_dir, &uploaded::UPLOADED_APPLIANCE, ctx)?;
        let digital =
            uploaded::status_indices_in_context(input_dir, &uploaded::UPLOADED_DIGITAL, ctx)?;

        let mut records = Vec::new();
        for row in 3..last_row {
            records.push(read_row(sheet, &columns, row, &file, &sheet_name)?);
        }

        let mut reconciler = SalesCouponReconciler::new(
            &reference_fixes,
            &authority,
            &invoice_index,
            &receipts_index,
            &appliance,
            &digital,
        );
        let table = reconciler.reconcile_table(records);
        ctx.record_stats(reconciler.stats());
        Ok(table)
    }
}

/// 补贴额：取源字段`合计`，按 10.7 节尾差规则统一为两位小数；为空或超出容差时终止。
fn parse_subsidy(
    cell: &RawCell,
    file: &str,
    sheet: &str,
    row: u32,
) -> Result<Decimal, ProcessError> {
    let Some(raw) = cell_amount(cell).ok().flatten() else {
        return Err(data_error(
            file,
            sheet,
            row,
            "合计",
            cell.to_string(),
            "补贴额为空或无法解析为数值".to_string(),
        ));
    };
    numbers::to_cents(raw).ok_or_else(|| {
        data_error(
            file,
            sheet,
            row,
            "合计",
            cell.to_string(),
            "金额与最接近的两位小数之差超出0.000001元容差".to_string(),
        )
    })
}

fn read_row(
    sheet: &SheetGrid,
    columns: &SourceColumns,
    row: u32,
    file: &str,
    sheet_name: &str,
) -> Result<CouponRecord, ProcessError> {
    let text_at = |col: u32, field: &'static str| -> Result<String, ProcessError> {
        let cell = sheet.cell(row, col);
        cell_text(&cell)
            .map_err(|detail| data_error(file, sheet_name, row, field, cell.to_string(), detail))
    };

    Ok(CouponRecord {
        doc_no: text_at(columns.doc_no, "单据号")?,
        doc_date: parse_date_field(
            &sheet.cell(row, columns.doc_date),
            "单据日期",
            file,
            sheet_name,
            row,
        )?,
        product_name: text_at(columns.product_name, "商品名称")?,
        brand: text_at(columns.brand, "品牌")?,
        finance_category: text_at(columns.finance_category, "财务大类")?,
        subsidy: parse_subsidy(&sheet.cell(row, columns.total), file, sheet_name, row)?,
        summary: text_at(columns.summary, "明细摘要")?,
    })
}

fn quantity_of(subsidy: Decimal) -> i64 {
    use std::cmp::Ordering;
    match subsidy.cmp(&Decimal::ZERO) {
        Ordering::Greater => 1,
        Ordering::Equal => 0,
        Ordering::Less => -1,
    }
}

/// 销售用券情况统计对账器：封装参考号修正表与权威校验、发票/收款单单据号关联、品类路由与多阶段备注级联
struct SalesCouponReconciler<'a> {
    reference_fixes: &'a MultiValueIndex,
    authority: &'a HashSet<String>,
    invoice_index: &'a MultiValueIndex,
    receipts_index: &'a MultiValueIndex,
    appliance: &'a UploadStatusIndex,
    digital: &'a UploadStatusIndex,
    stats: MatchStats,
}

impl<'a> SalesCouponReconciler<'a> {
    fn new(
        reference_fixes: &'a MultiValueIndex,
        authority: &'a HashSet<String>,
        invoice_index: &'a MultiValueIndex,
        receipts_index: &'a MultiValueIndex,
        appliance: &'a UploadStatusIndex,
        digital: &'a UploadStatusIndex,
    ) -> Self {
        Self {
            reference_fixes,
            authority,
            invoice_index,
            receipts_index,
            appliance,
            digital,
            stats: MatchStats::default(),
        }
    }

    fn reconcile_record(&mut self, record: CouponRecord) -> Row {
        let quantity = quantity_of(record.subsidy);
        let match_doc_no = build_match_doc_no(&record.doc_date, &record.doc_no);
        // §10.6：优先按匹配单据号查参考号修正表（命中即直接采用，不经银联权威集过滤）；未命中时回退摘要提取。
        let reference = match self.reference_fixes.resolve(Some(&match_doc_no)) {
            PriorityOutcome::NoHit => reference_outcome(&record.summary, self.authority),
            outcome => outcome,
        }
        .into_unique(self.stats.ambiguous_counter(AmbiguityKind::Reference));
        let invoice_no = self
            .invoice_index
            .resolve(Some(&match_doc_no))
            .into_unique(self.stats.ambiguous_counter(AmbiguityKind::InvoiceNo));
        let receipts_hit = self
            .receipts_index
            .resolve(Some(&match_doc_no))
            .into_unique(self.stats.ambiguous_counter(AmbiguityKind::Receipts));
        let fill = receipts_hit.is_some().then_some(Fill::Pink);

        let identity = crate::utils::product::ProductIdentity::from_sales(
            &record.brand,
            &record.finance_category,
        );
        let uploaded = if identity.category == "数码" {
            self.digital
        } else {
            self.appliance
        };

        let (hit_kind, remark) = match receipts_hit {
            Some(value) => (HitKind::Receipts, Some(value)),
            None => match uploaded.matched(
                reference.as_deref(),
                invoice_no.as_deref(),
                self.stats.ambiguous_counter(AmbiguityKind::UploadStatus),
            ) {
                Some((UploadKey::Reference, status)) => (HitKind::Reference, Some(status)),
                Some((UploadKey::InvoiceNo, status)) => (HitKind::Invoice, Some(status)),
                None => (HitKind::NotUploaded, None),
            },
        };
        self.stats.record_hit(hit_kind);

        // 10.12.3 节：两阶段均未命中（含歧义、空键）时，备注固定填“未上传”，不沉底不填色；
        // 空值从不参与前两阶段的匹配，这里只是给最终仍为空的结果一个统一的文本标记。
        let remark_text = remark.unwrap_or_else(|| "未上传".to_string());

        let values = vec![
            text_value(record.doc_no),
            record.doc_date,
            text_value(record.product_name),
            text_value(identity.brand),
            text_value(identity.category),
            Value::Decimal(record.subsidy),
            Value::Integer(quantity),
            reference.map_or(Value::Empty, Value::Text),
            invoice_no.map_or(Value::Empty, Value::Text),
            text_value(match_doc_no),
            Value::Text(remark_text),
        ];
        Row { values, fill }
    }

    pub(crate) fn reconcile_table(
        &mut self,
        records: impl IntoIterator<Item = CouponRecord>,
    ) -> Table {
        let rows: Vec<Row> = records
            .into_iter()
            .map(|record| self.reconcile_record(record))
            .collect();

        // 命中收款单统计备注的记录沉底并保持粉色；其余保持原相对顺序（各自稳定分区）。
        let (mut top, bottom): (Vec<_>, Vec<_>) =
            rows.into_iter().partition(|r| r.fill != Some(Fill::Pink));
        top.extend(bottom);

        assert_eq!(self.stats.total_hits(), top.len());
        Table {
            columns: output_columns(),
            rows: top,
        }
    }

    pub(crate) fn stats(&self) -> MatchStats {
        self.stats
    }
}

#[cfg(test)]
fn to_row(
    record: CouponRecord,
    authority: &HashSet<String>,
    invoice_index: &MultiValueIndex,
    receipts_index: &MultiValueIndex,
    uploaded_by_reference: &MultiValueIndex,
    uploaded_by_invoice_no: &MultiValueIndex,
    stats: &mut MatchStats,
) -> Row {
    let appliance = UploadStatusIndex::new(
        uploaded_by_reference.clone(),
        uploaded_by_invoice_no.clone(),
    );
    let digital = UploadStatusIndex::default();
    let empty_fixes = MultiValueIndex::new();
    let mut reconciler = SalesCouponReconciler::new(
        &empty_fixes,
        authority,
        invoice_index,
        receipts_index,
        &appliance,
        &digital,
    );
    reconciler.stats = *stats;
    let row = reconciler.reconcile_record(record);
    *stats = reconciler.stats;
    row
}

fn output_columns() -> Vec<Column> {
    vec![
        Column {
            name: "单据号",
            ty: ColumnType::Text,
        },
        Column {
            name: "单据日期",
            ty: ColumnType::Date,
        },
        Column {
            name: "商品名称",
            ty: ColumnType::Text,
        },
        Column {
            name: "品牌",
            ty: ColumnType::Text,
        },
        Column {
            name: "财务大类",
            ty: ColumnType::Text,
        },
        Column {
            name: "补贴额",
            ty: ColumnType::Decimal(crate::model::DecimalScale::Two),
        },
        Column {
            name: "数量",
            ty: ColumnType::Integer,
        },
        Column {
            name: "参考号",
            ty: ColumnType::Text,
        },
        Column {
            name: "数电发票号码",
            ty: ColumnType::Text,
        },
        Column {
            name: "匹配单据号",
            ty: ColumnType::Text,
        },
        Column {
            name: "备注",
            ty: ColumnType::Text,
        },
    ]
}

// ---------------------------------------------------------------------------
// 10.6 节：可选参考号修正表读取（按匹配单据号精确查找，绝对正确，文件缺失或为空时跳过）。
// ---------------------------------------------------------------------------

fn load_reference_fixes(input_dir: &Path) -> Result<MultiValueIndex, ProcessError> {
    let Some(path) = find_optional_csv_file(input_dir, REFERENCE_FIX_STEM)? else {
        return Ok(MultiValueIndex::new());
    };
    let file = path.file_name().unwrap().to_string_lossy().into_owned();
    let raw = std::fs::read_to_string(&path)
        .map_err(|error| ProcessError::Read(format!("读取 {file} 失败：{error}")))?;
    let text = raw.strip_prefix('\u{feff}').unwrap_or(&raw);
    if text.trim().is_empty() {
        return Ok(MultiValueIndex::new());
    }

    let mut rows = parse_csv_rows(text)
        .map_err(|detail| ProcessError::Structure {
            file: file.clone(),
            sheet: String::new(),
            detail,
        })?
        .into_iter()
        .filter(|row| row.iter().any(|cell| !cell.trim().is_empty()));
    let Some(header_row) = rows.next() else {
        return Ok(MultiValueIndex::new());
    };
    let header: Vec<String> = header_row.iter().map(|c| c.trim().to_string()).collect();
    let [key_col, ref_col] =
        required_columns(&header, ["匹配参考号", "参考号"]).map_err(|detail| {
            ProcessError::Structure {
                file,
                sheet: String::new(),
                detail: format!("第1行表头：{detail}"),
            }
        })?;
    let key_idx = (key_col - 1) as usize;
    let ref_idx = (ref_col - 1) as usize;

    let mut index = MultiValueIndex::new();
    for row in rows {
        let key = row.get(key_idx).map_or("", |s| s.trim());
        let reference = row.get(ref_idx).map_or("", |s| s.trim());
        if !key.is_empty() && !reference.is_empty() {
            index.insert(key, reference);
        }
    }
    Ok(index)
}

/// 轻量 RFC-4180 CSV 解析：支持 `\r\n`/`\n`、双引号字段与 `""` 转义；
/// 遇到未闭合双引号或闭合引号后存在非法字符时报错，避免静默丢行。
fn parse_csv_rows(content: &str) -> Result<Vec<Vec<String>>, String> {
    let mut rows = Vec::new();
    let mut row = Vec::new();
    let mut field = String::new();
    let mut chars = content.chars().peekable();
    let mut in_quotes = false;
    let mut after_closing_quote = false;

    while let Some(ch) = chars.next() {
        if in_quotes {
            if ch == '"' {
                if chars.peek() == Some(&'"') {
                    chars.next();
                    field.push('"');
                } else {
                    in_quotes = false;
                    after_closing_quote = true;
                }
            } else {
                field.push(ch);
            }
            continue;
        }
        if after_closing_quote {
            match ch {
                ',' => {
                    row.push(std::mem::take(&mut field));
                    after_closing_quote = false;
                }
                '\r' => {
                    if chars.peek() == Some(&'\n') {
                        chars.next();
                    }
                    row.push(std::mem::take(&mut field));
                    rows.push(std::mem::take(&mut row));
                    after_closing_quote = false;
                }
                '\n' => {
                    row.push(std::mem::take(&mut field));
                    rows.push(std::mem::take(&mut row));
                    after_closing_quote = false;
                }
                ' ' | '\t' => {}
                other => {
                    return Err(format!("CSV 格式异常：闭合引号后出现意外字符 '{other}'"));
                }
            }
            continue;
        }
        match ch {
            '"' if field.trim().is_empty() => {
                field.clear();
                in_quotes = true;
            }
            ',' => {
                row.push(std::mem::take(&mut field));
            }
            '\r' => {
                if chars.peek() == Some(&'\n') {
                    chars.next();
                }
                row.push(std::mem::take(&mut field));
                rows.push(std::mem::take(&mut row));
            }
            '\n' => {
                row.push(std::mem::take(&mut field));
                rows.push(std::mem::take(&mut row));
            }
            _ => field.push(ch),
        }
    }
    if in_quotes {
        return Err("CSV 格式异常：存在未闭合的双引号".to_string());
    }
    if !field.is_empty() || !row.is_empty() || after_closing_quote {
        row.push(field);
        rows.push(row);
    }
    Ok(rows)
}

// ---------------------------------------------------------------------------
// 10.6 节：参考号提取（两级优先级，命中即停，同级内先去重再判定）。
// ---------------------------------------------------------------------------

#[cfg(test)]
fn extract_reference(summary: &str, authority: &HashSet<String>) -> Option<String> {
    reference_outcome(summary, authority).into_unique(&mut 0)
}

fn reference_outcome(summary: &str, authority: &HashSet<String>) -> PriorityOutcome {
    if summary.trim().is_empty() {
        return PriorityOutcome::NoHit;
    }
    match PriorityOutcome::resolve(as_is_hits(summary, authority)) {
        PriorityOutcome::NoHit => {}
        outcome => return outcome,
    }
    PriorityOutcome::resolve(eleven_digit_hits(summary, authority))
}

fn reference_pattern() -> &'static Regex {
    static RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"[0-9]{11}N").unwrap());
    &RE
}

fn eleven_digit_pattern() -> &'static Regex {
    static RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"[0-9]{11}").unwrap());
    &RE
}

/// 第 2 级（§10.6.2）：读取完整连续的 11 位数字并补大写 `N`；前导不得紧邻 ASCII 字母/数字，
/// 后续连续 ASCII 字母/数字串须为空或纯字母尾缀（允许纠正非标准字母尾缀，不得含数字或跨段拼接）。
fn eleven_digit_hits<'a>(
    summary: &'a str,
    authority: &'a HashSet<String>,
) -> impl Iterator<Item = String> + 'a {
    eleven_digit_pattern()
        .find_iter(summary)
        .filter(move |m| {
            let tail_len = summary[m.end()..]
                .find(|c: char| !c.is_ascii_alphanumeric())
                .unwrap_or(summary.len() - m.end());
            let tail = &summary[m.end()..m.end() + tail_len];
            text::has_isolated_boundaries(summary, m.start(), m.end() + tail_len)
                && tail.bytes().all(|b| b.is_ascii_alphabetic())
        })
        .map(|m| format!("{}N", m.as_str()))
        .filter(move |candidate| authority.contains(candidate))
}

/// 第 1 级：原样提取完整`[0-9]{11}N`片段，前后不得紧邻数字或字母。
fn as_is_hits<'a>(
    summary: &'a str,
    authority: &'a HashSet<String>,
) -> impl Iterator<Item = &'a str> {
    reference_pattern()
        .find_iter(summary)
        .filter(move |m| text::has_isolated_boundaries(summary, m.start(), m.end()))
        .map(|m| m.as_str())
        .filter(move |&candidate| authority.contains(candidate))
}

#[cfg(test)]
mod tests {
    use rust_xlsxwriter::Workbook;

    use super::*;
    use crate::jobs::{
        MERCHANT_APPLIANCE, MERCHANT_DIGITAL, invoice, receipts, refund, unionpay, uploaded,
    };
    use crate::test_support::unique_temp_path;
    use std::rc::Rc;

    fn authority_of(values: &[&str]) -> HashSet<String> {
        values.iter().map(ToString::to_string).collect()
    }

    #[test]
    fn conflicting_reference_statuses_are_ambiguous_not_last_wins() {
        let authority = authority_of(&["11111111111N"]);
        let empty = MultiValueIndex::new();
        let mut by_reference = MultiValueIndex::new();
        by_reference.insert("11111111111N", "已回款");
        by_reference.insert("11111111111N", "审核终止");
        let mut stats = MatchStats::default();
        let row = to_row(
            CouponRecord {
                doc_no: "ZFFX000001".into(),
                doc_date: Value::Empty,
                product_name: String::new(),
                brand: String::new(),
                finance_category: String::new(),
                subsidy: Decimal::ONE,
                summary: "11111111111N".into(),
            },
            &authority,
            &empty,
            &empty,
            &by_reference,
            &empty,
            &mut stats,
        );
        assert_eq!(row.values[10], Value::Text("未上传".into()));
        assert_eq!(stats.ambiguous_count(AmbiguityKind::UploadStatus), 1);
    }

    /// 第10.12.2节：参考号歧义按未命中处理，降级到数电发票号码匹配。
    fn upload_stage_row(
        by_reference: &MultiValueIndex,
        by_invoice_no: &MultiValueIndex,
        stats: &mut MatchStats,
    ) -> Row {
        let authority = authority_of(&["11111111111N"]);
        let date = Value::Date(chrono::NaiveDate::from_ymd_opt(2026, 8, 29).unwrap());
        let mut invoices = MultiValueIndex::new();
        invoices.insert(build_match_doc_no(&date, "ZFFX000001"), "INV1");
        to_row(
            CouponRecord {
                doc_no: "ZFFX000001".into(),
                doc_date: date,
                product_name: String::new(),
                brand: String::new(),
                finance_category: String::new(),
                subsidy: Decimal::ONE,
                summary: "11111111111N".into(),
            },
            &authority,
            &invoices,
            &MultiValueIndex::new(),
            by_reference,
            by_invoice_no,
            stats,
        )
    }

    fn conflicting_reference() -> MultiValueIndex {
        let mut index = MultiValueIndex::new();
        index.insert("11111111111N", "已回款");
        index.insert("11111111111N", "审核终止");
        index
    }

    #[test]
    fn ambiguous_reference_falls_through_to_invoice_hit() {
        let mut by_invoice = MultiValueIndex::new();
        by_invoice.insert("INV1", "待审核");
        let mut stats = MatchStats::default();
        let row = upload_stage_row(&conflicting_reference(), &by_invoice, &mut stats);
        assert_eq!(row.values[10], Value::Text("待审核".into()));
        assert_eq!(stats.hits(), [0, 0, 1, 0]);
        assert_eq!(stats.ambiguous_count(AmbiguityKind::UploadStatus), 1);
    }

    #[test]
    fn identical_reference_statuses_count_as_one_hit() {
        let mut by_reference = MultiValueIndex::new();
        by_reference.insert("11111111111N", "已回款");
        by_reference.insert("11111111111N", "已回款");
        let mut stats = MatchStats::default();
        let row = upload_stage_row(&by_reference, &MultiValueIndex::new(), &mut stats);
        assert_eq!(row.values[10], Value::Text("已回款".into()));
        assert_eq!(stats.hits(), [0, 1, 0, 0]);
        assert_eq!(stats.ambiguous_count(AmbiguityKind::UploadStatus), 0);
    }

    #[test]
    fn record_ambiguous_on_both_upload_keys_counts_once() {
        let mut by_invoice = MultiValueIndex::new();
        by_invoice.insert("INV1", "待审核");
        by_invoice.insert("INV1", "审核失败");
        let mut stats = MatchStats::default();
        let row = upload_stage_row(&conflicting_reference(), &by_invoice, &mut stats);
        assert_eq!(row.values[10], Value::Text("未上传".into()));
        assert_eq!(stats.ambiguous_count(AmbiguityKind::UploadStatus), 1);
    }

    #[test]
    fn quantity_sign_matches_subsidy() {
        assert_eq!(quantity_of("10.00".parse().unwrap()), 1);
        assert_eq!(quantity_of("0.00".parse().unwrap()), 0);
        assert_eq!(quantity_of("-10.00".parse().unwrap()), -1);
    }

    #[test]
    fn as_is_hits_requires_isolated_match_in_authority() {
        let authority = authority_of(&["16867252734N"]);
        assert_eq!(
            as_is_hits("摘要16867252734N末尾", &authority).collect::<Vec<_>>(),
            ["16867252734N"]
        );
        // 紧邻的后续数字使其成为更长数字串的一部分，不得原样提取。
        assert!(
            as_is_hits("摘要16867252734N9末尾", &authority)
                .next()
                .is_none()
        );
        // 格式正确但不在权威校验集中的值不得输出。
        assert!(
            as_is_hits("摘要99999999999N末尾", &authority)
                .next()
                .is_none()
        );
    }

    #[test]
    fn extracts_reference_via_as_is_match() {
        let authority = authority_of(&["16867252734N"]);
        assert_eq!(
            extract_reference("参考号：16867252734N。", &authority),
            Some("16867252734N".to_string())
        );
    }

    #[test]
    fn falls_back_to_zero_edit_when_n_suffix_missing() {
        let authority = authority_of(&["16867252734N"]);
        // 只有 11 位数字，缺少末尾大写 N；原样提取无结果，补上 N 后命中。
        assert_eq!(
            extract_reference("单号16867252734完成", &authority),
            Some("16867252734N".to_string())
        );
        // 第 2 级允许纠正非标准纯字母尾缀，但不得绕过第 1 级边界守卫从更长字母数字串中截取。
        for valid in [
            "16867252734W",
            "16867252734w",
            "16867252734M",
            "16867252734n",
            "16867252734nN",
            "16867252734H",
            "16867252734B",
            "册号0002953.16867252734W",
        ] {
            assert_eq!(
                extract_reference(valid, &authority),
                Some("16867252734N".to_string()),
                "{valid}"
            );
        }
        for rejected in [
            "摘要16867252734N9末尾",
            "SN16867252734",
            "ABC16867252734N",
            "16867252734XYZ99",
            "168672527345",
        ] {
            assert_eq!(extract_reference(rejected, &authority), None, "{rejected}");
        }
    }

    #[test]
    fn blank_or_unrelated_summary_yields_none() {
        let authority = authority_of(&["16867252734N"]);
        assert_eq!(extract_reference("", &authority), None);
        assert_eq!(extract_reference("预售", &authority), None);
    }

    // --- 集成测试：构造一份门店银联样本建立权威校验集，再跑完整 CouponsJob。 ---

    fn write_unionpay_fixture(dir: &Path, retrieval_no: &str) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("对账数据").unwrap();
        sheet.write_string(0, 0, "汇总").unwrap();
        for (col, header) in unionpay::HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        let row: [&str; 26] = [
            "20260914",
            "2026-09-14 10:18:09",
            "T001",
            "消费",
            "622***1234",
            "100.00",
            "100.00",
            "1.00",
            "0.50",
            "0.50",
            "SN0001",
            retrieval_no,
            "借记卡",
            "工商银行",
            "89813014812B06R",
            "某门店",
            "门店简",
            "ORDER1",
            "AC0001",
            "云闪付",
            "分店A",
            "0.00",
            "0.00",
            "备注文字",
            "",
            "buyer001",
        ];
        for (col, value) in row.iter().enumerate() {
            sheet.write_string(2, col as u16, *value).unwrap();
        }
        sheet.write_string(3, 0, unionpay::D1_NOTICE).unwrap();
        workbook
            .save(dir.join("89813014812B06R_MX_20260914101809_1.xlsx"))
            .unwrap();
    }

    /// 构造一份最小合法的发票明细样本（单工作表、30 字段表头），供数电发票号码匹配测试；
    /// `rows`为`(备注信息, 数电发票号码)`对，其余字段使用固定合法占位值。
    fn write_invoice_fixture(dir: &Path, rows: &[(&str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("发票_20260914").unwrap();
        for (col, header) in invoice::SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(5, col as u16, *header).unwrap();
        }
        for (index, (remark, invoice_no)) in rows.iter().enumerate() {
            let row = (6 + index) as u32;
            let values: [&str; 30] = [
                "ORDER001",
                "2026-09-14 09:00:00",
                "2026-09-14 10:00:00",
                "蓝票",
                "数电发票",
                "正常发票",
                "",
                "",
                invoice_no,
                "张三",
                "",
                "",
                "",
                "",
                "",
                "商品甲",
                "100.00",
                "13%",
                "88.50",
                "11.50",
                remark,
                "总店",
                "自动开票",
                "开票员甲",
                "收款人甲",
                "复核人甲",
                "",
                "开票完成",
                "操作人甲",
                "已打印",
            ];
            for (col, value) in values.iter().enumerate() {
                sheet.write_string(row, col as u16, *value).unwrap();
            }
        }
        workbook.save(dir.join("发票_20260914.xlsx")).unwrap();
    }

    /// 构造一份最小合法的收款单统计样本（单工作表、60 字段表头、标题+表头+合计结构），
    /// 供备注匹配测试；`rows`为`(日期, 单据号, 销售类别, 原票号)`四元组，其余字段留空。
    /// `销售类别="退货"`可直接得到非空初始备注`退货-退单`，无需再构造跨阶段关联。
    fn write_receipts_fixture(dir: &Path, rows: &[(&str, &str, &str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, "标题").unwrap();
        for (col, header) in receipts::SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        for (index, (date, doc_no, sale_category, original_ticket_no)) in rows.iter().enumerate() {
            let row = (2 + index) as u32;
            sheet.write_string(row, 0, *date).unwrap(); // 日期
            sheet.write_string(row, 2, *doc_no).unwrap(); // 单据号
            sheet.write_string(row, 8, *sale_category).unwrap(); // 销售类别
            sheet.write_string(row, 40, *original_ticket_no).unwrap(); // 原票号
        }
        let total_row = (2 + rows.len()) as u32;
        sheet.write_string(total_row, 0, "合计").unwrap();
        workbook.save(dir.join("收款单统计.xlsx")).unwrap();
    }

    /// 构造一份最小合法的已上传数据样本（单工作表、58 字段表头：前25列固定 + 对应
    /// 数据组的尾部字段名），供备注兜底匹配测试；`rows`为
    /// `(实时清分UUID, 检索参考号, 状态, 发票号码)`四元组，其余字段留空。
    fn write_uploaded_fixture(
        dir: &Path,
        merchant_no: &str,
        tail: &[uploaded::TailField],
        rows: &[(&str, &str, &str, &str)],
    ) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, "标题").unwrap();
        for (col, header) in uploaded::FRONT_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        for (col, field) in tail.iter().enumerate() {
            sheet
                .write_string(
                    1,
                    (uploaded::FRONT_HEADERS.len() + col) as u16,
                    field.synonyms[0],
                )
                .unwrap();
        }
        for (index, (uuid, reference, status, invoice_no)) in rows.iter().enumerate() {
            let row = (2 + index) as u32;
            sheet.write_string(row, 0, *uuid).unwrap(); // 实时清分UUID
            sheet.write_string(row, 1, merchant_no).unwrap(); // 商户号
            sheet.write_string(row, 6, *reference).unwrap(); // 检索参考号
            sheet.write_string(row, 8, *status).unwrap(); // 状态
            sheet.write_string(row, 19, *invoice_no).unwrap(); // 发票号码
        }
        workbook
            .save(dir.join(format!("MER_{merchant_no}_20260914101809_yjhx.xlsx")))
            .unwrap();
    }

    /// 写入一份没有明细的最小合法回款明细样本（家电电脑或数码），仅用于满足已上传数据
    /// 内部匹配补贴金额时的前置依赖存在；24列表头取回款明细的统一确认名称，对两个数据组
    /// 的必需字段判定均有效。
    fn write_empty_refund_fixture(dir: &Path, filename: &str) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        for (col, header) in refund::OUTPUT_FIELDS.iter().enumerate() {
            sheet.write_string(0, col as u16, *header).unwrap();
        }
        workbook.save(dir.join(filename)).unwrap();
    }

    /// 两个已上传数据组各写入一份没有明细的最小合法样本，并同时写入两份空回款明细样本
    /// （已上传数据内部会按订单号/检索参考号匹配回款明细的补贴金额），仅用于
    /// 满足前置依赖存在。
    fn write_empty_uploaded_fixtures(dir: &Path) {
        write_empty_refund_fixture(dir, "2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_empty_refund_fixture(dir, "2026年数码补贴明细已经回款下发.xlsx");
        write_uploaded_fixture(dir, MERCHANT_APPLIANCE, &uploaded::APPLIANCE_TAIL, &[]);
        write_uploaded_fixture(dir, MERCHANT_DIGITAL, &uploaded::DIGITAL_TAIL, &[]);
    }

    fn write_coupons_workbook(dir: &Path, rows: &[(&str, &str, &str, &str, &str, &str, &str)]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, TITLE).unwrap();
        for (col, header) in SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        for (index, (doc_no, doc_date, product_name, brand, finance_category, summary, total)) in
            rows.iter().enumerate()
        {
            let row = (2 + index) as u32;
            sheet
                .write_string(row, (COL_DOC_NO - 1) as u16, *doc_no)
                .unwrap();
            sheet
                .write_string(row, (COL_DOC_DATE - 1) as u16, *doc_date)
                .unwrap();
            sheet
                .write_string(row, (COL_PRODUCT_NAME - 1) as u16, *product_name)
                .unwrap();
            sheet
                .write_string(row, (COL_BRAND - 1) as u16, *brand)
                .unwrap();
            sheet
                .write_string(row, (COL_FINANCE_CATEGORY - 1) as u16, *finance_category)
                .unwrap();
            sheet
                .write_string(row, (COL_SUMMARY - 1) as u16, *summary)
                .unwrap();
            sheet
                .write_number(row, (COL_TOTAL - 1) as u16, total.parse::<f64>().unwrap())
                .unwrap();
        }
        sheet
            .write_string((2 + rows.len()) as u32, 0, "合计")
            .unwrap();
        workbook.save(dir.join(FILE_NAME)).unwrap();
    }

    #[test]
    fn scopes_status_lookup_and_never_guesses_reference_digits() {
        let dir = unique_temp_path("coupons-scoped-reference");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(
            &dir,
            &[("销售日期:2026-08-29 单据号:收款ZFFX000009", "INVOICE")],
        );
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[("A", "16867252734N", "家电状态", "INVOICE")],
        );
        write_uploaded_fixture(
            &dir,
            MERCHANT_DIGITAL,
            &uploaded::DIGITAL_TAIL,
            &[("D", "16867252734N", "数码状态", "INVOICE")],
        );
        let summaries = [
            "16867252734N",
            "16867252734W",
            "16867252734M",
            "16867252734n",
            "16867252734nN",
            "16867252734H",
            "16867252734B",
            "16867252734",
            "168672 52734N",
            "1686725273",
            "16867252739",
            "168672527340",
        ];
        for (category, expected) in [
            ("家电", "家电状态"),
            ("数码", "数码状态"),
            ("新业务类", "数码状态"),
        ] {
            let mut rows: Vec<_> = summaries
                .iter()
                .map(|summary| {
                    (
                        "收款X",
                        "2026-08-29",
                        "商品",
                        "品牌",
                        category,
                        *summary,
                        "10",
                    )
                })
                .collect();
            rows.push((
                "收款ZFFX000009",
                "2026-08-29",
                "商品",
                "品牌",
                category,
                "",
                "10",
            ));
            write_coupons_workbook(&dir, &rows);
            let table = CouponsJob.run(&dir).unwrap();
            for row in &table.rows[..8] {
                assert_eq!(row.values[7], Value::Text("16867252734N".into()));
                assert_eq!(row.values[10], Value::Text(expected.into()));
            }
            for row in &table.rows[8..12] {
                assert_eq!(row.values[7], Value::Empty);
                assert_eq!(row.values[10], Value::Text("未上传".into()));
            }
            assert_eq!(table.rows[12].values[10], Value::Text(expected.into()));
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn missing_or_blank_reference_status_uses_only_same_group_invoice_status() {
        let dir = unique_temp_path("coupons-scoped-fallback");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734W");
        write_invoice_fixture(
            &dir,
            &[("销售日期:2026-08-29 单据号:收款ZFFX000009", "INVOICE")],
        );
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);
        write_uploaded_fixture(
            &dir,
            MERCHANT_DIGITAL,
            &uploaded::DIGITAL_TAIL,
            &[("D", "", "数码状态", "INVOICE")],
        );
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000009",
                "2026-08-29",
                "商品",
                "品牌",
                "家电",
                "16867252734W",
                "10",
            )],
        );
        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[7], Value::Empty);
        assert_eq!(table.rows[0].values[10], Value::Text("未上传".into()));
        write_unionpay_fixture(&dir, "16867252734N");
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[
                ("A", "16867252734N", "", ""),
                ("B", "", "发票状态", "INVOICE"),
            ],
        );
        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[7], Value::Text("16867252734N".into()));
        assert_eq!(table.rows[0].values[10], Value::Text("发票状态".into()));
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn end_to_end_extracts_reference_and_generates_match_doc_no() {
        let dir = unique_temp_path("coupons-happy-path");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        // 第一条发票明细的匹配单据号与销售明细第一行一致，可用于命中数电发票号码；
        // 第二行销售明细的匹配单据号在发票明细中没有对应记录，应留空。
        write_invoice_fixture(
            &dir,
            &[(
                "销售日期:2026-08-29 单据号:收款ZFFX000003",
                "24312000000000000009",
            )],
        );
        // 收款单统计中没有任何匹配单据号能命中这两行，备注列应全部留空、不触发沉底。
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);
        write_coupons_workbook(
            &dir,
            &[
                (
                    "收款ZFFX000003",
                    "2026-08-29",
                    "商品甲",
                    "品牌甲",
                    "家电",
                    "参考号：16867252734N",
                    "299.85",
                ),
                (
                    "ZFFX000004",
                    "2026-08-30",
                    "商品乙",
                    "品牌乙",
                    "数码",
                    "无编号信息",
                    "-50.00",
                ),
            ],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.columns.len(), 11);
        assert_eq!(table.rows.len(), 2);

        // 第一行：参考号原样命中，补贴额为正，数量为 1，匹配单据号保留“收款”前缀已剥离后拼接，
        // 并按匹配单据号在发票明细中唯一命中数电发票号码。
        assert_eq!(
            table.rows[0].values[0],
            Value::Text("收款ZFFX000003".to_string())
        );
        assert_eq!(
            table.rows[0].values[5],
            Value::Decimal("299.85".parse().unwrap())
        );
        assert_eq!(table.rows[0].values[6], Value::Integer(1));
        assert_eq!(
            table.rows[0].values[7],
            Value::Text("16867252734N".to_string())
        );
        assert_eq!(
            table.rows[0].values[8],
            Value::Text("24312000000000000009".to_string())
        );
        assert_eq!(
            table.rows[0].values[9],
            Value::Text("260829ZFFX000003".to_string())
        );
        // 收款单统计及已上传数据（本用例为空样本）均无命中，备注按10.12.3节固定为“未上传”。
        assert_eq!(table.rows[0].values[10], Value::Text("未上传".to_string()));
        assert_eq!(table.rows[0].fill, None); // 未命中备注，不沉底不填色

        // 第二行：摘要中无编号，参考号留空；补贴额为负，数量为 -1；
        // 匹配单据号在发票明细中无对应记录，数电发票号码留空。
        assert_eq!(table.rows[1].values[6], Value::Integer(-1));
        assert_eq!(table.rows[1].values[7], Value::Empty);
        assert_eq!(table.rows[1].values[8], Value::Empty);
        assert_eq!(
            table.rows[1].values[9],
            Value::Text("260830ZFFX000004".to_string())
        );
        assert_eq!(table.rows[1].values[10], Value::Text("未上传".to_string()));
        assert_eq!(table.rows[1].fill, None);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn leaves_invoice_no_blank_when_match_doc_no_is_ambiguous_in_invoice_source() {
        let dir = unique_temp_path("coupons-invoice-ambiguous");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        // 两条发票明细生成相同的匹配单据号，但数电发票号码不同：属于歧义，不得任选。
        write_invoice_fixture(
            &dir,
            &[
                (
                    "销售日期:2026-08-29 单据号:收款ZFFX000003",
                    "24312000000000000001",
                ),
                (
                    "销售日期:2026-08-29 单据号:收款ZFFX000003",
                    "24312000000000000002",
                ),
            ],
        );
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[8], Value::Empty);
        assert_eq!(
            table.rows[0].values[9],
            Value::Text("260829ZFFX000003".to_string())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn matched_remark_sinks_to_bottom_with_pink_fill_and_unmatched_rows_keep_order() {
        let dir = unique_temp_path("coupons-remark-sink");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        // “退货”销售类别直接得到非空初始备注“退货-退单”，其匹配单据号与销售明细
        // 第一行（收款ZFFX000003 / 2026-08-29）一致，构成唯一命中。
        write_receipts_fixture(&dir, &[("2026-08-29", "收款ZFFX000003", "退货", "")]);
        write_empty_uploaded_fixtures(&dir);
        write_coupons_workbook(
            &dir,
            &[
                (
                    "收款ZFFX000003",
                    "2026-08-29",
                    "商品甲",
                    "品牌甲",
                    "家电",
                    "无编号",
                    "10.00",
                ),
                (
                    "ZFFX000004",
                    "2026-08-30",
                    "商品乙",
                    "品牌乙",
                    "数码",
                    "无编号",
                    "-5.00",
                ),
            ],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 2);

        // 未命中的第二行沉到顶部并保持原样；命中的第一行沉到底部，备注和粉色填充都到位。
        assert_eq!(
            table.rows[0].values[0],
            Value::Text("ZFFX000004".to_string())
        );
        assert_eq!(table.rows[0].values[10], Value::Text("未上传".to_string()));
        assert_eq!(table.rows[0].fill, None);

        assert_eq!(
            table.rows[1].values[0],
            Value::Text("收款ZFFX000003".to_string())
        );
        assert_eq!(
            table.rows[1].values[10],
            Value::Text("退货-退单".to_string())
        );
        assert_eq!(table.rows[1].fill, Some(Fill::Pink));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn empty_remark_in_a_hit_group_does_not_cause_ambiguity() {
        let dir = unique_temp_path("coupons-remark-blank-not-ambiguous");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        // 两条收款单统计明细命中同一个匹配单据号：一条“退货”产生非空备注“退货-退单”，
        // 一条“正常销售”且未被关联匹配命中、初始备注为空。规则 A 下空备注不参与歧义
        // 判定，去重后非空备注唯一，应正常命中“退货-退单”，不算歧义。
        write_receipts_fixture(
            &dir,
            &[
                ("2026-08-29", "收款ZFFX000003", "退货", ""),
                ("2026-08-29", "收款ZFFX000003", "正常销售", ""),
            ],
        );
        write_empty_uploaded_fixtures(&dir);
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[10],
            Value::Text("退货-退单".to_string())
        );
        assert_eq!(table.rows[0].fill, Some(Fill::Pink));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn falls_through_to_not_uploaded_when_match_doc_no_has_two_distinct_nonblank_remarks() {
        let dir = unique_temp_path("coupons-remark-ambiguous");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        // 同号记录分别为退单和被另一退单命中的正常销售原单，
        // 最终备注为“退货-退单”和“退货-原单”：属于歧义，不得任选，
        // 视为两阶段均未命中，备注按10.12.3节固定为“未上传”，不沉底、不上色。
        write_receipts_fixture(
            &dir,
            &[
                ("2026-08-29", "收款ZFFX000003", "退货", ""),
                ("2026-08-29", "收款ZFFX000003", "正常销售", ""),
                ("2026-08-29", "收款ZFFX000004", "退货", "260829ZFFX000003"),
            ],
        );
        write_empty_uploaded_fixtures(&dir);
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[10], Value::Text("未上传".to_string()));
        assert_eq!(table.rows[0].fill, None);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn falls_back_to_uploaded_status_by_reference_when_receipts_remark_is_blank() {
        let dir = unique_temp_path("coupons-uploaded-by-reference");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        // 换货单没有实际退货，收款单备注留空，销售用券继续走上传状态兜底。
        write_receipts_fixture(
            &dir,
            &[(
                "2026-08-29",
                "收款ZFFX000003",
                "同型号换货",
                "260828ORIGINAL",
            )],
        );
        write_empty_refund_fixture(&dir, "2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_empty_refund_fixture(&dir, "2026年数码补贴明细已经回款下发.xlsx");
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[("U001", "16867252734N", "已上传", "")],
        );
        write_uploaded_fixture(&dir, MERCHANT_DIGITAL, &uploaded::DIGITAL_TAIL, &[]);
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "参考号：16867252734N",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[10], Value::Text("已上传".to_string()));
        assert_eq!(table.rows[0].fill, None);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn falls_back_to_uploaded_status_by_invoice_no_when_reference_has_no_hit() {
        let dir = unique_temp_path("coupons-uploaded-by-invoice-no");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        // 摘要中没有可提取的参考号，主键（参考号）无命中，须降级到次键（数电发票号码）。
        write_invoice_fixture(
            &dir,
            &[(
                "销售日期:2026-08-29 单据号:收款ZFFX000003",
                "24312000000000000009",
            )],
        );
        write_receipts_fixture(&dir, &[]);
        write_empty_refund_fixture(&dir, "2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_empty_refund_fixture(&dir, "2026年数码补贴明细已经回款下发.xlsx");
        write_uploaded_fixture(&dir, MERCHANT_APPLIANCE, &uploaded::APPLIANCE_TAIL, &[]);
        write_uploaded_fixture(
            &dir,
            MERCHANT_DIGITAL,
            &uploaded::DIGITAL_TAIL,
            &[("U002", "", "已开票", "24312000000000000009")],
        );
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "数码",
                "无编号",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows[0].values[10], Value::Text("已开票".to_string()));
        assert_eq!(table.rows[0].fill, None);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reference_match_takes_priority_over_invoice_no_in_uploaded_status_lookup() {
        let dir = unique_temp_path("coupons-uploaded-priority");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(
            &dir,
            &[(
                "销售日期:2026-08-29 单据号:收款ZFFX000003",
                "24312000000000000009",
            )],
        );
        write_receipts_fixture(&dir, &[]);
        write_empty_refund_fixture(&dir, "2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_empty_refund_fixture(&dir, "2026年数码补贴明细已经回款下发.xlsx");
        // 参考号和数电发票号码分别命中不同状态：主键（参考号）命中的值必须胜出。
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[
                ("U003", "16867252734N", "参考号命中", ""),
                ("U004", "", "发票号命中", "24312000000000000009"),
            ],
        );
        write_uploaded_fixture(&dir, MERCHANT_DIGITAL, &uploaded::DIGITAL_TAIL, &[]);
        write_coupons_workbook(
            &dir,
            &[(
                "收款ZFFX000003",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "参考号：16867252734N",
                "10.00",
            )],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(
            table.rows[0].values[10],
            Value::Text("参考号命中".to_string())
        );

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn phase_two_hit_does_not_fill_pink_and_does_not_sink() {
        let dir = unique_temp_path("coupons-phase-two-no-pink-no-sink");
        std::fs::create_dir_all(&dir).unwrap();

        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        // 第一行命中第一阶段（收款单统计），将填粉色并沉底
        write_receipts_fixture(&dir, &[("2026-08-29", "收款ZFFX000001", "退货", "")]);
        write_empty_refund_fixture(&dir, "2026年家电类以旧换新补贴明细已经回款下发.xlsx");
        write_empty_refund_fixture(&dir, "2026年数码补贴明细已经回款下发.xlsx");
        // 第二行命中第二阶段（已上传数据），不填粉色、不沉底
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[("U001", "16867252734N", "已上传", "")],
        );
        write_uploaded_fixture(&dir, MERCHANT_DIGITAL, &uploaded::DIGITAL_TAIL, &[]);

        write_coupons_workbook(
            &dir,
            &[
                (
                    "收款ZFFX000001",
                    "2026-08-29",
                    "商品甲",
                    "品牌甲",
                    "家电",
                    "无编号",
                    "10.00",
                ),
                (
                    "收款ZFFX000002",
                    "2026-08-30",
                    "商品乙",
                    "品牌乙",
                    "家电",
                    "参考号：16867252734N",
                    "20.00",
                ),
                (
                    "收款ZFFX000003",
                    "2026-08-31",
                    "商品丙",
                    "品牌丙",
                    "家电",
                    "无编号",
                    "30.00",
                ),
            ],
        );

        let table = CouponsJob.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 3);

        // 前部：第二行（第二阶段命中）与第三行（未命中），保持在顶部且无填色
        assert_eq!(
            table.rows[0].values[0],
            Value::Text("收款ZFFX000002".to_string())
        );
        assert_eq!(table.rows[0].values[10], Value::Text("已上传".to_string()));
        assert_eq!(table.rows[0].fill, None);

        assert_eq!(
            table.rows[1].values[0],
            Value::Text("收款ZFFX000003".to_string())
        );
        assert_eq!(table.rows[1].values[10], Value::Text("未上传".to_string()));
        assert_eq!(table.rows[1].fill, None);

        // 底部：第一行（第一阶段命中），填粉色并沉底
        assert_eq!(
            table.rows[2].values[0],
            Value::Text("收款ZFFX000001".to_string())
        );
        assert_eq!(
            table.rows[2].values[10],
            Value::Text("退货-退单".to_string())
        );
        assert_eq!(table.rows[2].fill, Some(Fill::Pink));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_uploaded_source_missing() {
        let dir = unique_temp_path("coupons-missing-uploaded");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        write_receipts_fixture(&dir, &[]);
        write_coupons_workbook(
            &dir,
            &[(
                "Z1",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        // 已上传家电电脑/已上传数码样本文件缺失：必须停止，不得让备注兜底匹配静默跳过。
        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_title_mismatch() {
        let dir = unique_temp_path("coupons-bad-title");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);

        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, "错误标题").unwrap();
        for (col, header) in SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        sheet.write_string(2, 0, "合计").unwrap();
        workbook.save(dir.join(FILE_NAME)).unwrap();

        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_own_structure_error_before_checking_external_dependencies() {
        let dir = unique_temp_path("coupons-own-file-checked-first");
        std::fs::create_dir_all(&dir).unwrap();
        // 输入目录完全空白：销售用券情况统计.xlsx 与全部外部依赖（门店银联、发票明细、
        // 收款单统计、已上传数据）均缺失。按10.1节顺序，须先报告本任务自身输入文件缺失，
        // 不得让外部依赖缺失的错误抢先出现，掩盖了真正的问题（本文件根本不存在）。
        let error = CouponsJob.run(&dir).unwrap_err();
        match error {
            ProcessError::NoInput { pattern } => {
                assert_eq!(pattern, "销售用券情况统计.xlsx 或 销售用券情况统计.xls")
            }
            other => panic!("expected NoInput for {FILE_NAME}, got {other:?}"),
        }

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_authority_source_missing() {
        let dir = unique_temp_path("coupons-missing-authority");
        std::fs::create_dir_all(&dir).unwrap();
        write_coupons_workbook(
            &dir,
            &[(
                "Z1",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        // 门店银联样本文件缺失：必须停止，不得绕过权威校验集。
        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_invoice_source_missing() {
        let dir = unique_temp_path("coupons-missing-invoice");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_coupons_workbook(
            &dir,
            &[(
                "Z1",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        // 发票明细样本文件缺失：必须停止，不得让数电发票号码列全部留空后继续输出。
        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_receipts_source_missing() {
        let dir = unique_temp_path("coupons-missing-receipts");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        write_coupons_workbook(
            &dir,
            &[(
                "Z1",
                "2026-08-29",
                "商品甲",
                "品牌甲",
                "家电",
                "无编号",
                "10.00",
            )],
        );

        // 收款单统计样本文件缺失：必须停止，不得让备注列全部留空后继续输出。
        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_empty_subsidy_amount() {
        let dir = unique_temp_path("coupons-empty-subsidy");
        std::fs::create_dir_all(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[]);
        write_receipts_fixture(&dir, &[]);
        write_empty_uploaded_fixtures(&dir);

        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.write_string(0, 0, TITLE).unwrap();
        for (col, header) in SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(1, col as u16, *header).unwrap();
        }
        sheet
            .write_string(2, (COL_DOC_NO - 1) as u16, "Z1")
            .unwrap();
        // 合计（补贴额）留空。
        sheet.write_string(3, 0, "合计").unwrap();
        workbook.save(dir.join(FILE_NAME)).unwrap();

        let error = CouponsJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Data { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }
    #[test]
    fn uploaded_index_matches_with_and_without_cached_tables() {
        let dir = unique_temp_path("coupons-uploaded-cache");
        std::fs::create_dir(&dir).unwrap();
        write_empty_uploaded_fixtures(&dir);
        for (merchant, tail) in [
            (MERCHANT_APPLIANCE, &uploaded::APPLIANCE_TAIL[..]),
            (MERCHANT_DIGITAL, &uploaded::DIGITAL_TAIL[..]),
        ] {
            write_uploaded_fixture(
                &dir,
                merchant,
                tail,
                &[
                    ("u1", "ref", "审核通过", "inv"),
                    ("u2", "ref", "审核失败", "inv"),
                    ("u3", "", "待审核", ""),
                    ("u4", "ignored", "", "ignored"),
                ],
            );
        }
        let mut ctx = super::super::PipelineContext::new();
        let expected =
            uploaded::status_indices_in_context(&dir, &uploaded::UPLOADED_APPLIANCE, &mut ctx)
                .unwrap();
        // 同一参考号的不同状态是歧义，不取最后一条；“审核通过”已归一化。
        let mut ambiguous = 0;
        assert_eq!(expected.matched(Some("ref"), None, &mut ambiguous), None);
        assert_eq!(expected.matched(None, Some("inv"), &mut ambiguous), None);
        assert_eq!(ambiguous, 2);
        // 空状态不入索引，不构成命中或歧义。
        assert_eq!(
            expected.matched(Some("ignored"), Some("ignored"), &mut ambiguous),
            None
        );
        assert_eq!(ambiguous, 2);
        let mut shared_ctx = super::super::PipelineContext::new();
        // First run takes the uncached path and populates both tables.
        assert_eq!(
            uploaded::status_indices_in_context(
                &dir,
                &uploaded::UPLOADED_APPLIANCE,
                &mut shared_ctx
            )
            .unwrap(),
            expected
        );
        // Removing raw fixtures proves the second run borrows cached tables.
        for merchant in [MERCHANT_APPLIANCE, MERCHANT_DIGITAL] {
            std::fs::remove_file(dir.join(format!("MER_{merchant}_20260914101809_yjhx.xlsx")))
                .unwrap();
        }
        assert_eq!(
            uploaded::status_indices_in_context(
                &dir,
                &uploaded::UPLOADED_APPLIANCE,
                &mut shared_ctx
            )
            .unwrap(),
            expected
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn derived_indexes_share_rcs_and_expire_after_batch() {
        let dir = unique_temp_path("coupons-derived-cache");
        std::fs::create_dir(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[("销售日期2026-08-29 单据号ZFFX000003", "123")]);
        write_receipts_fixture(&dir, &[("2026-08-29", "收款ZFFX000003", "退货", "")]);
        {
            let mut ctx = super::super::PipelineContext::new();
            unionpay::UnionPayJob
                .run_in_context(&dir, &mut ctx)
                .unwrap();
            invoice::InvoiceJob.run_in_context(&dir, &mut ctx).unwrap();
            receipts::ReceiptsJob
                .run_in_context(&dir, &mut ctx)
                .unwrap();
            let authority = ctx.authority(&dir).unwrap();
            let invoices = ctx.invoice_index(&dir).unwrap();
            let receipts = ctx.receipts_index(&dir).unwrap();
            assert!(Rc::ptr_eq(&authority, &ctx.authority(&dir).unwrap()));
            assert!(Rc::ptr_eq(&invoices, &ctx.invoice_index(&dir).unwrap()));
            assert!(Rc::ptr_eq(&receipts, &ctx.receipts_index(&dir).unwrap()));
            write_unionpay_fixture(&dir, "99999999999N");
            write_invoice_fixture(&dir, &[]);
            write_receipts_fixture(&dir, &[]);
            assert!(Rc::ptr_eq(&authority, &ctx.authority(&dir).unwrap()));
            assert!(Rc::ptr_eq(&invoices, &ctx.invoice_index(&dir).unwrap()));
            assert!(Rc::ptr_eq(&receipts, &ctx.receipts_index(&dir).unwrap()));
        }
        let mut ctx = super::super::PipelineContext::new();
        assert!(ctx.authority(&dir).unwrap().contains("99999999999N"));
        assert!(ctx.invoice_index(&dir).unwrap().is_empty());
        assert!(ctx.receipts_index(&dir).unwrap().is_empty());
        // 失败读取不能留下部分成功索引。
        std::fs::write(dir.join("发票_20261001.xlsx"), b"corrupt workbook").unwrap();
        let mut fresh_ctx = super::super::PipelineContext::new();
        assert!(fresh_ctx.invoice_index(&dir).is_err());
        assert!(fresh_ctx.invoice_index(&dir).is_err());
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn match_statistics_follow_real_outputs_and_priority() {
        let dir = unique_temp_path("coupons-statistics");
        std::fs::create_dir(&dir).unwrap();
        write_unionpay_fixture(&dir, "16867252734N");
        write_invoice_fixture(&dir, &[("销售日期2026-08-29 单据号ZFFX000003", "123")]);
        write_receipts_fixture(&dir, &[("2026-08-29", "收款ZFFX000001", "退货", "")]);
        write_empty_uploaded_fixtures(&dir);
        write_uploaded_fixture(
            &dir,
            MERCHANT_APPLIANCE,
            &uploaded::APPLIANCE_TAIL,
            &[
                ("u1", "16867252734N", "参考号状态", ""),
                ("u2", "", "发票号状态", "123"),
            ],
        );
        write_coupons_workbook(
            &dir,
            &[
                (
                    "收款ZFFX000001",
                    "2026-08-29",
                    "A",
                    "A",
                    "A",
                    "16867252734N",
                    "1.00",
                ),
                (
                    "收款ZFFX000002",
                    "2026-08-29",
                    "B",
                    "B",
                    "B",
                    "16867252734N",
                    "1.00",
                ),
                ("收款ZFFX000003", "2026-08-29", "C", "C", "C", "", "1.00"),
                ("收款ZFFX000004", "2026-08-29", "D", "D", "D", "", "1.00"),
            ],
        );
        let mut ctx = super::super::PipelineContext::new();
        assert!(ctx.stats().is_none());
        let table = CouponsJob.run_in_context(&dir, &mut ctx).unwrap();
        assert_eq!(table.rows.len(), 4);
        assert_eq!(table.rows[3].fill, Some(Fill::Pink));
        assert_eq!(table.rows[0].values[10], Value::Text("参考号状态".into()));
        assert_eq!(table.rows[1].values[10], Value::Text("发票号状态".into()));
        assert_eq!(table.rows[2].values[10], Value::Text("未上传".into()));
        let stats = ctx.stats().unwrap();
        assert_eq!(stats.hits(), [1, 1, 1, 1]);
        assert_eq!(stats.ambiguous(), [0; 4]);
        std::fs::remove_dir_all(dir).unwrap();
    }
    #[test]
    fn ambiguity_statistics_count_each_stage_without_changing_fallbacks() {
        let authority = authority_of(&["11111111111N", "22222222222N"]);
        let date = Value::Date(chrono::NaiveDate::from_ymd_opt(2026, 8, 29).unwrap());
        let key = build_match_doc_no(&date, "ZFFX000001");
        let mut invoices = MultiValueIndex::new();
        invoices.insert(&key, "invoice-a");
        invoices.insert(&key, "invoice-b");
        let mut receipts = MultiValueIndex::new();
        receipts.insert(&key, "remark-a");
        receipts.insert(&key, "remark-b");
        let mut uploaded = MultiValueIndex::new();
        uploaded.insert("11111111111N", "status-a");
        let empty_index = MultiValueIndex::new();
        let mut stats = MatchStats::default();
        for summary in ["11111111111N 22222222222N", "11111111111N"] {
            let row = to_row(
                CouponRecord {
                    doc_no: "ZFFX000001".into(),
                    doc_date: date.clone(),
                    product_name: String::new(),
                    brand: String::new(),
                    finance_category: String::new(),
                    subsidy: Decimal::ONE,
                    summary: summary.into(),
                },
                &authority,
                &invoices,
                &receipts,
                &uploaded,
                &empty_index,
                &mut stats,
            );
            assert_eq!(
                row.values[10],
                Value::Text(
                    if summary.contains(' ') {
                        "未上传"
                    } else {
                        "status-a"
                    }
                    .into()
                )
            );
            assert_eq!(row.fill, None);
        }
        assert_eq!(stats.hits(), [0, 1, 0, 1]);
        assert_eq!(stats.ambiguous(), [1, 2, 2, 0]);
    }

    #[test]
    fn sales_coupon_reconciler_routes_categories_and_executes_cascade() {
        let authority = authority_of(&["11111111111N", "22222222222N"]);
        let date = Value::Date(chrono::NaiveDate::from_ymd_opt(2026, 8, 29).unwrap());
        let doc_app = build_match_doc_no(&date, "DOC_APP");
        let doc_dig = build_match_doc_no(&date, "DOC_DIG");
        let doc_receipt = build_match_doc_no(&date, "DOC_RECEIPT");

        let mut invoices = MultiValueIndex::new();
        invoices.insert(&doc_app, "INV_APP");
        invoices.insert(&doc_dig, "INV_DIG");

        let mut receipts = MultiValueIndex::new();
        receipts.insert(&doc_receipt, "退货");

        let mut app_ref = MultiValueIndex::new();
        app_ref.insert("11111111111N", "家电参考号已审核");
        let mut app_inv = MultiValueIndex::new();
        app_inv.insert("INV_APP", "家电发票已回款");

        let mut dig_ref = MultiValueIndex::new();
        dig_ref.insert("22222222222N", "数码参考号待审核");
        let mut dig_inv = MultiValueIndex::new();
        dig_inv.insert("INV_DIG", "数码发票审核失败");

        let appliance_indices = UploadStatusIndex::new(app_ref, app_inv);
        let digital_indices = UploadStatusIndex::new(dig_ref, dig_inv);

        let empty_fixes = MultiValueIndex::new();
        let mut reconciler = SalesCouponReconciler::new(
            &empty_fixes,
            &authority,
            &invoices,
            &receipts,
            &appliance_indices,
            &digital_indices,
        );

        let records = vec![
            // 1. Stage 1: Receipts hit -> Pink, sinks to bottom
            CouponRecord {
                doc_no: "DOC_RECEIPT".into(),
                doc_date: date.clone(),
                product_name: "微波炉".into(),
                brand: "美的".into(),
                finance_category: "国产彩电".into(), // Normalized to 彩电 (appliance)
                subsidy: Decimal::new(100, 0),
                summary: "".into(),
            },
            // 2. Stage 2: Appliance reference match -> "家电参考号已审核"
            CouponRecord {
                doc_no: "OTHER_DOC1".into(),
                doc_date: date.clone(),
                product_name: "空调".into(),
                brand: "华凌".into(),            // Normalized to 美的
                finance_category: "空调".into(), // appliance
                subsidy: Decimal::new(200, 0),
                summary: "11111111111N".into(),
            },
            // 3. Stage 2: Digital reference match -> "数码参考号待审核"
            CouponRecord {
                doc_no: "OTHER_DOC2".into(),
                doc_date: date.clone(),
                product_name: "手机".into(),
                brand: "华为".into(),
                finance_category: "新业务类".into(), // Normalized to 数码 (digital)
                subsidy: Decimal::new(300, 0),
                summary: "22222222222N".into(),
            },
            // 4. Stage 3: Digital invoice match -> "数码发票审核失败"
            CouponRecord {
                doc_no: "DOC_DIG".into(),
                doc_date: date.clone(),
                product_name: "平板".into(),
                brand: "荣耀".into(),
                finance_category: "数码".into(), // digital
                subsidy: Decimal::new(400, 0),
                summary: "".into(),
            },
            // 5. Stage 4: Unmatched -> "未上传"
            CouponRecord {
                doc_no: "UNMATCHED".into(),
                doc_date: date.clone(),
                product_name: "电扇".into(),
                brand: "格力".into(),
                finance_category: "生活电器".into(),
                subsidy: Decimal::new(50, 0),
                summary: "".into(),
            },
        ];

        let table = reconciler.reconcile_table(records);
        assert_eq!(table.rows.len(), 5);

        // Receipts hit (Row 1) must sink to bottom with Pink fill
        assert_eq!(table.rows[4].fill, Some(Fill::Pink));
        assert_eq!(table.rows[4].values[10], Value::Text("退货".into()));
        assert_eq!(table.rows[4].values[4], Value::Text("彩电".into())); // category normalized

        // Non-pink rows keep original relative order
        assert_eq!(table.rows[0].fill, None);
        assert_eq!(table.rows[0].values[3], Value::Text("美的".into())); // brand normalized
        assert_eq!(
            table.rows[0].values[10],
            Value::Text("家电参考号已审核".into())
        );

        assert_eq!(table.rows[1].fill, None);
        assert_eq!(table.rows[1].values[4], Value::Text("数码".into()));
        assert_eq!(
            table.rows[1].values[10],
            Value::Text("数码参考号待审核".into())
        );

        assert_eq!(table.rows[2].fill, None);
        assert_eq!(
            table.rows[2].values[10],
            Value::Text("数码发票审核失败".into())
        );

        assert_eq!(table.rows[3].fill, None);
        assert_eq!(table.rows[3].values[10], Value::Text("未上传".into()));

        // Check stats
        let stats = reconciler.stats();
        assert_eq!(stats.hits(), [1, 2, 1, 1]); // Stage1: 1, Stage2: 2, Stage3: 1, Stage4: 1
        assert_eq!(stats.ambiguous(), [0, 0, 0, 0]);
    }

    /// §10.6：参考号修正表为最高优先级，绕过银联权威集并覆盖空/错误摘要，补全的参考号参与已上传状态匹配。
    #[test]
    fn reference_fix_table_overrides_summary_bypasses_authority_and_feeds_upload_match() {
        let dir = unique_temp_path("coupons-ref-fixes");
        std::fs::create_dir_all(&dir).unwrap();
        // UTF-8 BOM + CRLF + 空行/空值行 + 重复同值行 + 冲突键
        std::fs::write(
            dir.join("参考号修正.csv"),
            "\u{feff}单据号,单据日期,参考号,匹配参考号\r\n\
             收款ZFEG000008,8月2日,19068987590N,260802ZFEG000008\r\n\
             收款ZFEG000042,3月19日,16658845684N,260319ZFEG000042\r\n\
             收款ZFEG000042,3月19日,16658845684N,260319ZFEG000042\r\n\
             收款ZFEG000099,3月19日,,260319ZFEG000099\r\n\
             收款ZFEG000098,3月19日,11111111111N,260319ZFEG000098\r\n\
             收款ZFEG000098,3月19日,22222222222N,260319ZFEG000098\r\n\r\n",
        )
        .unwrap();

        let fixes = load_reference_fixes(&dir).unwrap();
        let authority = authority_of(&["33333333333N"]);
        let empty = MultiValueIndex::new();
        let mut app_ref = MultiValueIndex::new();
        app_ref.insert("19068987590N", "已回款");
        app_ref.insert("16658845684N", "待审核");
        let appliance = UploadStatusIndex::new(app_ref, MultiValueIndex::new());
        let digital = UploadStatusIndex::default();

        let mut reconciler =
            SalesCouponReconciler::new(&fixes, &authority, &empty, &empty, &appliance, &digital);
        let d1 = Value::Date(chrono::NaiveDate::from_ymd_opt(2026, 8, 2).unwrap());
        let d2 = Value::Date(chrono::NaiveDate::from_ymd_opt(2026, 3, 19).unwrap());
        let record = |doc_no: &str, doc_date: Value, summary: &str| CouponRecord {
            doc_no: doc_no.into(),
            doc_date,
            product_name: "商品".into(),
            brand: "海尔".into(),
            finance_category: "厨卫".into(),
            subsidy: Decimal::new(100, 0),
            summary: summary.into(),
        };

        // 覆盖录错摘要且不在银联权威集 → 直接采用并命中已上传“已回款”
        let r1 = reconciler.reconcile_record(record("收款ZFEG000008", d1, "19038987590N"));
        assert_eq!(r1.values[7], Value::Text("19068987590N".into()));
        assert_eq!(r1.values[10], Value::Text("已回款".into()));

        // 覆盖空摘要（重复同值自动去重）→ 直接采用并命中已上传“待审核”
        let r2 = reconciler.reconcile_record(record("收款ZFEG000042", d2.clone(), ""));
        assert_eq!(r2.values[7], Value::Text("16658845684N".into()));
        assert_eq!(r2.values[10], Value::Text("待审核".into()));

        // 修正表该行参考号为空 → 跳过修正，回退摘要提取
        let r3 = reconciler.reconcile_record(record("收款ZFEG000099", d2.clone(), "33333333333N"));
        assert_eq!(r3.values[7], Value::Text("33333333333N".into()));

        // 修正表同键冲突 → 留空并计入参考号歧义，不回退摘要
        let r4 = reconciler.reconcile_record(record("收款ZFEG000098", d2, "33333333333N"));
        assert_eq!(r4.values[7], Value::Empty);
        assert_eq!(
            reconciler.stats().ambiguous_count(AmbiguityKind::Reference),
            1
        );

        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn reference_fix_table_skips_when_absent_or_empty_and_errors_on_missing_columns() {
        let dir = unique_temp_path("coupons-ref-fixes-edge");
        std::fs::create_dir_all(&dir).unwrap();

        // 文件不存在：跳过
        assert_eq!(load_reference_fixes(&dir).unwrap(), MultiValueIndex::new());

        // 空文件：跳过
        std::fs::write(dir.join("参考号修正.csv"), "\u{feff}   \r\n").unwrap();
        assert_eq!(load_reference_fixes(&dir).unwrap(), MultiValueIndex::new());

        // 仅表头：跳过
        std::fs::write(dir.join("参考号修正.csv"), "单据号,参考号,匹配参考号\n").unwrap();
        assert_eq!(load_reference_fixes(&dir).unwrap(), MultiValueIndex::new());

        // 缺必需列：结构异常
        std::fs::write(dir.join("参考号修正.csv"), "单据号,参考号\nA,123\n").unwrap();
        let err = load_reference_fixes(&dir).unwrap_err();
        assert!(matches!(err, ProcessError::Structure { .. }), "{err}");

        // 带引号、含逗号、"" 转义与逗号后带空格的引号字段都能正确解析。
        std::fs::write(
            dir.join("参考号修正.csv"),
            "单据号,参考号,匹配参考号\r\n\"A,1\", \"19068987590N\", \"260802\"\"Z1\"\r\n",
        )
        .unwrap();
        let fixes = load_reference_fixes(&dir).unwrap();
        assert_eq!(
            fixes.resolve(Some("260802\"Z1")),
            PriorityOutcome::Unique("19068987590N".into())
        );

        // 未闭合双引号与闭合引号后非法字符必须报结构异常，不得静默丢行。
        std::fs::write(
            dir.join("参考号修正.csv"),
            "单据号,参考号,匹配参考号\n\"A,19068987590N,260802Z1\nB,19068987591N,260802Z2\n",
        )
        .unwrap();
        let err = load_reference_fixes(&dir).unwrap_err();
        assert!(matches!(err, ProcessError::Structure { .. }), "{err}");

        std::fs::write(
            dir.join("参考号修正.csv"),
            "单据号,参考号,匹配参考号\n\"A\"x,19068987590N,260802Z1\n",
        )
        .unwrap();
        let err = load_reference_fixes(&dir).unwrap_err();
        assert!(matches!(err, ProcessError::Structure { .. }), "{err}");

        std::fs::remove_dir_all(dir).unwrap();
    }
}
