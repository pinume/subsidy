use std::collections::HashMap;
use std::path::{Path, PathBuf};

use chrono::NaiveDate;

use crate::io::paths::{excel_stem, list_excel_files};
use crate::io::xlsx_reader::open_sheets;
use crate::model::{Column, ColumnType, Fill, ProcessError, Row, Table, Value};
use crate::utils::product::normalize_invoice_brand;
use crate::utils::{dates, doc_no};

use super::{
    Category, Job, MultiValueIndex, PipelineContext, amount_value, cell_amount, cell_text,
    data_error, parse_datetime_field, pick_unique_latest, required_columns, text_value,
};

#[cfg(test)]
pub(crate) const SOURCE_HEADERS: [&str; 30] = [
    "订单号",
    "创建时间",
    "开票时间",
    "开票类型",
    "发票种类",
    "发票性质",
    "发票代码",
    "发票号码",
    "数电发票号码",
    "购方名称",
    "购方税号",
    "购方手机号",
    "购方邮箱",
    "购方开户行及账号",
    "购方地址、电话",
    "主要商品名称",
    "合计含税金额",
    "税率",
    "合计不含税金额",
    "合计税额",
    "备注信息",
    "部门门店",
    "开票方式",
    "开票员",
    "收款人",
    "复核人",
    "PDF地址",
    "开票状态",
    "操作人",
    "打印状态",
];

const OUTPUT_HEADERS: [&str; 10] = [
    "开票时间",
    "开票类型",
    "数电发票号码",
    "购方名称",
    "主要商品名称",
    "备注信息",
    "开票状态",
    "匹配单据号",
    "大类",
    "品牌",
];

pub(crate) struct InvoiceRecord {
    issue_time: Value,
    invoice_type: String,
    invoice_no: String,
    buyer_name: String,
    total_amount: Value,
    product_name: String,
    finance_category: String,
    brand: String,
    remark: String,
    invoice_status: String,
    match_doc_no: Value,
}

/// 文件名须完整符合`发票_yyyymmdd`及支持的扩展名；返回 8 位数字部分。
fn invoice_date_digits(name: &str) -> Option<&str> {
    let digits = excel_stem(name)?.strip_prefix("发票_")?;
    (digits.len() == 8 && digits.bytes().all(|b| b.is_ascii_digit())).then_some(digits)
}

/// 在`输入目录`中选择文件名日期最新的一个发票工作簿；不合并较早日期的文件。
fn select_latest_file(input_dir: &Path) -> Result<PathBuf, ProcessError> {
    let mut dated: Vec<(PathBuf, NaiveDate)> = Vec::new();

    for path in list_excel_files(input_dir)? {
        let Some(name) = path.file_name().and_then(|n| n.to_str()) else {
            continue;
        };
        let Some(digits) = invoice_date_digits(name) else {
            continue;
        };
        match dates::parse_yyyymmdd(digits) {
            Some(date) => dated.push((path, date)),
            None => {
                return Err(ProcessError::Structure {
                    file: name.to_string(),
                    sheet: String::new(),
                    detail: format!("文件名日期无效：{digits}"),
                });
            }
        }
    }

    if dated.is_empty() {
        return Err(ProcessError::NoInput {
            pattern: "发票_yyyymmdd.xlsx 或 发票_yyyymmdd.xls".to_string(),
        });
    }

    pick_unique_latest(dated, "最新日期无法唯一确定：多个文件对应同一最新日期")
}

/// 以最后一个半角星号为分隔符，仅保留星号后的商品名称；不含星号时保持不变。
pub(crate) fn clean_product_name(raw: &str) -> String {
    raw.rsplit_once('*')
        .map_or(raw, |(_, name)| name)
        .to_string()
}

/// Extract the brand and category from invoice names; keep the full cleaned name intact.
/// Unknown categories and names without a confirmed brand remain blank.
fn split_product_name(name: &str) -> (String, String) {
    let Some((brand, remainder)) = name.split_once('-') else {
        let category = unseparated_finance_category(name).unwrap_or_default();
        return (category.to_string(), brand_from_unseparated_name(name));
    };
    let (category_token, _) = remainder.split_once('-').unwrap_or((remainder, ""));
    let category = invoice_finance_category(category_token).unwrap_or_default();
    (category.to_string(), normalize_invoice_brand(brand))
}

fn unseparated_finance_category(name: &str) -> Option<&'static str> {
    match name {
        "OPPO手机"
        | "vivo手机"
        | "IQOO手机"
        | "华为手机"
        | "一加手机"
        | "小天才手表"
        | "荣耀手机"
        | "小天才电话手表"
        | "学而思学习机"
        | "作业帮学习机"
        | "华为手表"
        | "小米手机"
        | "手机"
        | "华为平板"
        | "OPPO平板电脑"
        | "平板"
        | "苹果平板电脑"
        | "苹果手机"
        | "荣耀平板电脑"
        | "手表"
        | "一加平板"
        | "红米手机"
        | "OPPO手表"
        | "华为手环"
        | "VIVO手表"
        | "OPPO电话手表"
        | "苹果手表"
        | "小天才学习机"
        | "OPPO智能手表"
        | "家用平板电脑"
        | "小天才"
        | "华为数码"
        | "OPPO手机手机"
        | "VIVO手机"
        | "OPPO 平板"
        | "华为 平板"
        | "荣耀电话手表"
        | "oppo手表"
        | "vivo平板"
        | "IQ手机"
        | "华为智能穿戴"
        | "vivo Y60i 6GB+128GB"
        | "iQ手机"
        | "ViVO手机"
        | "HUAWEI平板电脑"
        | "荣耀手环"
        | "苹果平板"
        | "长城电源"
        | "IQOO手机手机"
        | "VIXO手机"
        | "iqoo手机"
        | "手机vivo"
        | "步步高学习机"
        | "荣耀"
        | "IQ00国产手机"
        | "OPPO数码"
        | "Reno手机"
        | "学习机"
        | "OPPO watch5 绿"
        | "OPPO手机，OPPO Reno15，16+256"
        | "OPPO  pad air5柔光版 12+256" => Some("数码"),
        "海尔空调" | "美的空调" | "卡萨帝空调" | "TCL空调" | "晶弘空调" | "奥克斯空调"
        | "格力空调" | "海尔你空调" | "空调" | "统帅空调" | "美的中央空调" | "COLMO空调"
        | "空调美的" => Some("空调"),
        "海尔冰箱" | "美菱冰箱" | "卡萨帝冰箱" | "美的冰箱" | "海尔冷柜" | "西门子电冰箱"
        | "西门子冰箱" | "美菱电冰箱" | "美的冰柜" => Some("冰箱"),
        "海尔洗衣机" | "卡萨帝洗衣机" | "小天鹅洗衣机" | "美菱洗衣机" | "西门子洗衣机"
        | "西门子干衣机" => Some("洗衣机"),
        "海尔热水器"
        | "海尔电热水器"
        | "卡萨帝电热水器"
        | "海尔燃气热水器"
        | "COLMO电热水器"
        | "烟机灶具套餐"
        | "卡萨帝燃气热水器"
        | "欧意欧式烟机"
        | "方太灶具"
        | "COLMO燃气热水器"
        | "卡萨帝热水器"
        | "老板烟机"
        | "老板灶具" => Some("厨卫"),
        "创维电视" | "海信电视" | "TCL电视" | "海尔电视" => Some("彩电"),
        "美的油汀" | "沁园净水类" | "美的小电风扇" | "沁园净水机" => {
            Some("小电")
        }
        _ => None,
    }
}

fn brand_from_unseparated_name(name: &str) -> String {
    match name {
        "VIXO手机" | "手机vivo" => return "vivo".to_string(),
        "IQ手机" | "iQ手机" | "IQ00国产手机" => return "iqoo".to_string(),
        "Reno手机" => return "OPPO".to_string(),
        "空调美的" => return "美的".to_string(),
        _ => {}
    }
    let lower_name = name.to_ascii_lowercase();
    [
        "OPPO",
        "vivo",
        "iqoo",
        "HUAWEI",
        "华为",
        "荣耀",
        "一加",
        "小米",
        "红米",
        "苹果",
        "小天才",
        "学而思",
        "作业帮",
        "海尔",
        "卡萨帝",
        "美的",
        "美菱",
        "小天鹅",
        "创维",
        "TCL",
        "海信",
        "晶弘",
        "奥克斯",
        "格力",
        "西门子",
        "欧意",
        "沁园",
        "方太",
        "长城",
        "COLMO",
        "统帅",
        "步步高",
        "老板",
    ]
    .into_iter()
    .find(|brand| lower_name.starts_with(&brand.to_ascii_lowercase()))
    .map(normalize_invoice_brand)
    .unwrap_or_default()
}

fn invoice_finance_category(token: &str) -> Option<&'static str> {
    Some(match token {
        "国产手机" | "合资手机" | "学习机" | "电话手表" | "手表" | "平板电脑"
        | "watch5 仙踪绿42" | "watch5 月光白" => "数码",
        "空调"
        | "家用挂机直流无氟变频1.5P35"
        | "家用柜机直流无氟变频3P72"
        | "风管机"
        | "中央空调多联机"
        | "家用挂机直流无氟变频2P50"
        | "家用柜机直流无氟变频4P"
        | "家用多联机外机"
        | "家用挂机直流无氟变频1P26"
        | "家用挂机直流无氟变频3P"
        | "家用柜机直流无氟变频5P" => "空调",
        "洗衣机" | "洗鞋一体机" | "洗鞋机" => "洗衣机",
        "干衣机" => "洗衣机",
        "冰箱" | "冷柜" | "冰吧" | "冰柜" => "冰箱",
        "电热水器"
        | "燃气热水器"
        | "欧式烟机"
        | "嵌入式灶"
        | "热水器其他"
        | "欧式烟机CXW"
        | "水系统"
        | "电器"
        | "进吸式烟机"
        | "洗碗机cw"
        | "洗碗机（厨卫）"
        | "岛式烟机"
        | "即热式热水器"
        | "CWS"
        | "嵌入式消毒柜"
        | "嵌入式蒸箱\\烤箱\\微波炉" => "厨卫",
        "彩电"
        | "国产普通LED65寸"
        | "国产普通LED75寸"
        | "国产普通LED85寸"
        | "国产普通"
        | "国产普通LED100寸"
        | "国产普通LED98寸"
        | "激光投影"
        | "彩电艺术显示"
        | "国产普通LED86寸"
        | "国产激光4K88寸"
        | "国产激光4K80寸"
        | "国产激光LED100寸"
        | "国产激光LED86寸"
        | "国产艺术电视LED65寸"
        | "国产艺术电视LED75寸"
        | "壁纸电视"
        | "壁纸电视LED75寸"
        | "壁纸电视LED100寸"
        | "国产壁纸电视LED85寸"
        | "艺术显示彩电" => "彩电",
        "投影仪" => "彩电",
        "净水类"
        | "净水类（小电）"
        | "净水机"
        | "洁净类"
        | "其他生活小电"
        | "电解水机"
        | "锅具"
        | "炉具"
        | "加工机"
        | "智能锁" => "小电",
        "多联空调" | "多联内机" | "厨房空调器" | "厨房空调" | "多联机配件（控制器）" => {
            "空调"
        }
        "国产艺术电视LED85寸" => "彩电",
        _ => return None,
    })
}

impl InvoiceRecord {
    pub(crate) fn invoice_no(&self) -> &str {
        &self.invoice_no
    }

    pub(crate) fn total_amount(&self) -> &Value {
        &self.total_amount
    }

    pub(crate) fn buyer_name(&self) -> &str {
        &self.buyer_name
    }

    pub(crate) fn status(&self) -> &str {
        &self.invoice_status
    }
}

fn is_abnormal(record: &InvoiceRecord) -> bool {
    record.invoice_type == "红票"
        || record.invoice_status == "已红冲"
        || record.invoice_status == "开票失败"
}

pub struct InvoiceJob;

impl Job for InvoiceJob {
    fn category(&self) -> Category {
        Category::Invoice
    }

    fn title(&self) -> &'static str {
        "发票明细"
    }

    fn output_stem(&self) -> &'static str {
        "发票明细"
    }

    fn run_in_context(
        &self,
        input_dir: &Path,
        ctx: &mut PipelineContext,
    ) -> Result<Table, ProcessError> {
        let records = load_records(input_dir)?;
        ctx.store_invoices(&records);
        Ok(classify_and_build_table(records))
    }
}

/// 第10.10节蓝票取号规则，清洗（销售用券`数电发票号码`）与财务统筹表（发票号回退）共用：
/// 只在蓝票中取号；同一`匹配单据号`有开票完成的蓝票时只保留这些号码（红冲后重开取新票），
/// 否则保留全部蓝票号码。开票类型与状态去除首尾空白后比较。多个候选由调用方判为歧义。
#[derive(Debug, Default)]
pub(crate) struct BlueInvoiceCandidates(HashMap<String, (Vec<String>, Vec<String>)>);

impl BlueInvoiceCandidates {
    pub(crate) fn add(
        &mut self,
        document: &str,
        invoice_type: &str,
        status: &str,
        invoice_no: &str,
    ) {
        if document.is_empty() || invoice_no.is_empty() || invoice_type.trim() != "蓝票" {
            return;
        }
        let (all, completed) = self.0.entry(document.to_string()).or_default();
        push_distinct(all, invoice_no);
        if status.trim() == "开票完成" {
            push_distinct(completed, invoice_no);
        }
    }

    fn preferred((all, completed): &(Vec<String>, Vec<String>)) -> &[String] {
        if completed.is_empty() { all } else { completed }
    }

    /// 该`匹配单据号`唯一的候选号码；无候选或多个候选（歧义）时为`None`，不任选。
    pub(crate) fn unique(&self, document: &str) -> Option<&str> {
        match self.0.get(document).map(Self::preferred) {
            Some([only]) => Some(only.as_str()),
            _ => None,
        }
    }

    /// `匹配单据号 → 候选号码`索引，歧义由`MultiValueIndex`判定并计数。
    pub(crate) fn into_index(self) -> MultiValueIndex {
        let mut index = MultiValueIndex::new();
        for (document, candidates) in &self.0 {
            for invoice_no in Self::preferred(candidates) {
                index.insert(document.clone(), invoice_no.clone());
            }
        }
        index
    }
}

fn push_distinct(values: &mut Vec<String>, value: &str) {
    if !values.iter().any(|v| v == value) {
        values.push(value.to_string());
    }
}

/// `匹配单据号 → 数电发票号码`候选索引，按`BlueInvoiceCandidates`取号。
pub(crate) fn document_index(records: &[InvoiceRecord]) -> MultiValueIndex {
    let mut blue = BlueInvoiceCandidates::default();
    for record in records {
        if let Value::Text(match_doc_no) = &record.match_doc_no {
            blue.add(
                match_doc_no,
                &record.invoice_type,
                &record.invoice_status,
                &record.invoice_no,
            );
        }
    }
    blue.into_index()
}

/// 读取当前最新发票工作簿的全部有效明细（含正常、重复与异常记录），供本任务
/// 及第 10 节`数电发票号码`匹配复用；不做分类、排序或填色。
pub(crate) fn load_records(input_dir: &Path) -> Result<Vec<InvoiceRecord>, ProcessError> {
    let path = select_latest_file(input_dir)?;
    let file_name = path.file_name().unwrap().to_string_lossy().into_owned();

    let sheets = open_sheets(&path)?;
    if sheets.len() != 1 {
        return Err(ProcessError::Structure {
            file: file_name,
            sheet: String::new(),
            detail: format!("工作表数量异常：应为 1 个，实际为 {} 个", sheets.len()),
        });
    }
    let sheet = &sheets[0];
    let sheet_name = sheet.name().to_string();

    let [
        issue_time_col,
        type_col,
        number_col,
        buyer_col,
        product_col,
        total_col,
        remark_col,
        status_col,
    ] = required_columns(
        &sheet.row_texts(6),
        [
            "开票时间",
            "开票类型",
            "数电发票号码",
            "购方名称",
            "主要商品名称",
            "合计含税金额",
            "备注信息",
            "开票状态",
        ],
    )
    .map_err(|detail| ProcessError::Structure {
        file: file_name.clone(),
        sheet: sheet_name.clone(),
        detail: format!("第6行表头：{detail}"),
    })?;

    let last_row = sheet.last_value_row().unwrap_or(0);

    let mut records = Vec::new();
    for row in 7..=last_row {
        let issue_time = parse_datetime_field(
            &sheet.cell(row, issue_time_col),
            "开票时间",
            &file_name,
            &sheet_name,
            row,
        )?;

        let text_at = |col: u32, field: &'static str| -> Result<String, ProcessError> {
            let cell = sheet.cell(row, col);
            cell_text(&cell).map_err(|detail| {
                data_error(
                    &file_name,
                    &sheet_name,
                    row,
                    field,
                    cell.to_string(),
                    detail,
                )
            })
        };

        let invoice_type = text_at(type_col, "开票类型")?;
        let invoice_no = text_at(number_col, "数电发票号码")?;
        let buyer_name = text_at(buyer_col, "购方名称")?;
        let total_cell = sheet.cell(row, total_col);
        // 仅供台账补空；清洗不读取，无法解析时保留原文，不使清洗失败。
        let total_amount = cell_amount(&total_cell)
            .map(amount_value)
            .unwrap_or_else(|_| Value::Text(total_cell.to_string()));
        let raw_product_name = text_at(product_col, "主要商品名称")?;
        let product_name = clean_product_name(&raw_product_name);
        let (finance_category, brand) = split_product_name(&product_name);
        let remark = text_at(remark_col, "备注信息")?;
        let invoice_status = text_at(status_col, "开票状态")?;

        records.push(InvoiceRecord {
            issue_time,
            invoice_type,
            invoice_no,
            buyer_name,
            total_amount,
            product_name,
            finance_category,
            brand,
            match_doc_no: doc_no::MatchDocNo::from_remark(&remark)
                .map_or(Value::Empty, |m| Value::Text(m.into_string())),
            remark,
            invoice_status,
        });
    }

    Ok(records)
}

fn classify_and_build_table(records: Vec<InvoiceRecord>) -> Table {
    let mut abnormal = Vec::new();
    let mut candidates = Vec::new();
    for record in records {
        if is_abnormal(&record) {
            abnormal.push(record);
        } else {
            candidates.push(record);
        }
    }

    let mut counts: HashMap<String, usize> = HashMap::new();
    for record in &candidates {
        if let Value::Text(no) = &record.match_doc_no {
            *counts.entry(no.clone()).or_insert(0) += 1;
        }
    }

    let mut normal = Vec::new();
    let mut duplicate = Vec::new();
    for record in candidates {
        let is_duplicate = matches!(&record.match_doc_no, Value::Text(no) if counts.get(no).copied().unwrap_or(0) > 1);
        if is_duplicate {
            duplicate.push(record);
        } else {
            normal.push(record);
        }
    }

    let rows = normal
        .into_iter()
        .map(|record| to_row(record, None))
        .chain(
            duplicate
                .into_iter()
                .map(|record| to_row(record, Some(Fill::Yellow))),
        )
        .chain(
            abnormal
                .into_iter()
                .map(|record| to_row(record, Some(Fill::Pink))),
        )
        .collect();

    Table {
        columns: output_columns(),
        rows,
    }
}

fn output_columns() -> Vec<Column> {
    const TYPES: [ColumnType; 10] = [
        ColumnType::DateTime,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
        ColumnType::Text,
    ];
    OUTPUT_HEADERS
        .into_iter()
        .zip(TYPES)
        .map(|(name, ty)| Column { name, ty })
        .collect()
}

fn to_row(record: InvoiceRecord, fill: Option<Fill>) -> Row {
    let values = vec![
        record.issue_time,
        text_value(record.invoice_type),
        text_value(record.invoice_no),
        text_value(record.buyer_name),
        text_value(record.product_name),
        text_value(record.remark),
        text_value(record.invoice_status),
        record.match_doc_no,
        text_value(record.finance_category),
        text_value(record.brand),
    ];
    Row { values, fill }
}

#[cfg(test)]
mod tests {
    use rust_xlsxwriter::Workbook;

    use super::*;
    use crate::jobs::PriorityOutcome;
    use crate::test_support::unique_temp_path;

    #[test]
    fn cleans_product_name_at_last_asterisk() {
        assert_eq!(
            clean_product_name("*家用清洁电器具*小天鹅-洗衣机-TG12TP3"),
            "小天鹅-洗衣机-TG12TP3"
        );
        assert_eq!(clean_product_name("无星号商品"), "无星号商品");
    }

    fn write_invoice_workbook(path: &Path, sheet_name: &str, rows: &[[&str; 30]]) {
        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name(sheet_name).unwrap();
        for (col, header) in SOURCE_HEADERS.iter().enumerate() {
            sheet.write_string(5, col as u16, *header).unwrap();
        }
        for (index, row) in rows.iter().enumerate() {
            for (col, value) in row.iter().enumerate() {
                sheet
                    .write_string((6 + index) as u32, col as u16, *value)
                    .unwrap();
            }
        }
        workbook.save(path).unwrap();
    }

    fn sample_source_row<'a>(
        issue_time: &'a str,
        invoice_type: &'a str,
        invoice_status: &'a str,
        remark: &'a str,
        product_name: &'a str,
    ) -> [&'a str; 30] {
        [
            "ORDER001",
            "2026-09-14 09:00:00",
            issue_time,
            invoice_type,
            "数电发票",
            "正常发票",
            "",
            "",
            "24312000000000000001",
            "张三",
            "",
            "",
            "",
            "",
            "",
            product_name,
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
            invoice_status,
            "操作人甲",
            "已打印",
        ]
    }

    /// 第10.10节：同一匹配单据号只在蓝票中取号，开票完成的蓝票优先；不任选。
    #[test]
    fn document_index_prefers_unique_completed_blue_invoice() {
        let dir = unique_temp_path("invoice-document-index");
        std::fs::create_dir_all(&dir).unwrap();
        let row = |remark, invoice_type, status, invoice_no| {
            let mut values =
                sample_source_row("2026-09-14 10:00:00", invoice_type, status, remark, "商品");
            values[8] = invoice_no;
            values
        };
        write_invoice_workbook(
            &dir.join("发票_20260914.xlsx"),
            "发票_20260914",
            &[
                // 红冲后重开：取开票完成的那张。
                row(
                    "销售日期2026-08-29 单据号ZFFX000001",
                    "蓝票",
                    "已红冲",
                    "RED1",
                ),
                row(
                    "销售日期2026-08-29 单据号ZFFX000001",
                    "蓝票",
                    "开票完成",
                    "OK1",
                ),
                // 没有开票完成时，唯一的蓝票可用。
                row(
                    "销售日期2026-08-29 单据号ZFFX000002",
                    "蓝票",
                    "开票失败",
                    "FAIL2",
                ),
                // 两张开票完成：歧义。
                row(
                    "销售日期2026-08-29 单据号ZFFX000003",
                    "蓝票",
                    "开票完成",
                    "OK3A",
                ),
                row(
                    "销售日期2026-08-29 单据号ZFFX000003",
                    "蓝票",
                    "开票完成",
                    "OK3B",
                ),
                // 无开票完成且多张蓝票：歧义，不退回任选。
                row(
                    "销售日期2026-08-29 单据号ZFFX000004",
                    "蓝票",
                    "已红冲",
                    "RED4A",
                ),
                row(
                    "销售日期2026-08-29 单据号ZFFX000004",
                    "蓝票",
                    "已红冲",
                    "RED4B",
                ),
                // 红票不参与取号。
                row(
                    "销售日期2026-08-29 单据号ZFFX000005",
                    "红票",
                    "开票完成",
                    "REDTICKET5",
                ),
                row(
                    "销售日期2026-08-29 单据号ZFFX000005",
                    "蓝票",
                    "已红冲",
                    "BLUE5",
                ),
            ],
        );
        let index = document_index(&load_records(&dir).unwrap());
        let resolve = |doc: &str| index.resolve(Some(&format!("260829{doc}")));
        assert_eq!(resolve("ZFFX000001"), PriorityOutcome::Unique("OK1".into()));
        assert_eq!(
            resolve("ZFFX000002"),
            PriorityOutcome::Unique("FAIL2".into())
        );
        assert_eq!(resolve("ZFFX000003"), PriorityOutcome::Ambiguous);
        assert_eq!(resolve("ZFFX000004"), PriorityOutcome::Ambiguous);
        assert_eq!(
            resolve("ZFFX000005"),
            PriorityOutcome::Unique("BLUE5".into())
        );
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn alternate_document_labels_survive_invoice_cleaning() {
        let dir = unique_temp_path("invoice-alternate-labels");
        std::fs::create_dir_all(&dir).unwrap();
        let cases = [
            (
                "购机日期：2026.2.27 单据号收款：ZHFH000125",
                "260227ZHFH000125",
            ),
            (
                "销售日期、2026-01-18单据号收款号、ZFP3000105",
                "260118ZFP3000105",
            ),
        ];
        for (remark, expected) in cases {
            write_invoice_workbook(
                &dir.join("发票_20260914.xlsx"),
                "发票_20260914",
                &[sample_source_row(
                    "2026-01-25 10:00:00",
                    "蓝票",
                    "开票完成",
                    remark,
                    "商品",
                )],
            );
            let table = InvoiceJob.run(&dir).unwrap();
            assert_eq!(
                table.rows[0].values[7],
                Value::Text(expected.into()),
                "{remark}"
            );
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn interleaved_padding_is_corrected_without_relaxing_invoice_guards() {
        let dir = unique_temp_path("invoice-interleaved-padding");
        std::fs::create_dir_all(&dir).unwrap();
        let cases = [
            (
                "销售日期:2026-01-03 单据号:收款ZHA40000013",
                Some("260103ZHA4000013"),
            ),
            (
                "销售日期:2026-05-31 单据号:收款ZH700000103",
                Some("260531ZH70000103"),
            ),
            (
                "销售日期:2026-05-31 单据号:收款ZH700000102",
                Some("260531ZH70000102"),
            ),
            (
                "销售日期:2026-05-31 单据号:收款ZH700000101",
                Some("260531ZH70000101"),
            ),
            ("销售日期:2026-05-31 单据号:收款ZH712345678", None),
            ("销售日期:2026-05-31 单据号:收款ZH7000023", None),
            ("单据号收款：ZH700000103", None),
            (
                "销售日期:2026-05-31 单据号收款：ZH700000103 单据号:ZH700000102",
                None,
            ),
        ];
        for (remark, expected) in cases {
            write_invoice_workbook(
                &dir.join("发票_20260914.xlsx"),
                "发票_20260914",
                &[sample_source_row(
                    "2026-01-25 10:00:00",
                    "蓝票",
                    "开票完成",
                    remark,
                    "商品",
                )],
            );
            let table = InvoiceJob.run(&dir).unwrap();
            assert_eq!(
                table.rows[0].values[7],
                expected.map_or(Value::Empty, |value| Value::Text(value.into())),
                "{remark}"
            );
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn interleaved_document_number_survives_invoice_cleaning() {
        let dir = unique_temp_path("invoice-interleaved-document");
        std::fs::create_dir_all(&dir).unwrap();
        write_invoice_workbook(
            &dir.join("发票_20260914.xlsx"),
            "发票_20260914",
            &[sample_source_row(
                "2026-01-25 10:00:00",
                "蓝票",
                "开票完成",
                "销售日期:2026-01-25 单据号:收款ZG2J000424",
                "VIVO-国产手机",
            )],
        );
        let table = InvoiceJob.run(&dir).unwrap();
        std::fs::remove_dir_all(dir).unwrap();
        assert_eq!(
            table.rows[0].values[7],
            Value::Text("260125ZG2J000424".into())
        );
    }

    #[test]
    fn interleaved_documents_keep_date_length_and_uniqueness_rules() {
        let dir = unique_temp_path("invoice-interleaved-guards");
        std::fs::create_dir_all(&dir).unwrap();
        let cases = [
            (
                "购机日期:2026-01-25 单据收款号:ZG2J000424",
                "valid",
                Some("260125ZG2J000424"),
            ),
            (
                "销售日期:2026-01-25 单据号:收款ZG2J000424 单据号:收款ZG2J000425",
                "ambiguous-document",
                None,
            ),
            (
                "销售日期:2026-01-25 购机日期:2026-01-26 单据号:收款ZG2J000424",
                "ambiguous-date",
                None,
            ),
            ("单据号:收款ZG2J000424", "missing-date", None),
            (
                "销售日期:2026-01-25 单据号:收款ZG2J00042",
                "short-document",
                None,
            ),
            (
                "销售日期:2026-01-25 单据号:收款ZG2J000424AB",
                "long-document",
                None,
            ),
            ("销售日期:2026-01-25 单据号:ABCDEFGHIJ", "no-digits", None),
            (
                "销售日期:2026-01-25 单据号:收款ZG2J000424 单据号:收款ZG2J000424",
                "same-document",
                Some("260125ZG2J000424"),
            ),
        ];
        let source: Vec<_> = cases
            .iter()
            .map(|(remark, name, _)| {
                sample_source_row("2026-01-25 10:00:00", "蓝票", "开票完成", remark, name)
            })
            .collect();
        write_invoice_workbook(&dir.join("发票_20260914.xlsx"), "发票_20260914", &source);
        let table = InvoiceJob.run(&dir).unwrap();
        std::fs::remove_dir_all(dir).unwrap();
        assert_eq!(table.rows.len(), cases.len());
        for (_, name, expected) in cases {
            let row = table
                .rows
                .iter()
                .find(|row| row.values[4] == Value::Text(name.into()))
                .unwrap();
            assert_eq!(
                row.values[7],
                expected.map_or(Value::Empty, |value| Value::Text(value.into())),
                "{name}"
            );
        }
    }

    #[test]
    fn blank_issue_time_stays_empty_instead_of_erroring() {
        let dir = unique_temp_path("invoice-blank-issue-time");
        std::fs::create_dir_all(&dir).unwrap();
        write_invoice_workbook(
            &dir.join("发票_20260914.xlsx"),
            "发票_20260914",
            &[sample_source_row("", "蓝票", "开票完成", "", "商品甲")],
        );

        let table = InvoiceJob.run(&dir).unwrap();
        assert_eq!(table.rows.len(), 1);
        assert_eq!(table.rows[0].values[0], Value::Empty);

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn product_fields_survive_cleaning_without_changing_full_names() {
        let dir = unique_temp_path("invoice-product-fields");
        std::fs::create_dir_all(&dir).unwrap();
        let cases = [
            ("OPPO手机", "数码", "OPPO"),
            ("vivo手机", "数码", "vivo"),
            ("卡萨帝冰箱", "冰箱", "海尔"),
            ("Reno手机", "数码", "OPPO"),
            ("VIXO手机", "数码", "vivo"),
            ("IQ手机", "数码", "iqoo"),
            ("iQ手机", "数码", "iqoo"),
            ("IQ00国产手机", "数码", "iqoo"),
            ("手机", "数码", ""),
            ("平板", "数码", ""),
            ("手表", "数码", ""),
            ("家用平板电脑", "数码", ""),
            ("小天才", "数码", "小天才"),
            ("空调", "空调", ""),
            ("烟机灶具套餐", "厨卫", ""),
            ("美的（微清）-炉具-微波炉C237", "小电", "美的"),
            ("COLMO厨热JX水系统-CWS-F08", "厨卫", "美的"),
            ("小天鹅-干衣机-TH12B5", "洗衣机", "美的"),
            (
                "美的厨热JX-嵌入式蒸箱\\烤箱\\微波炉-BG50T5W",
                "厨卫",
                "美的",
            ),
            ("海尔-未知类别-型号-A", "", "海尔"),
        ];
        let raw_names: Vec<_> = cases
            .iter()
            .map(|(name, _, _)| format!("*商品*{name}"))
            .collect();
        let rows: Vec<_> = raw_names
            .iter()
            .map(|name| sample_source_row("2026-09-14 10:00:00", "蓝票", "开票完成", "", name))
            .collect();
        write_invoice_workbook(&dir.join("发票_20260914.xlsx"), "发票_20260914", &rows);
        let table = InvoiceJob.run(&dir).unwrap();
        assert_eq!(table.columns.len(), 10);
        assert_eq!(table.rows.len(), cases.len());
        for (row, (name, category, brand)) in table.rows.iter().zip(cases) {
            assert_eq!(row.values[4], Value::Text(name.into()));
            assert_eq!(row.values[8], text_value(category.into()), "{name}");
            assert_eq!(row.values[9], text_value(brand.into()), "{name}");
        }
        std::fs::remove_dir_all(dir).unwrap();
    }

    #[test]
    fn selects_latest_file_validates_and_classifies_records() {
        let dir = unique_temp_path("invoice-happy-path");
        std::fs::create_dir_all(&dir).unwrap();

        // 较早日期的文件必须被忽略。
        write_invoice_workbook(
            &dir.join("发票_20260913.xlsx"),
            "发票_20260913",
            &[sample_source_row(
                "2026-09-13 08:00:00",
                "蓝票",
                "开票完成",
                "销售日期:2026-09-13 单据号:收款OLD0000001",
                "*旧数据*不应出现",
            )],
        );

        write_invoice_workbook(
            &dir.join("发票_20260914.xlsx"),
            "发票_20260914",
            &[
                sample_source_row(
                    "2026-09-14 10:00:00",
                    "蓝票",
                    "开票完成",
                    "销售日期:2026-07-28 单据号:收款ZEXQ000062",
                    "*家用清洁电器具*小天鹅-洗衣机-TG12TP3",
                ),
                sample_source_row(
                    "2026-09-14 11:00:00",
                    "蓝票",
                    "开票完成",
                    "销售日期:2026-07-14 单据号:收款ZEXQ000099",
                    "重复单据商品甲",
                ),
                sample_source_row(
                    "2026-09-14 11:30:00",
                    "蓝票",
                    "开票完成",
                    "销售日期:2026-07-14 单据号:收款ZEXQ000099",
                    "重复单据商品乙",
                ),
                sample_source_row(
                    "2026-09-14 12:00:00",
                    "红票",
                    "开票完成",
                    "红冲",
                    "异常商品",
                ),
            ],
        );

        let job = InvoiceJob;
        let table = job.run(&dir).unwrap();

        assert_eq!(table.columns.len(), 10);
        assert_eq!(table.rows.len(), 4);

        // 正常记录：星号清洗后的商品名称，唯一匹配单据号，且不含旧文件数据。
        assert_eq!(
            table.rows[0].values[4],
            Value::Text("小天鹅-洗衣机-TG12TP3".to_string())
        );
        assert_eq!(table.rows[0].values[8], Value::Text("洗衣机".into()));
        assert_eq!(table.rows[0].values[9], Value::Text("美的".into()));
        assert_eq!(table.rows[0].fill, None);
        assert_eq!(
            table.rows[0].values[7],
            Value::Text("260728ZEXQ000062".to_string())
        );

        // 重复记录：匹配单据号相同的两条记录均归入重复组、黄色填充，位于正常记录之后。
        assert_eq!(table.rows[1].fill, Some(Fill::Yellow));
        assert_eq!(table.rows[2].fill, Some(Fill::Yellow));
        assert_eq!(
            table.rows[1].values[7],
            Value::Text("260714ZEXQ000099".to_string())
        );
        assert_eq!(
            table.rows[2].values[7],
            Value::Text("260714ZEXQ000099".to_string())
        );

        // 异常记录：红票，粉色填充，位于最底部。
        assert_eq!(table.rows[3].fill, Some(Fill::Pink));
        assert_eq!(table.rows[3].values[1], Value::Text("红票".to_string()));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_header_mismatch() {
        let dir = unique_temp_path("invoice-bad-header");
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("发票_20260914.xlsx");

        let mut workbook = Workbook::new();
        let sheet = workbook.add_worksheet();
        sheet.set_name("发票_20260914").unwrap();
        sheet.write_string(5, 0, "错误表头").unwrap();
        workbook.save(&path).unwrap();

        let error = InvoiceJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn rejects_invalid_filename_date() {
        let dir = unique_temp_path("invoice-bad-filename-date");
        std::fs::create_dir_all(&dir).unwrap();
        write_invoice_workbook(
            &dir.join("发票_20261399.xlsx"),
            "发票_20261399",
            &[sample_source_row(
                "2026-09-14 10:00:00",
                "蓝票",
                "开票完成",
                "",
                "",
            )],
        );

        let error = InvoiceJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::Structure { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn reports_no_input_when_nothing_matches() {
        let dir = unique_temp_path("invoice-no-input");
        std::fs::create_dir_all(&dir).unwrap();

        let error = InvoiceJob.run(&dir).unwrap_err();
        assert!(matches!(error, ProcessError::NoInput { .. }));

        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn maps_newly_confirmed_invoice_product_names() {
        let cases = [
            ("创维-国产艺术电视LED65寸-65Q6H", "彩电", "创维"),
            ("创维-国产普通LED65寸-65G5K", "彩电", "创维"),
            ("创维-壁纸电视LED75寸-75Q8H", "彩电", "创维"),
            ("创维-壁纸电视LED100寸-100W8H", "彩电", "创维"),
            ("小天鹅-洗鞋机-TXX30U20", "洗衣机", "美的"),
            ("OPPO-平板电脑", "数码", "OPPO"),
            ("OPPO-watch5 仙踪绿42", "数码", "OPPO"),
            ("OPPO-watch5 月光白", "数码", "OPPO"),
            ("OPPO watch5 绿", "数码", "OPPO"),
            ("OPPO手机，OPPO Reno15，16+256", "数码", "OPPO"),
            ("OPPO  pad air5柔光版 12+256", "数码", "OPPO"),
            ("学习机", "数码", ""),
            ("空调美的", "空调", "美的"),
            ("colmo-空调-型号", "空调", "美的"),
            ("OPPO Encoclip2耳机", "", "OPPO"),
        ];
        for (name, expected_cat, expected_brand) in cases {
            let (cat, brand) = split_product_name(name);
            assert_eq!(
                (cat.as_str(), brand.as_str()),
                (expected_cat, expected_brand),
                "{name}"
            );
        }
    }
}
