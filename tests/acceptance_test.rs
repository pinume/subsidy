use calamine::{Data, DataType, Range, Reader, open_workbook_auto};
use rust_decimal::Decimal;
use rust_decimal::prelude::FromPrimitive;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::io::Read;
use std::path::{Path, PathBuf};

#[path = "fixtures/cli_process.rs"]
mod cli_process;
#[path = "../src/test_support.rs"]
mod test_support;

use cli_process::run_cli_process;
use test_support::unique_temp_path;

/// 真实数据验收：数据会持续更新，只断言任意批次都成立的关系，不写死批次计数。
#[test]
#[ignore = "requires a raw dataset via COMBINE_SOURCE_DIR"]
fn real_dataset_invariants() {
    let source_dir = std::env::var_os("COMBINE_SOURCE_DIR")
        .map(std::path::PathBuf::from)
        .expect("set COMBINE_SOURCE_DIR to a raw dataset directory");
    let root = unique_temp_path("acceptance");
    let input = root.join("原始 数据");
    std::fs::create_dir_all(&input).unwrap();
    let mut originals = Vec::new();
    for entry in std::fs::read_dir(&source_dir).unwrap() {
        let path = entry.unwrap().path();
        if path.is_file() {
            let bytes = std::fs::read(&path).unwrap();
            std::fs::write(input.join(path.file_name().unwrap()), &bytes).unwrap();
            originals.push((path, bytes));
        }
    }
    let has_smart_home = has_same_year_smart_home(&input);
    let expected_cleaned = if has_smart_home { 9 } else { 8 };
    let expected_reports = if has_smart_home { 5 } else { 4 };
    let result = run_cli(&root);
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(
        result.status.success(),
        "{log}\n{}",
        String::from_utf8_lossy(&result.stderr)
    );
    assert_eq!(log.matches("处理成功").count(), expected_cleaned);
    assert_eq!(log.matches("报表成功").count(), expected_reports);
    assert!(!log.contains("请输入选项"));

    let cleaned = root.join("国补明细");
    let height = |name: &str| {
        let mut workbook = open_workbook_auto(cleaned.join(name)).unwrap();
        assert_eq!(workbook.sheet_names().len(), 1, "{name}");
        let rows = workbook.worksheet_range_at(0).unwrap().unwrap().height() - 1;
        assert!(rows > 0, "{name} 没有明细");
        rows
    };
    for name in ["发票明细.xlsx", "收款单统计.xlsx"] {
        height(name);
    }
    let unionpay_rows = height("银联交易明细门店.xlsx");
    let mut refund_rows = height("回款明细家电电脑.xlsx") + height("回款明细数码.xlsx");
    if has_smart_home {
        refund_rows += height("回款明细智能家居.xlsx");
    }
    let upload_rows = height("已上传数码.xlsx") + height("已上传家电电脑.xlsx");
    let coupon_rows = height("销售用券情况统计.xlsx");
    assert_eq!(
        std::fs::read_dir(&cleaned).unwrap().count(),
        expected_cleaned + 1
    );
    // 四类匹配互斥，合计等于销售用券明细数。
    let total: usize = log
        .split("；合计 ")
        .nth(1)
        .and_then(|rest| rest.split('。').next())
        .and_then(|n| n.parse().ok())
        .expect("匹配统计合计");
    assert_eq!(total, coupon_rows);
    assert_return_trace(&input, &cleaned);
    for (path, bytes) in originals {
        assert_eq!(
            std::fs::read(&path).unwrap(),
            bytes,
            "original changed: {}",
            path.display()
        );
        assert_eq!(
            std::fs::read(input.join(path.file_name().unwrap())).unwrap(),
            bytes
        );
    }

    let out_dir = root.join("国补报表");
    assert_eq!(
        std::fs::read_dir(&out_dir).unwrap().count(),
        expected_reports
    );
    let wb1_path = out_dir.join("国补上传情况汇总.xlsx");
    let wb2_path = out_dir.join("26年国补门店财务统筹表.xlsx");
    assert_ledgers(&input, &out_dir, has_smart_home);

    // 保存首次成功生成的报表副本，用于校验后续失败隔离时旧文件未被覆盖。
    let standalone = root.join("standalone");
    std::fs::create_dir(&standalone).unwrap();
    let standalone_summary = standalone.join("summary.xlsx");
    let standalone_finance = standalone.join("finance.xlsx");
    std::fs::copy(&wb1_path, &standalone_summary).unwrap();
    std::fs::copy(&wb2_path, &standalone_finance).unwrap();

    let mut wb1 = open_workbook_auto(&wb1_path).expect("Open WB1 failed");
    assert_eq!(
        wb1.sheet_names(),
        vec![
            "汇总",
            "品类品牌汇总",
            "审核失败明细",
            "异常回款明细",
            "异常发票明细",
            "国补发生情况",
            "国补收尾工作表"
        ]
    );

    // 汇总：第7行起依次为发生、已回款、未回款、（提示行）、通过、待审核、失败、未上传。
    let r_summary = wb1.worksheet_range("汇总").unwrap();
    let number = |row, col| {
        r_summary
            .get_value((row, col))
            .and_then(DataType::as_f64)
            .unwrap()
    };
    for row in [6, 7, 8, 10, 11, 12, 13] {
        assert!((number(row, 5) - number(row, 1) - number(row, 3)).abs() < 0.0001);
        assert_eq!(number(row, 6), number(row, 2) + number(row, 4));
    }
    assert!((number(8, 5) - (number(6, 5) - number(7, 5))).abs() < 0.0001);
    assert_eq!(number(8, 6), number(6, 6) - number(7, 6));
    // 未上传 = 未回款 - 审核通过未回款 - 待审核 - 审核失败（§4.1.1）。
    for (amt_col, cnt_col) in [(1, 2), (3, 4), (5, 6)] {
        let expected_amt =
            number(8, amt_col) - number(10, amt_col) - number(11, amt_col) - number(12, amt_col);
        assert!((number(13, amt_col) - expected_amt).abs() < 0.0001);
        assert_eq!(
            number(13, cnt_col),
            number(8, cnt_col) - number(10, cnt_col) - number(11, cnt_col) - number(12, cnt_col)
        );
    }
    // 表二（结构与比率分析）：合计发生额占比为 100%（非零发生额时），金额与表一对应。
    assert!((number(18, 5) - number(6, 5)).abs() < 0.0001);
    assert!((number(18, 6) - 1.0).abs() < 0.0001);
    assert!((number(19, 5) - number(7, 5)).abs() < 0.0001);
    assert!((number(20, 5) - (number(7, 5) + number(10, 5))).abs() < 0.0001);
    let mut coupons = open_workbook_auto(cleaned.join("销售用券情况统计.xlsx")).unwrap();
    let coupons = coupons.worksheet_range_at(0).unwrap().unwrap();
    let subsidy_total: f64 = coupons
        .rows()
        .skip(1)
        .filter_map(|row| row[5].as_f64())
        .sum();
    // 合计是家电电脑、数码各自舍入到 0.01 万元后再相加，与精确补贴额之差不超过 100 元。
    let displayed_yuan = number(6, 5) * 10000.0;
    let gap = (displayed_yuan - subsidy_total).abs();
    assert!(
        gap < 100.0 + 0.01,
        "汇总合计 {displayed_yuan} 与销售用券补贴额 {subsidy_total} 相差 {gap} 元，超过两位小数舍入范围"
    );

    let r_cat = wb1.worksheet_range("品类品牌汇总").unwrap();
    assert!(r_cat.height() > 5);
    assert_eq!(r_cat.width(), 12);
    assert_eq!(
        r_cat.get_value((3, 6)),
        Some(&Data::String("本月上传情况".into()))
    );
    for (col, label) in [
        (2, "国补发生额"),
        (4, "未上传"),
        (6, "昨日上传"),
        (8, "今日上传"),
        (10, "本月单月累计上传"),
    ] {
        let header_row = if col <= 4 { 3 } else { 4 };
        assert_eq!(
            r_cat.get_value((header_row, col)),
            Some(&Data::String(label.into()))
        );
        assert_eq!(
            r_cat.get_value((5, col)),
            Some(&Data::String("金额（万元）".into()))
        );
    }
    // 有名称的非数码大类在品牌行后附总计，等于这些行已显示的金额与数量。数码与空财务大类不附总计。末行合计品牌行与数码行，不把各大类总计再加一遍。
    let num = |cell: &Data| match cell {
        Data::Empty => 0.0,
        other => other.as_f64().unwrap(),
    };
    let named = |cell: &Data| matches!(cell, Data::String(text) if !text.is_empty());
    let mut digital_rows = 0usize;
    let data_rows: Vec<_> = r_cat.rows().skip(6).collect();
    let (last, body) = data_rows.split_last().unwrap();
    assert_eq!(last[0], Data::String("总计".into()));
    assert!(last[1].is_empty());
    let mut block_sums = [0.0f64; 10];
    let mut block_brands = 0usize;
    let mut block_unnamed = false;
    let mut grand_sums = [0.0f64; 10];
    for row in body {
        if row[0] == Data::String("数码".into()) && row[1].is_empty() {
            assert_eq!(block_brands, 0, "数码前的大类缺少总计");
            digital_rows += 1;
            for (idx, slot) in grand_sums.iter_mut().enumerate() {
                *slot += num(&row[2 + idx]);
            }
        } else if row[1] == Data::String("总计".into()) {
            assert!(block_brands > 0, "总计前没有品牌行");
            for (idx, expected) in block_sums.into_iter().enumerate() {
                assert!((num(&row[2 + idx]) - expected).abs() < 0.001);
            }
            block_sums = [0.0; 10];
            block_brands = 0;
            block_unnamed = false;
        } else if named(&row[0]) && block_brands > 0 {
            assert!(block_unnamed, "大类缺少总计");
            block_sums = [0.0; 10];
            block_brands = 1;
            block_unnamed = false;
            for (idx, slot) in block_sums.iter_mut().enumerate() {
                *slot += num(&row[2 + idx]);
            }
            for (idx, slot) in grand_sums.iter_mut().enumerate() {
                *slot += num(&row[2 + idx]);
            }
        } else {
            if block_brands == 0 {
                block_unnamed = !named(&row[0]);
            }
            block_brands += 1;
            for (idx, slot) in block_sums.iter_mut().enumerate() {
                *slot += num(&row[2 + idx]);
            }
            for (idx, slot) in grand_sums.iter_mut().enumerate() {
                *slot += num(&row[2 + idx]);
            }
        }
    }
    if block_brands != 0 {
        assert!(block_unnamed, "末尾大类缺少总计");
    }
    assert_eq!(digital_rows, 1, "品类品牌汇总应仅包含一行合并后的数码汇总");
    for (idx, expected) in grand_sums.into_iter().enumerate() {
        assert!((num(&last[2 + idx]) - expected).abs() < 0.001);
    }

    // 国补收尾工作表包含品类品牌汇总的全部（大类, 品牌）行，并共享昨日/累计上传（Y–AB 对 G–H / K–L）；
    // 收尾表按 §4.7.1 额外保留仅含退货记录的组合，故以品类品牌汇总为子集按键对齐校验。
    let r_close = wb1.worksheet_range("国补收尾工作表").unwrap();
    assert_eq!(r_close.width(), 28);
    assert_eq!(
        r_close.get_value((4, 4)),
        Some(&Data::String("本月新增".into()))
    );
    assert_eq!(
        r_close.get_value((3, 24)),
        Some(&Data::String("本月上传情况".into()))
    );
    let close_rows: Vec<_> = r_close.rows().skip(6).collect();
    assert!(close_rows.len() >= data_rows.len());
    fn index_rows<'a>(rows: &[&'a [Data]]) -> HashMap<(String, String), &'a [Data]> {
        let mut current_cat = String::new();
        let mut indexed = HashMap::new();
        for &row in rows {
            let cat = text(&row[0]);
            let brand = text(&row[1]);
            if !cat.is_empty() {
                current_cat = cat;
            } else if brand.is_empty() {
                current_cat.clear();
            }
            let key = if current_cat == "数码" || current_cat == "总计" {
                (current_cat.clone(), String::new())
            } else {
                (current_cat.clone(), brand)
            };
            assert!(
                indexed.insert(key.clone(), row).is_none(),
                "重复行：{key:?}"
            );
        }
        indexed
    }
    let close_by_key = index_rows(&close_rows);
    for (key, cat_row) in index_rows(&data_rows) {
        let close_row = close_by_key
            .get(&key)
            .unwrap_or_else(|| panic!("国补收尾工作表缺少品类品牌行：{key:?}"));
        for (cat_col, close_col) in [(6, 24), (7, 25), (10, 26), (11, 27)] {
            assert_eq!(
                close_row[close_col], cat_row[cat_col],
                "上传列不一致：{key:?}"
            );
        }
    }

    // 异常发票明细：按匹配单据号（第8列）升序，空值置后。
    let r_inv_anom = wb1.worksheet_range("异常发票明细").unwrap();
    assert_eq!(r_inv_anom.width(), 8);
    let inv_doc_keys: Vec<_> = r_inv_anom
        .rows()
        .skip(5)
        .map(|row| {
            let value = row[7].to_string();
            (value.is_empty(), value)
        })
        .collect();
    assert!(inv_doc_keys.windows(2).all(|pair| pair[0] <= pair[1]));

    // 国补发生情况：固定 13 品牌组 × 4 列 = 52 列，每组 未回款 = 使用金额 - 已回款。
    let r_occ_brand = wb1.worksheet_range("国补发生情况").unwrap();
    assert_eq!(r_occ_brand.height(), 6);
    assert_eq!(r_occ_brand.width(), 52);
    for group in 0..13 {
        let base = group * 4;
        let used = r_occ_brand
            .get_value((5, base))
            .and_then(DataType::as_f64)
            .unwrap();
        let paid = r_occ_brand
            .get_value((5, base + 1))
            .and_then(DataType::as_f64)
            .unwrap();
        let unpaid = r_occ_brand
            .get_value((5, base + 2))
            .and_then(DataType::as_f64)
            .unwrap();
        assert!((unpaid - (used - paid)).abs() < 0.0001);
    }

    // 审核失败明细的笔数与汇总一致；家电电脑区块按商品名称排序、空值置后。
    let r_fail = wb1.worksheet_range("审核失败明细").unwrap();
    let sections = data_sections(&r_fail);
    let fail_cnt: usize = sections.iter().map(|section| section.len()).sum();
    assert_eq!(fail_cnt as f64, number(12, 6));
    let product_names: Vec<_> = sections[0]
        .iter()
        .map(|row| {
            let value = row[7].to_string();
            (value.is_empty(), value)
        })
        .collect();
    assert!(product_names.windows(2).all(|pair| pair[0] <= pair[1]));

    // 异常回款明细：每个区块按参考号排序，空值与重复参考号的分组规则不变。
    let r_ref_anom = wb1.worksheet_range("异常回款明细").unwrap();
    for section in data_sections(&r_ref_anom) {
        let references: Vec<_> = section
            .iter()
            .map(|row| {
                let value = row[2].to_string();
                (value.is_empty(), value)
            })
            .collect();
        let counts = references
            .iter()
            .fold(HashMap::new(), |mut counts, (_, value)| {
                *counts.entry(value).or_insert(0) += 1;
                counts
            });
        let keys: Vec<_> = references
            .iter()
            .map(|(empty, value)| (*empty, counts[value] == 1, value))
            .collect();
        assert!(keys.windows(2).all(|pair| pair[0] <= pair[1]));
    }

    let mut wb2 = open_workbook_auto(&wb2_path).expect("Open WB2 failed");
    assert_eq!(
        wb2.sheet_names(),
        vec![
            "最终匹配表（全部的国补发生数据上匹配）",
            "1.门店国补发生表（银联系统直接导出，不需要加工）",
            "2.门店累计回款表（事业部财务下发，门店筛选自己的）",
            "3.门店上传明细（从门店银联后台每月导出后汇总）"
        ]
    );
    let r_occ = wb2
        .worksheet_range("1.门店国补发生表（银联系统直接导出，不需要加工）")
        .unwrap();
    assert_eq!(r_occ.height(), unionpay_rows + 1);
    assert_eq!(r_occ.width(), 26);
    assert!(matches!(r_occ.get_value((1, 0)), Some(Data::DateTime(_))));
    let r_ref = wb2
        .worksheet_range("2.门店累计回款表（事业部财务下发，门店筛选自己的）")
        .unwrap();
    assert_eq!(r_ref.height(), refund_rows + 1);
    assert_eq!(r_ref.width(), 24);
    let r_up = wb2
        .worksheet_range("3.门店上传明细（从门店银联后台每月导出后汇总）")
        .unwrap();
    assert_eq!(r_up.height(), upload_rows + 1);
    assert_eq!(r_up.width(), 60);
    assert_eq!(r_up.get_value((0, 59)).unwrap(), "开票日期");
    let r_final = wb2
        .worksheet_range("最终匹配表（全部的国补发生数据上匹配）")
        .unwrap();
    assert_eq!(r_final.height(), unionpay_rows + 1);
    assert_eq!(r_final.width(), 27);
    assert!(matches!(r_final.get_value((1, 1)), Some(Data::DateTime(_))));
    for row in r_final.rows().skip(1) {
        let red = row[26].to_string();
        assert!(["是", ""].contains(&red.as_str()), "红冲列 {red}");
        // 红冲判断依赖最终发票号。
        assert!(red.is_empty() || !row[25].to_string().is_empty());
    }

    // 银联清洗失败时，两份依赖明细的工作簿都不重写。
    let summary_before = std::fs::read(&wb1_path).unwrap();
    let finance_before = std::fs::read(&wb2_path).unwrap();
    let unionpay = cleaned.join("银联交易明细门店.xlsx");
    let saved_unionpay = cleaned.join("saved-unionpay.xlsx");
    std::fs::rename(&unionpay, &saved_unionpay).unwrap();
    std::fs::create_dir(&unionpay).unwrap();
    let result = run_cli(&root);
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(!result.status.success());
    assert!(
        log.contains(&format!("成功 {}，失败 1", expected_cleaned - 1)),
        "{log}"
    );
    assert!(
        log.contains("[国补上传情况汇总] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    assert!(
        log.contains("[26年国补门店财务统筹表] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    assert_eq!(std::fs::read(&wb1_path).unwrap(), summary_before);
    assert_eq!(std::fs::read(&wb2_path).unwrap(), finance_before);
    std::fs::remove_dir(&unionpay).unwrap();
    std::fs::rename(&saved_unionpay, &unionpay).unwrap();

    // 缺少原始发票时销售用券清洗失败，两份工作簿保持上次发布的文件。
    let invoice = cleaned.join("发票明细.xlsx");
    let invoice_before = std::fs::read(&invoice).unwrap();
    let coupons = cleaned.join("销售用券情况统计.xlsx");
    let coupons_before = std::fs::read(&coupons).unwrap();
    let mut ledgers = vec![out_dir.join("家电台账.xlsx"), out_dir.join("数码台账.xlsx")];
    if has_smart_home {
        ledgers.push(out_dir.join("智能家居台账.xlsx"));
    }
    let ledgers_before: Vec<_> = ledgers
        .iter()
        .map(|path| std::fs::read(path).unwrap())
        .collect();
    for path in files_matching(&input, |stem| stem.starts_with("发票_")) {
        let name = path.file_name().unwrap().to_string_lossy().into_owned();
        std::fs::rename(&path, path.with_file_name(format!("{name}.bak"))).unwrap();
    }
    let result = run_cli(&root);
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(!result.status.success());
    assert!(log.contains("[销售用券情况统计] 处理失败"), "{log}");
    assert!(
        log.contains("[国补上传情况汇总] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    assert!(
        log.contains("[26年国补门店财务统筹表] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    // 各份台账都依赖原始发票：缺少发票时均失败并保留旧文件。
    assert!(log.contains("[家电台账] 报表失败"), "{log}");
    assert!(log.contains("[数码台账] 报表失败"), "{log}");
    if has_smart_home {
        assert!(log.contains("[智能家居台账] 报表失败"), "{log}");
    }
    assert_eq!(std::fs::read(&invoice).unwrap(), invoice_before);
    assert_eq!(std::fs::read(&coupons).unwrap(), coupons_before);
    assert_workbook_equal(&wb1_path, &standalone_summary);
    assert_workbook_equal(&wb2_path, &standalone_finance);
    for (path, bytes) in ledgers.iter().zip(ledgers_before) {
        assert_eq!(std::fs::read(path).unwrap(), bytes);
    }

    std::fs::remove_dir_all(root).unwrap();
}

/// 台账验收（报表规则§6）：预期值只用 calamine 从原始工作簿独立计算，不复用生产读取与补值。
fn assert_ledgers(input: &Path, out_dir: &Path, has_smart_home: bool) {
    let invoices = source_invoices(input);
    let mut references = None;
    let mut specs: Vec<&LedgerSpec> = LEDGERS.iter().collect();
    if has_smart_home {
        specs.extend(SMART_HOME_LEDGERS.iter());
    }
    for spec in specs {
        let sources = ledger_source_rows(spec, input);
        let mut book =
            open_workbook_auto(out_dir.join(format!("{}.xlsx", spec.file_stem))).unwrap();
        let output = book.worksheet_range(spec.sheet).unwrap();
        // 第1行标题，第2行表头，第3行起为数据。
        let rows: Vec<_> = output.rows().collect();
        let header: Vec<_> = rows[1].iter().map(text).collect();
        let rows = &rows[2..];
        assert_eq!(rows.len(), sources.len(), "{} 数据行数", spec.sheet);

        for (index, (source, row)) in sources.iter().zip(rows).enumerate() {
            let actual = |field: &str| {
                let col = header.iter().position(|name| name == field);
                &row[col.unwrap_or_else(|| panic!("{} 缺少输出列 {field}", spec.sheet))]
            };
            let at = |field: &str| {
                format!(
                    "{} 源表“{}”第{}行 → 输出第{}行 字段 {field}",
                    spec.sheet,
                    source.sheet,
                    source.row,
                    index + 3
                )
            };
            // 值比较会抹平单元格类型，另按实际输出单元格断言类型（§6.1 第4条）。
            for field in spec.text_columns {
                let cell = actual(field);
                assert!(
                    matches!(cell, Data::Empty | Data::String(_)),
                    "{} 应为文本：{cell:?}",
                    at(field)
                );
            }
            for field in spec.other_amount_columns {
                if let Data::String(raw) = actual(field) {
                    assert!(
                        raw.trim().parse::<Decimal>().is_err(),
                        "{} 可解析金额应为数值：{raw:?}",
                        at(field)
                    );
                }
            }
            for field in ["拨付批次", "序号", "商户订单号", spec.invoice_field] {
                assert_eq!(
                    text(actual(field)),
                    text(source.get(field)),
                    "{}",
                    at(field)
                );
            }
            assert_amount(actual("补贴金额"), source.get("补贴金额"), &at("补贴金额"));

            let number = text(source.get(spec.invoice_field)).trim().to_string();
            let invoice = invoices.get(&number);
            let red = invoice.is_some_and(|invoice| invoice.status.trim() == "已红冲");
            assert_eq!(
                text(actual("发票状态")),
                if red { "已红冲" } else { "" },
                "{}",
                at("发票状态")
            );

            let buyer = "发票头/购买方名称";
            let invoice_buyer = invoice.map_or(Data::Empty, |invoice| invoice.buyer.clone());
            if !spec.appliance {
                assert_eq!(text(actual(buyer)), text(&invoice_buyer), "{}", at(buyer));
                let store = "门店名称/县域编码";
                assert_eq!(
                    text(actual(store)),
                    text(source.get(store)),
                    "{}",
                    at(store)
                );
                continue;
            }
            let expected = if blank(source.get(buyer)) {
                &invoice_buyer
            } else {
                source.get(buyer)
            };
            if blank(expected) {
                assert!(blank(actual(buyer)), "{}", at(buyer));
            } else {
                assert_eq!(text(actual(buyer)), text(expected), "{}", at(buyer));
            }
            let total = "发票金额";
            let expected = if blank(source.get(total)) {
                invoice.map_or(&Data::Empty, |invoice| &invoice.total)
            } else {
                source.get(total)
            };
            assert_amount(actual(total), expected, &at(total));

            let field = "交易参考号";
            let expected = if blank(source.get(field)) {
                let references = references.get_or_insert_with(|| source_references(input));
                let order = text(source.get("商户订单号")).trim().to_string();
                match references.get(&order) {
                    None => String::new(),
                    Some(found) => {
                        assert_eq!(
                            found.len(),
                            1,
                            "违反业务前提（同一订单号只对应一个参考号），待业务确认：订单号 {order} → {found:?}；{}",
                            at(field)
                        );
                        found.keys().next().unwrap().clone()
                    }
                }
            } else {
                text(source.get(field))
            };
            assert_eq!(text(actual(field)), expected, "{}", at(field));
        }
    }
}

struct LedgerSpec {
    file_stem: &'static str,
    sheet: &'static str,
    file_suffix: &'static str,
    short_file_suffix: &'static str,
    merchant: &'static str,
    appliance: bool,
    invoice_field: &'static str,
    /// 非空时必须写为文本的标识列。
    text_columns: &'static [&'static str],
    /// 不做源值比较的金额列：可解析金额不得写成文本。
    other_amount_columns: &'static [&'static str],
    /// 本测试核对到的字段及其同义源表头（§6.2.1、§6.3.1、§6.4）；首项为商户字段。
    fields: &'static [(&'static str, &'static [&'static str])],
}

const LEDGERS: [LedgerSpec; 2] = [
    LedgerSpec {
        file_stem: "家电台账",
        sheet: "家电台账",
        file_suffix: "年家电类以旧换新补贴明细已经回款下发",
        short_file_suffix: "年以旧换新补贴明细",
        merchant: "89813015722APT1",
        appliance: true,
        invoice_field: "发票号",
        text_columns: &["序号", "商户订单号", "交易订单号", "交易参考号", "发票号"],
        other_amount_columns: &["其他支付", "销售金额", "实收销售金额"],
        fields: &[
            (
                "核销商编",
                &["核销商编", "商户编号", "商户号", "经销商编号"],
            ),
            ("拨付批次", &["拨付批次"]),
            ("序号", &["序号"]),
            ("商户订单号", &["商户订单号"]),
            ("补贴金额", &["补贴金额"]),
            ("发票号", &["发票号"]),
            ("发票头/购买方名称", &["发票头/购买方名称"]),
            ("发票金额", &["发票金额"]),
            ("交易参考号", &["交易参考号"]),
        ],
    },
    LedgerSpec {
        file_stem: "数码台账",
        sheet: "数码台账",
        file_suffix: "年数码补贴明细已经回款下发",
        short_file_suffix: "年数码补贴明细",
        merchant: "89813014812B06R",
        appliance: false,
        invoice_field: "发票号码",
        text_columns: &[
            "序号",
            "商户订单号",
            "参考号",
            "发票号码",
            "门店名称/县域编码",
        ],
        other_amount_columns: &["销售金额"],
        fields: &[
            ("商户编号", &["商户编号", "经销商编号"]),
            ("拨付批次", &["拨付批次"]),
            ("序号", &["序号"]),
            ("门店名称/县域编码", &["门店名称/县域编码"]),
            ("商户订单号", &["商户订单号"]),
            ("补贴金额", &["补贴金额", "补贴销售金额"]),
            ("发票号码", &["发票号码"]),
        ],
    },
];

const SMART_HOME_LEDGERS: [LedgerSpec; 2] = [
    LedgerSpec {
        file_stem: "智能家居台账",
        sheet: "智能家居家电台账",
        file_suffix: "智能家居",
        short_file_suffix: "智能家居",
        merchant: "89813015722APT1",
        appliance: true,
        invoice_field: "发票号",
        text_columns: &["序号", "商户订单号", "交易订单号", "交易参考号", "发票号"],
        other_amount_columns: &["其他支付", "销售金额", "实收销售金额"],
        fields: &[
            (
                "核销商编",
                &["核销商编", "商户编号", "商户号", "经销商编号"],
            ),
            ("拨付批次", &["拨付批次"]),
            ("序号", &["序号"]),
            ("商户订单号", &["商户订单号"]),
            ("补贴金额", &["补贴金额", "补贴销售金额"]),
            ("发票号", &["发票号码", "发票号"]),
            ("发票头/购买方名称", &["发票头/购买方名称"]),
            ("发票金额", &["发票金额"]),
            ("交易参考号", &["参考号", "交易参考号"]),
        ],
    },
    LedgerSpec {
        file_stem: "智能家居台账",
        sheet: "智能家居数码台账",
        file_suffix: "智能家居",
        short_file_suffix: "智能家居",
        merchant: "89813014812B06R",
        appliance: false,
        invoice_field: "发票号码",
        text_columns: &[
            "序号",
            "商户订单号",
            "参考号",
            "发票号码",
            "门店名称/县域编码",
        ],
        other_amount_columns: &["销售金额"],
        fields: &[
            ("商户编号", &["商户编号", "经销商编号"]),
            ("拨付批次", &["拨付批次"]),
            ("序号", &["序号"]),
            ("门店名称/县域编码", &["门店名称/县域编码"]),
            ("商户订单号", &["商户订单号"]),
            ("补贴金额", &["补贴金额", "补贴销售金额"]),
            ("发票号码", &["发票号码"]),
        ],
    },
];

fn main_refund_year(input: &Path) -> Option<u32> {
    files_matching(input, |_| true)
        .iter()
        .filter_map(|path| {
            let name = path.file_stem()?.to_str()?;
            for spec in &LEDGERS {
                if let Some(year) = name
                    .strip_suffix(spec.file_suffix)
                    .or_else(|| name.strip_suffix(spec.short_file_suffix))
                    && year.len() == 4
                    && year.bytes().all(|b| b.is_ascii_digit())
                {
                    return year.parse::<u32>().ok();
                }
            }
            None
        })
        .max()
}

fn has_same_year_smart_home(input: &Path) -> bool {
    let main_year = main_refund_year(input);
    files_matching(input, |_| true).iter().any(|path| {
        let Some(name) = path.file_stem().and_then(|s| s.to_str()) else {
            return false;
        };
        let Some(year) = name.strip_suffix("智能家居") else {
            return false;
        };
        year.len() == 4
            && year.bytes().all(|b| b.is_ascii_digit())
            && year
                .parse::<u32>()
                .ok()
                .is_some_and(|y| main_year.is_none_or(|expected| y == expected))
    })
}

struct SourceRow {
    sheet: String,
    /// Excel 行号（从1开始）。
    row: u32,
    values: HashMap<&'static str, Data>,
}

impl SourceRow {
    fn get(&self, field: &str) -> &Data {
        &self.values[field]
    }
}

/// 按 Excel 绝对行（从0开始）返回从 A 列起的整行。
fn absolute_row(range: &Range<Data>, row: u32) -> Vec<Data> {
    let end = range.end().map_or(0, |(_, col)| col + 1);
    (0..end)
        .map(|col| range.get_value((row, col)).cloned().unwrap_or(Data::Empty))
        .collect()
}

fn header_names(range: &Range<Data>, row: u32) -> Vec<String> {
    absolute_row(range, row)
        .iter()
        .map(|cell| text(cell).trim().to_string())
        .collect()
}

fn column(header: &[String], names: &[&str], location: &str) -> Option<usize> {
    let found: Vec<_> = (0..header.len())
        .filter(|&col| names.contains(&header[col].as_str()))
        .collect();
    assert!(found.len() <= 1, "{location} 表头 {names:?} 重复");
    found.first().copied()
}

fn files_matching(input: &Path, matches: impl Fn(&str) -> bool) -> Vec<PathBuf> {
    let mut entries = Vec::new();
    let mut xlsx_stems = HashSet::new();
    for entry in std::fs::read_dir(input).unwrap() {
        let path = entry.unwrap().path();
        if !path.is_file() {
            continue;
        }
        let Some(name) = path.file_name().and_then(|name| name.to_str()) else {
            continue;
        };
        if name.starts_with("~$") {
            continue;
        }
        let Some((stem, ext)) = name.rsplit_once('.') else {
            continue;
        };
        let is_xlsx = ext.eq_ignore_ascii_case("xlsx");
        let is_xls = ext.eq_ignore_ascii_case("xls");
        if (!is_xlsx && !is_xls) || !matches(stem) {
            continue;
        }
        if is_xlsx {
            xlsx_stems.insert(stem.to_string());
        }
        entries.push((stem.to_string(), is_xlsx, path));
    }
    let mut seen_stems = HashSet::new();
    let mut files: Vec<_> = entries
        .into_iter()
        .filter(|(stem, is_xlsx, _)| *is_xlsx || !xlsx_stems.contains(stem))
        .map(|(stem, _, path)| {
            assert!(
                seen_stems.insert(stem.clone()),
                "源目录存在同主名同格式的大小写重复文件：{stem}"
            );
            path
        })
        .collect();
    files.sort();
    files
}

/// 最新年份源文件中的本店记录：按工作表及行顺序读取，再按拨付批次首次出现的顺序稳定分组。
/// 智能家居台账按 §11.1 限定与主回款最新年份一致。
fn ledger_source_rows(spec: &LedgerSpec, input: &Path) -> Vec<SourceRow> {
    let smart_home_year = (spec.file_suffix == "智能家居")
        .then(|| main_refund_year(input))
        .flatten();
    let path = files_matching(input, |_| true)
        .into_iter()
        .filter_map(|path| {
            let name = path.file_stem()?.to_str()?;
            let year = name
                .strip_suffix(spec.file_suffix)
                .or_else(|| name.strip_suffix(spec.short_file_suffix))?;
            if year.len() != 4 || !year.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            let year = year.parse::<u32>().ok()?;
            if smart_home_year.is_some_and(|expected| year != expected) {
                return None;
            }
            Some(((year, name.ends_with(spec.file_suffix)), path))
        })
        .max_by_key(|(key, _)| *key)
        .map(|(_, path)| path)
        .unwrap_or_else(|| panic!("{} 缺少补贴明细源文件", spec.sheet));
    let mut book = open_workbook_auto(path).unwrap();
    let mut groups: Vec<(String, Vec<SourceRow>)> = Vec::new();
    for sheet in book.sheet_names() {
        if sheet.trim() == "汇总" {
            continue;
        }
        let range = book.worksheet_range(&sheet).unwrap();
        let find_header = |names: &[&str]| {
            (0..20).find(|&row| {
                header_names(&range, row)
                    .iter()
                    .any(|name| names.contains(&name.as_str()))
            })
        };
        let header_row = find_header(&["拨付批次"])
            .or_else(|| find_header(spec.fields[0].1))
            .unwrap_or_else(|| panic!("{} / {sheet} 找不到表头", spec.sheet));
        let header = header_names(&range, header_row);
        let columns: Vec<_> = spec
            .fields
            .iter()
            .map(|(field, names)| (*field, column(&header, names, &sheet)))
            .collect();
        let merchant = columns[0].1.expect("源表应有商户字段");
        for row in header_row + 1..=range.end().map_or(0, |(row, _)| row) {
            let cells = absolute_row(&range, row);
            if text(&cells[merchant]).trim() != spec.merchant {
                continue;
            }
            let source = SourceRow {
                sheet: sheet.clone(),
                row: row + 1,
                values: columns
                    .iter()
                    .map(|(field, col)| (*field, col.map_or(Data::Empty, |col| cells[col].clone())))
                    .collect(),
            };
            let batch = text(source.get("拨付批次")).trim().to_string();
            match groups.iter_mut().find(|(name, _)| *name == batch) {
                Some((_, rows)) => rows.push(source),
                None => groups.push((batch, vec![source])),
            }
        }
    }
    groups.into_iter().flat_map(|(_, rows)| rows).collect()
}

struct SourceInvoice {
    status: String,
    buyer: Data,
    total: Data,
}

/// 最新日期发票：按去首尾空白的非空数电发票号码索引。
fn source_invoices(input: &Path) -> HashMap<String, SourceInvoice> {
    let path = files_matching(input, |name| {
        name.strip_prefix("发票_")
            .is_some_and(|date| date.len() == 8 && date.bytes().all(|b| b.is_ascii_digit()))
    })
    .pop()
    .expect("缺少原始发票");
    let mut book = open_workbook_auto(path).unwrap();
    let range = book.worksheet_range_at(0).unwrap().unwrap();
    let header = header_names(&range, 5);
    let [number, buyer, total, status] = ["数电发票号码", "购方名称", "合计含税金额", "开票状态"]
        .map(|name| column(&header, &[name], "原始发票").expect(name));
    let mut invoices = HashMap::new();
    for row in 6..=range.end().unwrap().0 {
        let cells = absolute_row(&range, row);
        let key = text(&cells[number]).trim().to_string();
        if key.is_empty() {
            continue;
        }
        let invoice = SourceInvoice {
            status: text(&cells[status]),
            buyer: cells[buyer].clone(),
            total: cells[total].clone(),
        };
        assert!(
            invoices.insert(key.clone(), invoice).is_none(),
            "原始发票第{}行号码重复：{key}",
            row + 1
        );
    }
    invoices
}

/// 家电已上传原始工作簿：订单号 → 各不同非空检索参考号及其首个源位置。
fn source_references(input: &Path) -> HashMap<String, BTreeMap<String, String>> {
    let mut references: HashMap<String, BTreeMap<String, String>> = HashMap::new();
    for path in files_matching(input, |name| name.starts_with("MER_89813015722APT1_")) {
        let file = path.file_name().unwrap().to_string_lossy().into_owned();
        let mut book = open_workbook_auto(&path).unwrap();
        for sheet in book.sheet_names() {
            let range = book.worksheet_range(&sheet).unwrap();
            let header = header_names(&range, 1);
            let [order, reference] = ["订单号", "检索参考号"].map(|name| {
                header
                    .iter()
                    .position(|found| found == name)
                    .unwrap_or_else(|| panic!("{file} / {sheet} 缺少 {name}"))
            });
            for row in 2..=range.end().map_or(0, |(row, _)| row) {
                let cells = absolute_row(&range, row);
                let key = text(&cells[order]).trim().to_string();
                let value = text(&cells[reference]);
                if !key.is_empty() && !value.trim().is_empty() {
                    references
                        .entry(key)
                        .or_default()
                        .entry(value)
                        .or_insert_with(|| format!("{file} / {sheet} 第{}行", row + 1));
                }
            }
        }
    }
    references
}

/// 标识与序号按文本比较；数值型单元格还原为完整整数文本。
fn text(cell: &Data) -> String {
    match cell {
        Data::Empty => String::new(),
        Data::Float(value) if value.fract() == 0.0 => format!("{value:.0}"),
        other => other.to_string(),
    }
}

fn blank(cell: &Data) -> bool {
    text(cell).trim().is_empty()
}

/// 金额按十进制数值比较；空值为 `Ok(None)`（数值零是已有金额），无法解析时按原文比较。
fn amount(cell: &Data) -> Result<Option<Decimal>, String> {
    if blank(cell) {
        return Ok(None);
    }
    match cell {
        Data::Float(value) => Ok(Decimal::from_f64(*value)),
        Data::Int(value) => Ok(Some(Decimal::from(*value))),
        other => {
            let raw = other.to_string();
            raw.trim().parse().map(Some).map_err(|_| raw)
        }
    }
}

/// 可解析的源金额须输出为等值数值单元格；无法解析的按原文保留；空值留空。
fn assert_amount(actual: &Data, expected: &Data, location: &str) {
    match amount(expected) {
        Ok(None) => assert!(blank(actual), "{location} 应留空：{actual:?}"),
        Ok(value) => {
            assert!(
                matches!(actual, Data::Float(_) | Data::Int(_)),
                "{location} 应为数值：{actual:?}"
            );
            assert_eq!(amount(actual), Ok(value), "{location}");
        }
        Err(raw) => assert_eq!(actual, &Data::String(raw), "{location} 应保留原文"),
    }
}

/// 报表工作表的数据区块：第6行起，区块之间隔一空行、区块标题和列标题共3行。
fn data_sections(range: &Range<Data>) -> Vec<Vec<&[Data]>> {
    let rows: Vec<_> = range.rows().collect();
    let mut sections = Vec::new();
    let mut index = 5;
    while index < rows.len() {
        let mut section = Vec::new();
        while index < rows.len() && rows[index].iter().any(|cell| !cell.is_empty()) {
            section.push(rows[index]);
            index += 1;
        }
        sections.push(section);
        index += 3;
    }
    sections
}

fn run_cli(root: &std::path::Path) -> std::process::Output {
    run_cli_process(Some(root), "  \"原始 数据\"  \n".as_bytes())
}

fn assert_return_trace(input: &std::path::Path, cleaned: &std::path::Path) {
    let mut source = files_matching(input, |stem| stem == "收款单统计")
        .into_iter()
        .next()
        .map(|path| open_workbook_auto(path).unwrap())
        .expect("应提供收款单统计源文件");
    let source = source.worksheet_range_at(0).unwrap().unwrap();
    let mut receipts = open_workbook_auto(cleaned.join("收款单统计.xlsx")).unwrap();
    let receipts = receipts.worksheet_range_at(0).unwrap().unwrap();
    let rows: Vec<_> = receipts.rows().skip(1).collect();
    // 源表列序可能变化，按 0 基绝对坐标（第 2 行表头 row=1、第 3 行起明细 row=2+index）及表头名称定位。
    let category = header_names(&source, 1)
        .iter()
        .position(|header| header == "销售类别")
        .expect("收款单源表第2行应有销售类别");
    let categories: Vec<_> = (0..rows.len())
        .map(|index| {
            let cells = absolute_row(&source, 2 + index as u32);
            cells
                .get(category)
                .map(ToString::to_string)
                .unwrap_or_default()
        })
        .collect();
    let mut children: HashMap<String, Vec<usize>> = HashMap::new();
    for (index, row) in rows.iter().enumerate() {
        let original = row[3].to_string();
        if !original.is_empty() {
            children.entry(original).or_default().push(index);
        }
    }
    for (index, row) in rows.iter().enumerate() {
        // 独立验算：从正常销售单向后找补差/换货及实际退单，与生产追溯方向相反。
        let mut returned = false;
        if categories[index] == "正常销售" {
            let mut pending = vec![row[4].to_string()];
            let mut seen = HashSet::new();
            while let Some(key) = pending.pop() {
                if key.is_empty() || !seen.insert(key.clone()) {
                    continue;
                }
                for &child in children.get(&key).into_iter().flatten() {
                    match categories[child].as_str() {
                        "退货" => returned = true,
                        "零售补差" | "同型号换货" => {
                            pending.push(rows[child][4].to_string())
                        }
                        _ => {}
                    }
                }
            }
        }
        let expected = if categories[index] == "退货" {
            "退货-退单"
        } else if returned {
            "退货-原单"
        } else {
            ""
        };
        assert_eq!(row[5].to_string(), expected, "收款单第{}行", index + 2);
    }
}

fn assert_workbook_equal(left: &std::path::Path, right: &std::path::Path) {
    let mut left = zip::ZipArchive::new(std::fs::File::open(left).unwrap()).unwrap();
    let mut right = zip::ZipArchive::new(std::fs::File::open(right).unwrap()).unwrap();
    let names: Vec<_> = left.file_names().map(str::to_owned).collect();
    assert_eq!(left.len(), right.len());
    for name in names {
        // Creation timestamps do not affect workbook values or formatting.
        if name == "docProps/core.xml" {
            continue;
        }
        let mut a = Vec::new();
        let mut b = Vec::new();
        left.by_name(&name).unwrap().read_to_end(&mut a).unwrap();
        right.by_name(&name).unwrap().read_to_end(&mut b).unwrap();
        assert!(a == b, "workbook entry differs: {name}");
    }
}
