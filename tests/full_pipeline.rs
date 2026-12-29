use std::path::Path;

use calamine::{Data, Reader, open_workbook_auto};
use rust_xlsxwriter::Workbook;

#[path = "fixtures/cli_process.rs"]
mod cli_process;
#[path = "fixtures/headers.rs"]
mod headers;
#[path = "../src/test_support.rs"]
mod test_support;
#[path = "fixtures/unionpay.rs"]
mod unionpay_fixture;

use cli_process::run_cli_process;
use test_support::unique_temp_path;
use unionpay_fixture::UNIONPAY;

fn export(
    input: &Path,
    name: &str,
    header: &str,
    header_row: u32,
    title: &str,
    rows: &[&[(&str, &str)]],
    footer: Option<&str>,
) {
    let mut book = Workbook::new();
    let sheet = book.add_worksheet();
    if header_row > 0 {
        sheet.write_string(0, 0, title).unwrap();
    }
    let fields: Vec<_> = header.split('|').collect();
    for (col, field) in fields.iter().enumerate() {
        sheet.write_string(header_row, col as u16, *field).unwrap();
    }
    for (index, values) in rows.iter().enumerate() {
        for (field, value) in *values {
            let col = fields.iter().position(|name| name == field).unwrap();
            sheet
                .write_string(header_row + 1 + index as u32, col as u16, *value)
                .unwrap();
        }
    }
    if let Some(footer) = footer {
        sheet
            .write_string(header_row + 1 + rows.len() as u32, 0, footer)
            .unwrap();
    }
    book.save(input.join(name)).unwrap();
}

fn field(path: &Path, sheet: usize, row: usize, name: &str) -> Data {
    let mut book = open_workbook_auto(path).unwrap();
    let range = book.worksheet_range_at(sheet).unwrap().unwrap();
    let header = range.rows().next().unwrap();
    let col = header.iter().position(|cell| cell == name).unwrap();
    range.get((row, col)).unwrap().clone()
}

#[test]
fn cli_cleans_all_eight_categories_and_publishes_four_excel_reports() {
    let root = unique_temp_path("full");
    let input = root.join("raw");
    std::fs::create_dir_all(&input).unwrap();
    export(
        &input,
        "发票_20260914.xlsx",
        headers::INVOICE,
        5,
        "发票",
        &[&[
            ("开票时间", "2026-09-14 10:00:00"),
            ("开票类型", "蓝票"),
            ("数电发票号码", "123"),
            ("主要商品名称", "海尔洗衣机"),
            ("备注信息", "销售日期2026-09-14 单据号ZFFX000001"),
            ("开票状态", "开票完成"),
        ]],
        None,
    );
    export(
        &input,
        "收款单统计.xlsx",
        headers::RECEIPTS,
        1,
        "标题",
        &[&[
            ("日期", "2026-09-14"),
            ("单据号", "收款ZFFX000002"),
            ("销售类别", "退货"),
        ]],
        Some("合计"),
    );
    export(
        &input,
        "销售用券情况统计.xlsx",
        headers::COUPONS,
        1,
        "销售用券情况统计",
        &[
            &[
                ("单据号", "收款ZFFX000001"),
                ("单据日期", "2026-09-14"),
                ("商品名称", "海尔洗衣机"),
                ("品牌", "海尔"),
                ("财务大类", "洗衣机"),
                ("明细摘要", "16867252734N"),
                ("合计", "150.00"),
            ],
            &[
                ("单据号", "收款ZFFX000002"),
                ("单据日期", "2026-09-14"),
                ("商品名称", "手机"),
                ("品牌", "华为"),
                ("财务大类", "新业务类"),
                ("合计", "-15.00"),
            ],
        ],
        Some("合计"),
    );
    export(
        &input,
        "89813015722APT1_MX_20260914101809_1.xlsx",
        UNIONPAY,
        1,
        "汇总",
        &[&[
            ("清算时间", "20260914"),
            ("交易时间", "2026-09-14 10:18:09"),
            ("交易类型", "消费"),
            ("交易金额", "1000.00"),
            ("检索号", "16867252734N"),
            ("商户号", "89813015722APT1"),
            ("商户订单号", "order-a"),
        ]],
        Some("请注意：D1手续费字段为预估数据仅供参考，实际以17：40分之后的D1划付数据为准。"),
    );
    for (name, header, merchant_field, time_field, merchant, order, subsidy) in [
        (
            "2026年家电类以旧换新补贴明细已经回款下发.xlsx",
            headers::REFUND,
            "核销商编",
            "交易完成时间",
            "89813015722APT1",
            "order-a",
            "150.00",
        ),
        (
            "2026年数码补贴明细已经回款下发.xlsx",
            headers::DIGITAL_REFUND,
            "商户编号",
            "提交时间",
            "89813014812B06R",
            "other",
            "10.00",
        ),
    ] {
        export(
            &input,
            name,
            header,
            0,
            "",
            &[&[
                ("拨付批次", "批次1"),
                (merchant_field, merchant),
                ("商户订单号", order),
                ("补贴金额", subsidy),
                (time_field, "2026-09-14 10:00:00"),
            ]],
            None,
        );
    }
    for (merchant, tail, uuid, order, reference, status, invoice) in [
        (
            "89813015722APT1",
            headers::APPLIANCE,
            "a",
            "order-a",
            "16867252734N",
            "待审核",
            "123",
        ),
        (
            "89813014812B06R",
            headers::DIGITAL,
            "d",
            "order-d",
            "digital-ref",
            "审核终止",
            "",
        ),
    ] {
        export(
            &input,
            &format!("MER_{merchant}_20260914101809_yjhx.xlsx"),
            &format!("{}|{tail}", headers::UPLOADED),
            1,
            "标题",
            &[&[
                ("实时清分UUID", uuid),
                ("商户号", merchant),
                ("订单号", order),
                ("检索参考号", reference),
                ("状态", status),
                ("发票号码", invoice),
                ("交易金额", "1000.00"),
                ("交易日期", "20260914"),
            ]],
            None,
        );
    }
    let originals: Vec<_> = std::fs::read_dir(&input)
        .unwrap()
        .map(|entry| {
            let path = entry.unwrap().path();
            let bytes = std::fs::read(&path).unwrap();
            (path, bytes)
        })
        .collect();
    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    assert!(
        result.status.success(),
        "{}\n{}",
        String::from_utf8_lossy(&result.stdout),
        String::from_utf8_lossy(&result.stderr)
    );
    let cleaned = root.join("国补明细");
    assert_eq!(
        std::fs::read_dir(&cleaned)
            .unwrap()
            .filter(|entry| entry
                .as_ref()
                .unwrap()
                .path()
                .extension()
                .is_some_and(|ext| ext == "xlsx"))
            .count(),
        8
    );
    assert_eq!(
        field(&cleaned.join("已上传家电电脑.xlsx"), 0, 1, "状态"),
        "已回款"
    );
    assert_eq!(
        field(&cleaned.join("已上传家电电脑.xlsx"), 0, 1, "补贴金额"),
        Data::Float(150.0)
    );
    assert_eq!(
        field(&cleaned.join("已上传数码.xlsx"), 0, 1, "状态"),
        "审核终止"
    );
    assert_eq!(
        field(&cleaned.join("销售用券情况统计.xlsx"), 0, 1, "数电发票号码"),
        "123"
    );
    assert_eq!(
        field(&cleaned.join("销售用券情况统计.xlsx"), 0, 1, "备注"),
        "已回款"
    );
    assert_eq!(
        field(&cleaned.join("销售用券情况统计.xlsx"), 0, 2, "备注"),
        "退货-退单"
    );
    let reports = root.join("国补报表");
    assert_eq!(std::fs::read_dir(&reports).unwrap().count(), 4);
    for (name, order) in [("家电台账", "order-a"), ("数码台账", "other")] {
        let mut book = open_workbook_auto(reports.join(format!("{name}.xlsx"))).unwrap();
        assert_eq!(book.sheet_names(), [name]);
        let range = book.worksheet_range(name).unwrap();
        let rows: Vec<_> = range.rows().collect();
        assert_eq!(rows.len(), 3, "{name}: 标题、表头及1条本店记录");
        assert_eq!(rows[1].len(), 26);
        let col = |field: &str| rows[1].iter().position(|cell| cell == field).unwrap();
        // 夹具源表无“序号”列：台账序号留空，不补号（报表规则 §6.1）。
        assert_eq!(rows[2][col("序号")], calamine::Data::Empty);
        assert_eq!(rows[2][col("商户订单号")], order);
    }
    assert_eq!(
        open_workbook_auto(reports.join("国补上传情况汇总.xlsx"))
            .unwrap()
            .sheet_names()
            .len(),
        6
    );
    let finance = reports.join("26年国补门店财务统筹表.xlsx");
    assert_eq!(open_workbook_auto(&finance).unwrap().sheet_names().len(), 4);
    assert_eq!(field(&finance, 0, 1, "状态"), "已回款");
    assert_eq!(field(&finance, 0, 1, "发票号"), "123");
    assert_eq!(field(&finance, 0, 1, "品牌"), "海尔");
    assert_eq!(field(&finance, 0, 1, "交易金额"), Data::Float(1000.0));
    for (path, bytes) in originals {
        assert_eq!(std::fs::read(path).unwrap(), bytes);
    }

    // 收款单源文件缺失时，销售用券清洗失败，不重写依赖明细的两份工作簿。
    let receipts = input.join("收款单统计.xlsx");
    std::fs::rename(&receipts, receipts.with_extension("bak")).unwrap();
    let coupons = cleaned.join("销售用券情况统计.xlsx");
    let old_coupons = std::fs::read(&coupons).unwrap();
    let summary = reports.join("国补上传情况汇总.xlsx");
    let old_summary = std::fs::read(&summary).unwrap();
    let old_finance = std::fs::read(&finance).unwrap();
    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(!result.status.success(), "{log}");
    assert!(log.contains("[销售用券情况统计] 处理失败"), "{log}");
    assert!(
        log.contains("[国补上传情况汇总] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    assert!(
        log.contains("[26年国补门店财务统筹表] 清洗未全部成功，保留已有报表。"),
        "{log}"
    );
    assert_eq!(std::fs::read(coupons).unwrap(), old_coupons);
    assert_eq!(std::fs::read(&summary).unwrap(), old_summary);
    assert_eq!(std::fs::read(&finance).unwrap(), old_finance);
    std::fs::remove_dir_all(root).unwrap();
}

#[test]
fn cli_warns_on_duplicate_invoice_keys_and_only_the_ledgers_fail() {
    let root = unique_temp_path("conflict");
    let input = root.join("raw");
    std::fs::create_dir_all(&input).unwrap();
    // Two conflicting invoice records with the same number but differing product names
    export(
        &input,
        "发票_20260914.xlsx",
        headers::INVOICE,
        5,
        "发票",
        &[
            &[
                ("开票时间", "2026-09-14 10:00:00"),
                ("开票类型", "蓝票"),
                ("数电发票号码", "123"),
                ("主要商品名称", "海尔洗衣机"),
                ("备注信息", "销售日期2026-09-14 单据号ZFFX000001"),
                ("开票状态", "开票完成"),
            ],
            &[
                ("开票时间", "2026-09-14 10:05:00"),
                ("开票类型", "蓝票"),
                ("数电发票号码", "123"),
                ("主要商品名称", "美的空调"),
                ("备注信息", "销售日期2026-09-14 单据号ZFFX000001"),
                ("开票状态", "开票完成"),
            ],
        ],
        None,
    );
    export(
        &input,
        "收款单统计.xlsx",
        headers::RECEIPTS,
        1,
        "标题",
        &[&[
            ("日期", "2026-09-14"),
            ("单据号", "收款ZFFX000002"),
            ("销售类别", "退货"),
        ]],
        Some("合计"),
    );
    export(
        &input,
        "销售用券情况统计.xlsx",
        headers::COUPONS,
        1,
        "销售用券情况统计",
        &[
            &[
                ("单据号", "收款ZFFX000001"),
                ("单据日期", "2026-09-14"),
                ("商品名称", "海尔洗衣机"),
                ("品牌", "海尔"),
                ("财务大类", "洗衣机"),
                ("明细摘要", "16867252734N"),
                ("合计", "150.00"),
            ],
            &[
                ("单据号", "收款ZFFX000002"),
                ("单据日期", "2026-09-14"),
                ("商品名称", "手机"),
                ("品牌", "华为"),
                ("财务大类", "新业务类"),
                ("合计", "-15.00"),
            ],
        ],
        Some("合计"),
    );
    export(
        &input,
        "89813015722APT1_MX_20260914101809_1.xlsx",
        UNIONPAY,
        1,
        "汇总",
        &[&[
            ("清算时间", "20260914"),
            ("交易时间", "2026-09-14 10:18:09"),
            ("交易类型", "消费"),
            ("交易金额", "1000.00"),
            ("检索号", "16867252734N"),
            ("商户号", "89813015722APT1"),
            ("商户订单号", "order-a"),
        ]],
        Some("请注意：D1手续费字段为预估数据仅供参考，实际以17：40分之后的D1划付数据为准。"),
    );
    for (name, header, merchant_field, time_field, merchant, order, subsidy) in [
        (
            "2026年家电类以旧换新补贴明细已经回款下发.xlsx",
            headers::REFUND,
            "核销商编",
            "交易完成时间",
            "89813015722APT1",
            "order-a",
            "150.00",
        ),
        (
            "2026年数码补贴明细已经回款下发.xlsx",
            headers::DIGITAL_REFUND,
            "商户编号",
            "提交时间",
            "89813014812B06R",
            "other",
            "10.00",
        ),
    ] {
        export(
            &input,
            name,
            header,
            0,
            "",
            &[&[
                ("拨付批次", "批次1"),
                (merchant_field, merchant),
                ("商户订单号", order),
                ("补贴金额", subsidy),
                (time_field, "2026-09-14 10:00:00"),
            ]],
            None,
        );
    }
    for (merchant, tail, uuid, order, reference, status, invoice) in [
        (
            "89813015722APT1",
            headers::APPLIANCE,
            "a",
            "order-a",
            "16867252734N",
            "待审核",
            "123",
        ),
        (
            "89813014812B06R",
            headers::DIGITAL,
            "d",
            "order-d",
            "digital-ref",
            "审核终止",
            "",
        ),
    ] {
        export(
            &input,
            &format!("MER_{merchant}_20260914101809_yjhx.xlsx"),
            &format!("{}|{tail}", headers::UPLOADED),
            1,
            "标题",
            &[&[
                ("实时清分UUID", uuid),
                ("商户号", merchant),
                ("订单号", order),
                ("检索参考号", reference),
                ("状态", status),
                ("发票号码", invoice),
                ("交易金额", "1000.00"),
                ("交易日期", "20260914"),
            ]],
            None,
        );
    }

    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    let stdout = String::from_utf8_lossy(&result.stdout);
    let stderr = String::from_utf8_lossy(&result.stderr);

    // 原有报表只告警；台账按唯一键使用数电发票号码，重复即失败，整体退出码为 1。
    assert_eq!(
        result.status.code(),
        Some(1),
        "stdout: {stdout}\nstderr: {stderr}"
    );
    assert!(
        stdout
            .contains("[家电台账] 报表失败：读取失败：发票数电发票号码重复，无法唯一补充台账：123"),
        "Appliance ledger should reject duplicate invoice numbers: {stdout}"
    );
    assert!(
        stdout
            .contains("[数码台账] 报表失败：读取失败：发票数电发票号码重复，无法唯一补充台账：123"),
        "Digital ledger should reject duplicate invoice numbers: {stdout}"
    );

    // Assert warnings are surfaced to CLI output with proper format
    assert!(
        stdout.contains("[国补上传情况汇总] 注意：发票商品名称索引：1 个键对应多条内容不同的记录，已按未命中处理（123）"),
        "Missing summary warning in stdout: {stdout}"
    );
    assert!(
        stdout.contains("[26年国补门店财务统筹表] 注意：发票明细索引：1 个键对应多条内容不同的记录，已按未命中处理（123）"),
        "Missing finance warning in stdout: {stdout}"
    );
    assert!(
        stdout.contains("[国补上传情况汇总] 报表成功。"),
        "Summary report should report success: {stdout}"
    );
    assert!(
        stdout.contains("[26年国补门店财务统筹表] 报表成功。"),
        "Finance report should report success: {stdout}"
    );

    let reports = root.join("国补报表");
    assert_eq!(std::fs::read_dir(&reports).unwrap().count(), 2);

    std::fs::remove_dir_all(root).unwrap();
}

#[test]
fn cli_ledger_keeps_records_when_headers_start_in_column_b() {
    let root = std::env::temp_dir().join(format!("ledger-offset-{}", std::process::id()));
    let input = root.join("raw");
    std::fs::create_dir_all(&input).unwrap();
    let mut book = Workbook::new();
    let sheet = book.add_worksheet();
    sheet.write_string(0, 1, "商户编号").unwrap();
    sheet.write_string(0, 2, "商户订单号").unwrap();
    sheet.write_string(1, 1, "89813014812B06R").unwrap();
    sheet.write_string(1, 2, "ORDER-1").unwrap();
    book.save(input.join("2026年数码补贴明细已经回款下发.xlsx"))
        .unwrap();
    export(
        &input,
        "发票_20261109.xlsx",
        headers::INVOICE,
        5,
        "",
        &[],
        None,
    );
    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    // 测试框架只在失败时显示该输出，后续任一断言失败都能看到 CLI 的 stderr。
    eprint!("{}", String::from_utf8_lossy(&result.stderr));
    // Other required sources are absent; the independent digital ledger must still publish.
    assert_eq!(result.status.code(), Some(1));
    let mut book = open_workbook_auto(root.join("国补报表/数码台账.xlsx")).unwrap();
    let range = book.worksheet_range_at(0).unwrap().unwrap();
    assert_eq!(range.height(), 3);
    assert!(
        range
            .rows()
            .nth(2)
            .unwrap()
            .iter()
            .any(|cell| cell == "ORDER-1")
    );
    std::fs::remove_dir_all(root).unwrap();
}

#[test]
fn cli_processes_optional_smart_home_end_to_end_and_isolates_corrupt_smart_home() {
    let root = unique_temp_path("full-smart-home");
    let input = root.join("raw");
    std::fs::create_dir_all(&input).unwrap();

    export(
        &input,
        "发票_20261228.xlsx",
        headers::INVOICE,
        5,
        "发票",
        &[
            &[
                ("开票时间", "2026-09-14 10:00:00"),
                ("开票类型", "蓝票"),
                ("数电发票号码", "INV-APP"),
                ("购方名称", "买方家电"),
                ("主要商品名称", "*厨卫*海尔智能吸油烟机"),
                ("合计含税金额", "1699.00"),
                ("备注信息", "销售日期2026-09-14 单据号ZFFX000001"),
                ("开票状态", "开票完成"),
            ],
            &[
                ("开票时间", "2026-11-07 11:00:00"),
                ("开票类型", "蓝票"),
                ("数电发票号码", "INV-DIG"),
                ("购方名称", "买方数码"),
                ("主要商品名称", "*耳机*OPPO耳机"),
                ("合计含税金额", "799.00"),
                ("备注信息", "销售日期2026-11-07 单据号ZFFX000002"),
                ("开票状态", "已红冲"),
            ],
        ],
        None,
    );
    export(
        &input,
        "收款单统计.xlsx",
        headers::RECEIPTS,
        1,
        "标题",
        &[],
        Some("合计"),
    );
    export(
        &input,
        "销售用券情况统计.xlsx",
        headers::COUPONS,
        1,
        "销售用券情况统计",
        &[
            &[
                ("单据号", "收款ZFFX000001"),
                ("单据日期", "2026-09-14"),
                ("商品名称", "海尔智能吸油烟机"),
                ("品牌", "海尔"),
                ("财务大类", "厨卫"),
                ("明细摘要", "19822239646N"),
                ("合计", "254.85"),
            ],
            &[
                ("单据号", "收款ZFFX000002"),
                ("单据日期", "2026-11-07"),
                ("商品名称", "OPPO耳机"),
                ("品牌", "OPPO"),
                ("财务大类", "数码"),
                ("明细摘要", "21486078166N"),
                ("合计", "119.85"),
            ],
        ],
        Some("合计"),
    );
    export(
        &input,
        "89813015722APT1_MX_20261228104516.xlsx",
        UNIONPAY,
        1,
        "汇总",
        &[&[
            ("清算时间", "20260914"),
            ("交易时间", "2026-09-14 10:18:09"),
            ("交易类型", "消费"),
            ("交易金额", "1699.00"),
            ("检索号", "19822239646N"),
            ("商户号", "89813015722APT1"),
            ("商户订单号", "ORD-SH-APP"),
        ]],
        Some("请注意：D1手续费字段为预估数据仅供参考，实际以17：40分之后的D1划付数据为准。"),
    );
    export(
        &input,
        "89813014812B06R_MX_20261228103607.xlsx",
        UNIONPAY,
        1,
        "汇总",
        &[&[
            ("清算时间", "20261107"),
            ("交易时间", "2026-11-07 11:37:54"),
            ("交易类型", "消费"),
            ("交易金额", "799.00"),
            ("检索号", "21486078166N"),
            ("商户号", "89813014812B06R"),
            ("商户订单号", "ORD-SH-DIG"),
        ]],
        Some("请注意：D1手续费字段为预估数据仅供参考，实际以17：40分之后的D1划付数据为准。"),
    );
    export(
        &input,
        "2026年以旧换新补贴明细.xlsx",
        headers::REFUND,
        0,
        "",
        &[&[
            ("拨付批次", "家电批次1"),
            ("核销商编", "89813015722APT1"),
            ("商户订单号", "ORD-MAIN-APP"),
            ("补贴金额", "100.00"),
            ("交易完成时间", "2026-09-14 10:00:00"),
        ]],
        None,
    );
    export(
        &input,
        "2026年数码补贴明细.xlsx",
        headers::DIGITAL_REFUND,
        0,
        "",
        &[&[
            ("拨付批次", "数码批次1"),
            ("商户编号", "89813014812B06R"),
            ("商户订单号", "ORD-MAIN-DIG"),
            ("补贴金额", "50.00"),
            ("提交时间", "2026-11-07 10:00:00"),
        ]],
        None,
    );
    // 可选 2026智能家居.xlsx：含家电正常行 + 家电负金额（标粉异常）+ 数码正常行 + 他店行。
    export(
        &input,
        "2026智能家居.xlsx",
        headers::DIGITAL_REFUND,
        0,
        "",
        &[
            &[
                ("拨付批次", "智能家居第一批"),
                ("提交时间", "2026-09-29 17:06:14"),
                ("商户订单号", "ORD-SH-APP"),
                ("参考号", "19822239646N"),
                ("销售企业名称", "北国商城"),
                ("商户编号", "89813015722APT1"),
                ("核销日期", "20260914"),
                ("商品编码", "6937241126982"),
                ("销售金额", "1699.00"),
                ("补贴金额", "254.85"),
                ("补贴比例/补贴限额", "0.15"),
                ("SN码", "SN-APP"),
                ("所在地区", "智能家居-石家庄"),
                ("类别", "JZ79-智能吸油烟机"),
                ("商品名称", "海尔智能吸油烟机"),
                ("发票号码", "INV-APP"),
                ("ID", "ID-APP"),
            ],
            &[
                ("拨付批次", "智能家居第一批"),
                ("提交时间", "2026-09-29 17:06:20"),
                ("商户订单号", "ORD-SH-NEG"),
                ("参考号", "19822239999N"),
                ("销售企业名称", "北国商城"),
                ("商户编号", "89813015722APT1"),
                ("核销日期", "20260914"),
                ("商品编码", "6937241126982"),
                ("销售金额", "-100.00"),
                ("补贴金额", "-15.00"),
                ("补贴比例/补贴限额", "0.15"),
                ("SN码", "SN-NEG"),
                ("所在地区", "智能家居-石家庄"),
                ("类别", "JZ79-智能吸油烟机"),
                ("商品名称", "海尔智能吸油烟机"),
                ("发票号码", "INV-APP"),
                ("ID", "ID-NEG"),
            ],
            &[
                ("拨付批次", "智能家居第一批"),
                ("提交时间", "2026-11-13 14:46:26"),
                ("商户订单号", "ORD-SH-DIG"),
                ("参考号", "21486078166N"),
                ("销售企业名称", "北国商城"),
                ("商户编号", "89813014812B06R"),
                ("核销日期", "20261107"),
                ("商品编码", "6932169398459"),
                ("销售金额", "799.00"),
                ("补贴金额", "119.85"),
                ("补贴比例/补贴限额", "0.15"),
                ("SN码", "SN-DIG"),
                ("所在地区", "智能家居-石家庄"),
                ("类别", "JZ33-智能耳机"),
                ("商品名称", "OPPO耳机"),
                ("发票号码", "INV-DIG"),
                ("ID", "ID-DIG"),
            ],
            &[
                ("拨付批次", "智能家居第一批"),
                ("商户订单号", "ORD-OTHER"),
                ("参考号", "99999999999N"),
                ("销售企业名称", "北国商城"),
                ("商户编号", "89813015722APU8"),
                ("商品编码", "C-OTHER"),
                ("销售金额", "100.00"),
                ("补贴金额", "15.00"),
                ("SN码", "SN-O"),
                ("所在地区", "石家庄"),
                ("类别", "JZ79-烟机"),
                ("商品名称", "他店"),
                ("发票号码", "INV-O"),
            ],
        ],
        None,
    );
    for (merchant, tail, uuid, order, reference, invoice, amt) in [
        (
            "89813015722APT1",
            headers::APPLIANCE,
            "u-app",
            "ORD-SH-APP",
            "19822239646N",
            "INV-APP",
            "1699.00",
        ),
        (
            "89813014812B06R",
            headers::DIGITAL,
            "u-dig",
            "ORD-SH-DIG",
            "21486078166N",
            "INV-DIG",
            "799.00",
        ),
    ] {
        export(
            &input,
            &format!("MER_{merchant}_20261228_yjhx.xlsx"),
            &format!("{}|{tail}", headers::UPLOADED),
            1,
            "标题",
            &[&[
                ("实时清分UUID", uuid),
                ("商户号", merchant),
                ("订单号", order),
                ("检索参考号", reference),
                ("状态", "审核通过"),
                ("发票号码", invoice),
                ("交易金额", amt),
                ("交易日期", "20260914"),
            ]],
            None,
        );
    }

    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(
        result.status.success(),
        "{log}\n{}",
        String::from_utf8_lossy(&result.stderr)
    );
    assert!(log.contains("共 9 项，成功 9，失败 0"), "{log}");

    let cleaned = root.join("国补明细");
    let reports = root.join("国补报表");
    assert_eq!(
        std::fs::read_dir(&cleaned)
            .unwrap()
            .filter(|e| e
                .as_ref()
                .unwrap()
                .path()
                .extension()
                .is_some_and(|x| x == "xlsx"))
            .count(),
        9
    );
    assert_eq!(std::fs::read_dir(&reports).unwrap().count(), 5);

    // 清洗结果：两类已上传均命中智能家居回款，销售用券备注为已回款。
    assert_eq!(
        field(&cleaned.join("已上传家电电脑.xlsx"), 0, 1, "状态"),
        "已回款"
    );
    assert_eq!(
        field(&cleaned.join("已上传家电电脑.xlsx"), 0, 1, "补贴金额"),
        Data::Float(254.85)
    );
    assert_eq!(
        field(&cleaned.join("已上传数码.xlsx"), 0, 1, "状态"),
        "已回款"
    );
    assert_eq!(
        field(&cleaned.join("已上传数码.xlsx"), 0, 1, "补贴金额"),
        Data::Float(119.85)
    );
    assert_eq!(
        field(&cleaned.join("销售用券情况统计.xlsx"), 0, 1, "备注"),
        "已回款"
    );
    assert_eq!(
        field(&cleaned.join("销售用券情况统计.xlsx"), 0, 2, "备注"),
        "已回款"
    );

    // 汇总工作簿“异常回款明细”包含第 3 区块“智能家居异常回款明细”及负金额异常行。
    let mut wb1 = open_workbook_auto(reports.join("国补上传情况汇总.xlsx")).unwrap();
    let anom = wb1.worksheet_range("异常回款明细").unwrap();
    assert!(
        anom.rows()
            .any(|row| row[0] == Data::String("智能家居异常回款明细".into()))
    );
    assert!(
        anom.rows()
            .any(|row| row.iter().any(|cell| cell == "19822239999N"))
    );

    // 财务统筹表“2.门店累计回款表”追加智能家居 3 条本店记录（总 1 表头 + 1 家电 + 1 数码 + 3 智能家居）。
    let finance = reports.join("26年国补门店财务统筹表.xlsx");
    let mut wb2 = open_workbook_auto(&finance).unwrap();
    let refund_sheet = wb2
        .worksheet_range("2.门店累计回款表（事业部财务下发，门店筛选自己的）")
        .unwrap();
    assert_eq!(refund_sheet.height(), 6);
    assert_eq!(field(&finance, 0, 1, "状态"), "已回款");
    assert_eq!(field(&finance, 0, 2, "状态"), "已回款");

    // 独立台账 智能家居台账.xlsx 含两个工作表。
    let sh_ledger = reports.join("智能家居台账.xlsx");
    let mut sh_book = open_workbook_auto(&sh_ledger).unwrap();
    assert_eq!(
        sh_book.sheet_names(),
        ["智能家居家电台账", "智能家居数码台账"]
    );
    assert_eq!(
        sh_book
            .worksheet_range("智能家居家电台账")
            .unwrap()
            .height(),
        4
    );
    assert_eq!(
        sh_book
            .worksheet_range("智能家居数码台账")
            .unwrap()
            .height(),
        3
    );

    // 破坏 2026智能家居.xlsx：智能家居清洗、两类已上传、智能家居台账失败并保留旧文件，家电/数码台账仍独立成功。
    let old_sh_clean = std::fs::read(cleaned.join("回款明细智能家居.xlsx")).unwrap();
    let old_summary = std::fs::read(reports.join("国补上传情况汇总.xlsx")).unwrap();
    let old_finance = std::fs::read(&finance).unwrap();
    let old_sh_ledger = std::fs::read(&sh_ledger).unwrap();
    export(&input, "2026智能家居.xlsx", "拨付批次", 0, "", &[], None);
    let result = run_cli_process(None, format!("{}\n", input.display()).as_bytes());
    let log = String::from_utf8_lossy(&result.stdout);
    assert!(!result.status.success(), "{log}");
    assert!(log.contains("[智能家居回款明细] 处理失败"), "{log}");
    assert!(log.contains("[智能家居台账] 报表失败"), "{log}");
    assert!(log.contains("[家电台账] 报表成功。"), "{log}");
    assert!(log.contains("[数码台账] 报表成功。"), "{log}");
    assert_eq!(
        std::fs::read(cleaned.join("回款明细智能家居.xlsx")).unwrap(),
        old_sh_clean
    );
    assert_eq!(
        std::fs::read(reports.join("国补上传情况汇总.xlsx")).unwrap(),
        old_summary
    );
    assert_eq!(std::fs::read(&finance).unwrap(), old_finance);
    assert_eq!(std::fs::read(&sh_ledger).unwrap(), old_sh_ledger);

    std::fs::remove_dir_all(root).unwrap();
}
