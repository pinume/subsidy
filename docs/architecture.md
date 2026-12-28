# subsidy 项目架构

业务口径分别以[清洗规则](cleaning-rules.md)和[报表规则](reporting-rules.md)为准。

## 模块边界

| 模块 | 职责与边界 |
|---|---|
| `app/runner.rs` | 运行锁、8类必需及1类可选清洗调度、逐类发布调用与失败隔离 |
| `app/reports.rs` | 读取现有标准明细生成两份工作簿；隔离必出与可选台账及全部报表的生成与发布 |
| `jobs/` | 文件识别、结构校验、字段转换、匹配和填色；返回 `Table`，由调度器发布 |
| `model/`、`utils/` | 数据模型及共用转换规则，独立于任务和文件 I/O |
| `io/paths.rs` | 文件识别、输出目录和真实路径保护 |
| `io/xlsx_reader.rs` | 原始 XLSX/XLS 读取，保留单元格类型，以 `Range::start()` 换算 Excel 绝对坐标 |
| `io/xlsx_writer.rs` | 按列类型写单表 XLSX，业务填色优先于斑马纹 |
| `io/publisher.rs` | 结果发布的共同生命周期（`write_and_publish`）：同目录临时文件生成、写入、替换与清理；失败保留旧结果 |
| `reporting/data.rs`、`reader.rs` | 标准明细读取、表头与类型映射、商户号解析 |
| `reporting/summary_data.rs` | 汇总指标、品类品牌与收尾表、两表共用的上传分类、异常行索引 |
| `reporting/summary_wb.rs`、`finance_wb.rs` | 分别生成汇总和财务统筹工作簿 |
| `reporting/reconciler.rs`、`unique_index.rs` | 财务统筹对账匹配与业务键唯一性/冲突告警 |
| `reporting/ledger.rs` | 读取原始数据并生成家电、数码及可选智能家居台账 |
| `reporting/excel.rs`、`styles.rs` | 统一排版、类型写入与报表错误 |

## 规则所有者

- 单据号提取与歧义 → `MatchDocNo` (`src/utils/doc_no.rs`)
- 品牌、财务大类归并 → `ProductIdentity` (`src/utils/product.rs`)
- 金额舍入（逢五进一）→ `round_cents` (`src/utils/numbers.rs`)
- 重复导出取 `更新时间` 最新 → `latest_by_key` (`src/utils/latest.rs`)，清洗与报表共用
- 源表必需字段与同义列定位 → `required_columns` / `resolve_synonym_column` (`src/jobs/mod.rs`)
- 多候选与歧义判定 → `MultiValueIndex` / `PriorityOutcome` (`src/jobs/multi_value_index.rs`)
- 蓝票取号 (清洗 §10.10 及财务兜底) → `BlueInvoiceCandidates` (`src/jobs/invoice.rs`)
- 原始发票读取与商品前缀清洗（清洗与台账共用）→ `invoice::load_records` / `invoice::clean_product_name` (`src/jobs/invoice.rs`)
- 上传状态匹配 (§10.12.2) 与家电订单号补参考号（台账 §6.2.4）→ `UploadStatusIndex` / `uploaded::appliance_references_by_order` (`src/jobs/uploaded.rs`)
- 回款补贴匹配 → `RefundSubsidyIndex` (`src/jobs/refund.rs`)
- 回款源表读取（文件选择、同年份可选智能家居定位 `smart_home_source_file`、`汇总`排除、表头定位与去空白）→ `RefundJob::for_each_batch_sheet` / `BatchSheet` (`src/jobs/refund.rs`)，回款清洗与台账共用
- 回款源字段同义词 → `RefundJob::source_synonyms` (`src/jobs/refund.rs`)，按输出字段名查询，家电及智能家居家电台账复用
- 银联权威参考号 → `unionpay::authority_references`；收款单备注索引 → `receipts::remark_index`
- 销售用券参考号修正、备注级联、匹配统计 → `SalesCouponReconciler` (`src/jobs/coupons.rs`)
- 清洗中间表与索引的按需加载、缓存 → `PipelineContext` (`src/jobs/context.rs`)，索引构建由各业务模块负责；整表共享使用 `Job::run_shared`
- 财务统筹最终匹配 → `TransactionReconciler` (`src/reporting/reconciler.rs`)
- 报表业务键冲突与告警 → `UniqueIndex` (`src/reporting/unique_index.rs`)
- 已上传明细字段访问与去重（汇总按 UUID 和状态、财务统筹按参考号取最新候选）→ `UploadSheet` (`src/reporting/data.rs`)
- 品类品牌汇总与收尾表的上传分类 → `summaries` (`src/reporting/summary_data.rs`)
- 汇总指标、异常明细、国补收尾工作表 → `src/reporting/summary_data.rs`
- 工作表排版 → `ReportSheetBuilder`; 写出错误 → `ReportError` (`src/reporting/excel.rs`)

## 执行与共享

```text
源目录校验 → 国补明细/.combine.lock 文件锁
  → 按 registry 顺序清洗、校验、逐文件发布8类必出明细及同年份可选智能家居回款明细
  → 已执行清洗全部成功：加载6份必出共同明细（及本次产出的智能家居回款明细）→ 汇总工作簿
      → 复用共同明细，额外读取银联明细 → 财务统筹工作簿
    否则：保留这两份已有工作簿
  → 读取原始补贴明细及最新原始发票 → 家电台账、数码台账及可选智能家居台账（双工作表）
  → 逐文件发布、汇总退出状态、释放锁
```

- 清洗：`PipelineContext` 只缓存下游读取的表，通过 `Job::run_shared` / `Job::run_optional_shared` 共用 `Rc<Table>`。索引按需构建，表和索引仅缓存成功结果。各类输出由调度器发布。
- 汇总与财务统筹：仅在全部已执行清洗成功时生成，CLI 共享一次标准明细加载，汇总直接复用清洗阶段记录的 `AnomalyColors` 内存行号。任一清洗失败则保留这两份已有文件。共同输入失败影响两份工作簿，单份计算、写出或发布失败限于当前工作簿。
- 台账：`LedgerBatch` 优先复用清洗阶段已成功读取的原始回款本店批次快照与原始发票记录（对应清洗失败时自行读盘），并共用首次成功构建的发票索引与家电参考号索引。构建失败时，下一份台账重新尝试。本店筛选为零行时仍校验发票；无同年份 `yyyy智能家居` 时跳过 `智能家居台账.xlsx` 并清理已有旧文件。
- 回款：按工作表顺序读取和处理，遇到首个错误即返回。跳过名为「汇总」的表；XLSX 按需读取单元格区域，XLS 由 Calamine 打开工作簿时解析。

## Excel 边界

清洗后的 XLSX 是清洗与报表的边界（日期类型从文件读取）；异常底色行号在 CLI 运行时由 `AnomalyColors` 直接从清洗内存表记录，不再二次解压 XLSX 读取样式。原始表与标准明细使用不同读取器，分别维护各自的数据契约。

金额清洗与计算使用 `Decimal`；写入 XLSX 数值单元格时转为 `f64`，报表读取时用 `Decimal::from_f64` 转回。写出不因 `0.00` 显示格式而舍入。`from_f64` 约保留15位有效数字；`from_f64_retain` 会保留二进制尾差，影响零值判断、零分母比率和品类品牌汇总的零值留白，因此由 `clippy.toml` 禁用。真实 XLSX 往返契约由 `src/reporting/float_roundtrip_tests.rs` 验证。

## 运行与验证

运行入口与构建命令见 [README](../README.md)。有效路径去除首尾空白及成对引号，相对路径基于启动目录；无效输入重新提示，EOF 正常退出。全部成功（含已发布但有冲突告警）或 EOF 退出码为 `0`；清洗失败、报表失败或无法开始时为 `1`。

真实输出路径与源目录或彼此重叠时拒绝处理。运行期间持有 `国补明细/.combine.lock` 的文件锁，进程退出后锁文件保留。

每个结果先写同目录唯一临时文件，再用 rename 替换正式文件。失败保留该旧文件，清理守卫覆盖提前返回及 panic；清理失败报告原始错误和残留路径。各文件独立发布。
