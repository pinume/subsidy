# subsidy

Rust 国补数据处理工具：读取原始 Excel（`.xlsx` 和 `.xls`），完成8类必出及可选智能家居回款明细清洗，并生成上传汇总、门店财务统筹、家电台账、数码台账及可选智能家居台账。

## 开发

安装 Rustup 后，在项目根目录运行。

```bash
cargo run --locked
cargo build --release --locked
```

按提示输入原始文件夹路径。源文件只读。明细与报表分别写入其同级 `国补明细/`、`国补报表/`。输入文件契约见[清洗规则 §1.1](docs/cleaning-rules.md#11-输入与输出路径)。

首次克隆后执行 `git config core.hooksPath .githooks` 启用提交检查。开发约束、文档索引和检查命令见 [AGENTS.md](AGENTS.md)。
