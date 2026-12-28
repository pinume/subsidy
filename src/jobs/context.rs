use std::collections::{HashMap, HashSet};
use std::path::Path;
use std::rc::Rc;

use super::{Category, MultiValueIndex, invoice, receipts, refund, unionpay};
use crate::model::{ProcessError, Table};

/// 销售用券互斥的四类匹配结果（§10.12）。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[repr(usize)]
pub(crate) enum HitKind {
    Receipts = 0,
    Reference = 1,
    Invoice = 2,
    NotUploaded = 3,
}

/// 销售用券各阶段歧义分类（§10.12，不同阶段可重复计数）。
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
#[repr(usize)]
pub(crate) enum AmbiguityKind {
    Reference = 0,
    InvoiceNo = 1,
    Receipts = 2,
    UploadStatus = 3,
}

/// 命中分类互斥；不同阶段的歧义可重复计数。
#[derive(Default, Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) struct MatchStats {
    hits: [usize; 4],
    ambiguous: [usize; 4],
}

impl MatchStats {
    pub(crate) fn record_hit(&mut self, kind: HitKind) {
        self.hits[kind as usize] += 1;
    }

    pub(crate) fn ambiguous_counter(&mut self, kind: AmbiguityKind) -> &mut usize {
        &mut self.ambiguous[kind as usize]
    }

    pub(crate) fn total_hits(&self) -> usize {
        self.hits.iter().sum()
    }

    #[cfg(test)]
    pub(crate) fn hits(&self) -> [usize; 4] {
        self.hits
    }

    #[cfg(test)]
    pub(crate) fn ambiguous(&self) -> [usize; 4] {
        self.ambiguous
    }

    #[cfg(test)]
    pub(crate) fn ambiguous_count(&self, kind: AmbiguityKind) -> usize {
        self.ambiguous[kind as usize]
    }
}

#[derive(Default, Debug)]
pub struct PipelineContext {
    tables: HashMap<Category, Rc<Table>>,
    refund_sheets: HashMap<Category, Vec<refund::CachedBatchSheet>>,
    authority: Option<Rc<HashSet<String>>>,
    invoices: Option<Rc<MultiValueIndex>>,
    invoice_records: Option<Vec<invoice::InvoiceRecord>>,
    receipts: Option<Rc<MultiValueIndex>>,
    stats: Option<MatchStats>,
}

impl PipelineContext {
    pub fn new() -> Self {
        Self::default()
    }

    /// 已缓存时直接共享该表（不深拷贝），否则运行 `produce` 并缓存结果。
    pub(crate) fn cached_table(
        &mut self,
        category: Category,
        produce: impl FnOnce(&mut Self) -> Result<Table, ProcessError>,
    ) -> Result<Rc<Table>, ProcessError> {
        if let Some(cached) = self.tables.get(&category) {
            return Ok(Rc::clone(cached));
        }
        let table = Rc::new(produce(self)?);
        self.tables.insert(category, Rc::clone(&table));
        Ok(table)
    }

    pub(crate) fn authority(
        &mut self,
        input_dir: &Path,
    ) -> Result<Rc<HashSet<String>>, ProcessError> {
        if let Some(index) = &self.authority {
            return Ok(Rc::clone(index));
        }
        let records = unionpay::load_records(input_dir)?;
        let index = Rc::new(unionpay::authority_references(&records));
        self.authority = Some(Rc::clone(&index));
        Ok(index)
    }

    pub(crate) fn store_authority(&mut self, records: &[unionpay::UnionPayRecord]) {
        self.authority = Some(Rc::new(unionpay::authority_references(records)));
    }

    /// 按`匹配单据号`通过 `BlueInvoiceCandidates`（第 10.10 节）汇总蓝票数电发票号码索引；
    /// 歧义判定在 `SalesCouponReconciler::reconcile_record` 中复用 `resolve`（不得任选）。
    pub(crate) fn invoice_index(
        &mut self,
        input_dir: &Path,
    ) -> Result<Rc<MultiValueIndex>, ProcessError> {
        if let Some(index) = &self.invoices {
            return Ok(Rc::clone(index));
        }
        let records = invoice::load_records(input_dir)?;
        let index = Rc::new(invoice::document_index(&records));
        self.invoices = Some(Rc::clone(&index));
        Ok(index)
    }

    pub(crate) fn store_invoices(&mut self, records: Vec<invoice::InvoiceRecord>) {
        let index = Rc::new(invoice::document_index(&records));
        self.invoices = Some(index);
        self.invoice_records = Some(records);
    }

    pub(crate) fn invoice_records(&self) -> Option<&[invoice::InvoiceRecord]> {
        self.invoice_records.as_deref()
    }

    pub(crate) fn store_refund_sheets(
        &mut self,
        category: Category,
        sheets: Vec<refund::CachedBatchSheet>,
    ) {
        self.refund_sheets.insert(category, sheets);
    }

    pub(crate) fn refund_sheets(&self, category: Category) -> Option<&[refund::CachedBatchSheet]> {
        self.refund_sheets.get(&category).map(Vec::as_slice)
    }

    /// 收款单`备注`索引，构建规则见`receipts::remark_index`。
    pub(crate) fn receipts_index(
        &mut self,
        input_dir: &Path,
    ) -> Result<Rc<MultiValueIndex>, ProcessError> {
        if let Some(index) = &self.receipts {
            return Ok(Rc::clone(index));
        }
        let records = receipts::load_records(input_dir)?;
        let index = Rc::new(receipts::remark_index(&records));
        self.receipts = Some(Rc::clone(&index));
        Ok(index)
    }

    pub(crate) fn store_receipts(&mut self, records: &[receipts::ReceiptRecord]) {
        self.receipts = Some(Rc::new(receipts::remark_index(records)));
    }

    pub(crate) fn record_stats(&mut self, stats: MatchStats) {
        self.stats = Some(stats);
    }

    #[cfg(test)]
    pub(crate) fn stats(&self) -> Option<MatchStats> {
        self.stats
    }

    pub(crate) fn print_stats(&self) {
        if let Some(stats) = self.stats {
            println!(
                "匹配统计：收款单备注 {}，上传参考号 {}，上传发票号 {}，未上传 {}；合计 {}。",
                stats.hits[HitKind::Receipts as usize],
                stats.hits[HitKind::Reference as usize],
                stats.hits[HitKind::Invoice as usize],
                stats.hits[HitKind::NotUploaded as usize],
                stats.total_hits()
            );
            println!(
                "歧义记录：参考号提取 {}，发票号码 {}，收款单备注 {}，上传状态 {}（不同阶段可重复计数）。",
                stats.ambiguous[AmbiguityKind::Reference as usize],
                stats.ambiguous[AmbiguityKind::InvoiceNo as usize],
                stats.ambiguous[AmbiguityKind::Receipts as usize],
                stats.ambiguous[AmbiguityKind::UploadStatus as usize]
            );
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn sample_table() -> Table {
        Table {
            columns: vec![],
            rows: vec![crate::model::Row {
                values: vec![],
                fill: None,
            }],
        }
    }

    #[test]
    fn cached_table_runs_once_and_shares_without_cloning() {
        let mut ctx = PipelineContext::new();
        let first = ctx
            .cached_table(Category::RefundAppliance, |_| Ok(sample_table()))
            .unwrap();
        let second = ctx
            .cached_table(Category::RefundAppliance, |_| unreachable!("已缓存"))
            .unwrap();
        assert!(Rc::ptr_eq(&first, &second));
        assert_eq!(second.rows.len(), 1);
    }

    #[test]
    fn failed_production_is_not_cached() {
        let mut ctx = PipelineContext::new();
        let failed = ctx.cached_table(Category::Invoice, |_| {
            Err(ProcessError::Read("boom".into()))
        });
        assert!(failed.is_err());
        let retried = ctx.cached_table(Category::Invoice, |_| Ok(sample_table()));
        assert!(retried.is_ok());
    }
}
