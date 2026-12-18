use std::collections::HashSet;
use std::ops::Deref;
use std::sync::LazyLock;

use chrono::NaiveDate;
use regex::Regex;

/// 匹配单据号值对象，由 6 位日期前缀 `yymmdd` 与规范化的单据号组成。
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MatchDocNo(String);

impl MatchDocNo {
    /// 由日期与单据号构造（收款单第9.4节、销售用券第10.5节）：剥离“收款”前缀，空值返回 None。
    pub fn from_date_and_code(date: NaiveDate, raw_code: &str) -> Option<Self> {
        let stripped = strip_receipt_prefix(raw_code.trim());
        if stripped.is_empty() {
            return None;
        }
        Some(Self(format!("{}{}", date.format("%y%m%d"), stripped)))
    }

    /// 从备注文本中按标准格式提取唯一的销售日期与 10 位单据号，生成匹配单据号；
    /// 不做错误修正，任一字段未命中、格式不符或存在歧义时返回`None`。
    pub fn from_remark(remark: &str) -> Option<Self> {
        let dates_found: HashSet<NaiveDate> = date_label_regex()
            .captures_iter(remark)
            .filter(|caps| {
                let matched = caps.get(0).unwrap();
                matched.as_str().ends_with('日')
                    || !remark[matched.end()..].starts_with(|c: char| c.is_ascii_digit())
            })
            .filter_map(|caps| {
                let (y, m, d) = [1, 4, 7, 10]
                    .into_iter()
                    .find_map(|i| Some((caps.get(i)?, caps.get(i + 1)?, caps.get(i + 2)?)))?;
                parse_labeled_date(y.as_str(), m.as_str(), d.as_str())
            })
            .collect();
        if dates_found.len() != 1 {
            return None;
        }
        let date = *dates_found.iter().next().unwrap();

        let stripped_doc_nos: HashSet<&str> = doc_no_label_regex()
            .captures_iter(remark)
            .map(|caps| strip_receipt_prefix(caps.get(1).unwrap().as_str()))
            .collect();
        if stripped_doc_nos.len() != 1 {
            return None;
        }
        let stripped = *stripped_doc_nos.iter().next().unwrap();
        if stripped.len() != 10 {
            return None;
        }
        Some(Self(format!("{}{}", date.format("%y%m%d"), stripped)))
    }

    pub fn into_string(self) -> String {
        self.0
    }
}

fn date_label_regex() -> &'static Regex {
    static RE: LazyLock<Regex> = LazyLock::new(|| {
        Regex::new(concat!(
            r"(?:销售日期|购机日期)[：:、\s]*",
            r"(?:",
            r"([0-9]{4})-([0-9]{1,2})-([0-9]{1,2})",
            r"|([0-9]{4})/([0-9]{1,2})/([0-9]{1,2})",
            r"|([0-9]{4})\.([0-9]{1,2})\.([0-9]{1,2})",
            r"|([0-9]{4})年([0-9]{1,2})月([0-9]{1,2})日?",
            r")",
        ))
        .unwrap()
    });
    &RE
}

fn doc_no_label_regex() -> &'static Regex {
    static RE: LazyLock<Regex> = LazyLock::new(|| {
        Regex::new(r"(?:单据号收款号|单据号收款|单据收款号|单据号)[：:、\s]*((?:收款)?[A-Za-z]*[0-9][A-Za-z0-9]*)").unwrap()
    });
    &RE
}

fn parse_labeled_date(year: &str, month: &str, day: &str) -> Option<NaiveDate> {
    NaiveDate::from_ymd_opt(year.parse().ok()?, month.parse().ok()?, day.parse().ok()?)
}

impl Deref for MatchDocNo {
    type Target = str;
    fn deref(&self) -> &Self::Target {
        &self.0
    }
}

/// 删除开头的"收款"二字；没有该前缀时直接返回原值。
fn strip_receipt_prefix(value: &str) -> &str {
    value.strip_prefix("收款").unwrap_or(value)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn strips_receipt_prefix_when_present() {
        assert_eq!(strip_receipt_prefix("收款ZFFX000003"), "ZFFX000003");
    }

    #[test]
    fn keeps_value_without_prefix() {
        assert_eq!(strip_receipt_prefix("ZFFX000003"), "ZFFX000003");
    }

    #[test]
    fn constructs_match_doc_no_from_date_and_code() {
        let date = NaiveDate::from_ymd_opt(2026, 1, 1).unwrap();
        let doc = MatchDocNo::from_date_and_code(date, "收款ZFFX000003").unwrap();
        assert_eq!(&*doc, "260101ZFFX000003");

        // 收款单第9.4节与销售用券第10.5节：保留原始单据号除“收款”前缀外的原值，不进行 11 位去零
        let doc11 = MatchDocNo::from_date_and_code(date, "收款0023000002").unwrap();
        assert_eq!(&*doc11, "2601010023000002");

        // 空单据号返回 None
        assert!(MatchDocNo::from_date_and_code(date, "").is_none());
    }

    #[test]
    fn parses_match_doc_no_from_remark() {
        assert_eq!(
            MatchDocNo::from_remark("销售日期:2026-07-28 单据号:收款ZEXQ000062").as_deref(),
            Some("260728ZEXQ000062")
        );
        assert_eq!(
            MatchDocNo::from_remark("购机日期：2026/8/9 单据收款号：ZHLT000524").as_deref(),
            Some("260809ZHLT000524")
        );
        assert_eq!(
            MatchDocNo::from_remark("销售日期：2026.7.28 单据号：ZEXQ000062").as_deref(),
            Some("260728ZEXQ000062")
        );
        assert_eq!(
            MatchDocNo::from_remark("销售日期：2026年2月21日 单据号：ZEXQ000062").as_deref(),
            Some("260221ZEXQ000062")
        );
        // §3.4：不再对错误日期、两位年、混用分隔符或非 10 位单据号做修正，无法按标准格式提取则留空。
        for rejected in [
            "销售日期2026-26-29 单据号ZEXQ000062",
            "销售日期、2026-0101单据号收款号、ZFFX000004",
            "销售日期、202601-04单据号收款号、ZFEG000025",
            "销售日期：26.02.16、单据号：ZEXQ000062",
            "销售日期：2026-2月21日 单据号：ZEXQ000062",
            "销售日期：2026-07-281 单据号：ZEXQ000062",
            "购机日期：2026-8-9 单据收款号：ZHLT0000524",
            "销售日期：2026-07-28 单据号：ZFP300008",
            "销售日期：2026-07-28 单据号：ZABC12345678",
        ] {
            assert_eq!(MatchDocNo::from_remark(rejected), None, "{rejected}");
        }
        // “开具购物发票日期”不得被误当作销售/购机日期使用；缺少销售/购机日期时留空。
        assert_eq!(
            MatchDocNo::from_remark("开具购物发票日期：2026-07-28 单据号：ZEXQ000062"),
            None
        );
        assert_eq!(MatchDocNo::from_remark(""), None);
        assert_eq!(MatchDocNo::from_remark("红冲"), None);
        assert_eq!(
            MatchDocNo::from_remark("销售日期：2026-07-28 购机日期：2026-07-29 单据号：ZEXQ000062"),
            None
        );
        assert_eq!(
            MatchDocNo::from_remark("销售日期：2026-07-28 单据号：ZEXQ000062 单据号：ZEXQ000063"),
            None
        );
        assert_eq!(
            MatchDocNo::from_remark("销售日期：2026-07-28 销售日期：2026-07-28 单据号：ZEXQ000062")
                .as_deref(),
            Some("260728ZEXQ000062")
        );
        // 同一单据号分别带/不带“收款”前缀时视为同一单据号；3 位年份判定无效。
        assert_eq!(
            MatchDocNo::from_remark(
                "销售日期：2026-07-28 单据号：收款ZEXQ000062 单据号：ZEXQ000062"
            )
            .as_deref(),
            Some("260728ZEXQ000062")
        );
        assert_eq!(
            MatchDocNo::from_remark("销售日期：202-07-28 单据号：ZEXQ000062"),
            None
        );
    }
}
