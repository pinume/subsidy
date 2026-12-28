use std::cmp::Ordering;
use std::collections::HashMap;
use std::collections::hash_map::Entry;
use std::hash::Hash;

/// 清洗保留重复导出（如审核失败后重新提交）：同一非空键只保留时间最新的项，最新时间相同的项都保留，
/// 由调用方按各自规则判定歧义或冲突；没有时间视为最旧；`key` 返回 `None`（空键）的项全部保留。
/// 清洗（第10.12.2节）与报表（第4.1.1节、财务统筹表）共用此规则。按原顺序返回。
pub fn latest_by_key<'a, T, K, Tm>(
    items: &'a [T],
    key: impl Fn(&'a T) -> Option<K>,
    time: impl Fn(&'a T) -> Option<Tm>,
) -> Vec<&'a T>
where
    K: Eq + Hash,
    Tm: Ord,
{
    let mut keep = vec![false; items.len()];
    // 记录每个键当前的最新时间、首个胜出下标，以及并列时的额外下标（无并列不分配 Vec）。
    let mut latest: HashMap<K, (Option<Tm>, usize, Vec<usize>)> = HashMap::new();
    for (index, item) in items.iter().enumerate() {
        let Some(k) = key(item) else {
            keep[index] = true;
            continue;
        };
        let candidate = time(item);
        match latest.entry(k) {
            Entry::Vacant(entry) => {
                keep[index] = true;
                entry.insert((candidate, index, Vec::new()));
            }
            Entry::Occupied(mut entry) => {
                let (current, first, extra) = entry.get_mut();
                match candidate.cmp(current) {
                    Ordering::Greater => {
                        keep[*first] = false;
                        for old in extra.drain(..) {
                            keep[old] = false;
                        }
                        *current = candidate;
                        *first = index;
                        keep[index] = true;
                    }
                    Ordering::Equal => {
                        extra.push(index);
                        keep[index] = true;
                    }
                    Ordering::Less => {}
                }
            }
        }
    }
    items
        .iter()
        .zip(keep)
        .filter_map(|(item, kept)| kept.then_some(item))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_latest_per_key_ties_and_empty_keys_in_order() {
        // (键, 时间, 标记)
        let items = [
            (Some("A"), Some(1), "a-old"),
            (Some("A"), Some(2), "a-new"),
            (Some("B"), Some(1), "b-tie-1"),
            (Some("B"), Some(1), "b-tie-2"),
            (Some("C"), None, "c-untimed"),
            (Some("C"), Some(0), "c-timed"),
            (None, None, "no-key-1"),
            (None, Some(5), "no-key-2"),
        ];
        let kept: Vec<_> = latest_by_key(&items, |item| item.0, |item| item.1)
            .into_iter()
            .map(|item| item.2)
            .collect();
        assert_eq!(
            kept,
            [
                "a-new", "b-tie-1", "b-tie-2", "c-timed", "no-key-1", "no-key-2"
            ]
        );
    }
}
