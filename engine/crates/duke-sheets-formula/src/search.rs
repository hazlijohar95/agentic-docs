//! Finding a value in a row or column, for MATCH, XMATCH, XLOOKUP, VLOOKUP and HLOOKUP.

use std::cmp::Ordering;
use std::sync::Arc;

use crate::array::View;
use crate::eval_cache::{LookupIndex, LookupSourceKey};
use crate::evaluator::{EvaluationContext, FormulaValue, RangeSource};
use crate::functions::criteria::Pattern;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Mode {
    Exact,
    Wildcard,
    /// Exact, otherwise the largest value below it; order doesn't matter.
    NextSmaller,
    /// Exact, otherwise the smallest value above it; order doesn't matter.
    NextLarger,
    /// Last value not above it, in ascending data.
    Ascending,
    /// Last value not below it, in descending data.
    Descending,
}

/// Lookups never convert between text and numbers, and skip blanks and errors.
fn compare(a: &FormulaValue, b: &FormulaValue) -> Option<Ordering> {
    match (a, b) {
        (FormulaValue::Number(a), FormulaValue::Number(b)) => a.partial_cmp(b),
        (FormulaValue::String(a), FormulaValue::String(b)) => Some(compare_text(a, b)),
        (FormulaValue::Boolean(a), FormulaValue::Boolean(b)) => Some(a.cmp(b)),
        _ => None,
    }
}

/// The order Excel sorts in: numbers, text, FALSE, TRUE, errors. Blanks go last
/// whichever way the rest is sorted.
pub(crate) fn sort_order(a: &FormulaValue, b: &FormulaValue, descending: bool) -> Ordering {
    let rank = |value: &FormulaValue| match value {
        FormulaValue::Number(_) => 0,
        FormulaValue::String(_) => 1,
        FormulaValue::Boolean(_) => 2,
        FormulaValue::Empty => 4,
        _ => 3,
    };
    if rank(a) == 4 || rank(b) == 4 {
        return rank(a).cmp(&rank(b));
    }
    let order = rank(a).cmp(&rank(b)).then_with(|| match (a, b) {
        (FormulaValue::Number(a), FormulaValue::Number(b)) => a.total_cmp(b),
        _ => compare(a, b).unwrap_or(Ordering::Equal),
    });
    if descending {
        order.reverse()
    } else {
        order
    }
}

/// Case-insensitive comparison that copies text only when it isn't ASCII.
pub(crate) fn compare_text(a: &str, b: &str) -> Ordering {
    if a.is_ascii() && b.is_ascii() {
        let lower = |byte: u8| byte.to_ascii_lowercase();
        return a.bytes().map(lower).cmp(b.bytes().map(lower));
    }
    a.to_lowercase().cmp(&b.to_lowercase())
}

/// Position of `wanted` in `values`, a single row or column.
pub(crate) fn find(
    wanted: &FormulaValue,
    values: &View,
    mode: Mode,
    last_first: bool,
) -> Option<usize> {
    let vertical = values.cols == 1;
    let len = if vertical {
        values.stored().0
    } else {
        values.stored().1
    };
    let at = |index: usize| {
        if vertical {
            values.at(index, 0)
        } else {
            values.at(0, index)
        }
    };
    let scan = |test: &dyn Fn(&FormulaValue) -> bool| {
        if last_first {
            (0..len).rev().find(|&index| test(at(index)))
        } else {
            (0..len).find(|&index| test(at(index)))
        }
    };
    let blank_as_zero = FormulaValue::Number(0.0);
    let wanted = if matches!(wanted, FormulaValue::Empty) {
        &blank_as_zero
    } else {
        wanted
    };
    let exact = |value: &FormulaValue| compare(value, wanted) == Some(Ordering::Equal);
    let nearest = |side: Ordering| {
        let mut best: Option<usize> = None;
        for index in 0..len {
            if compare(at(index), wanted) == Some(side)
                && best.is_none_or(|best| compare(at(index), at(best)) == Some(side.reverse()))
            {
                best = Some(index);
            }
        }
        best
    };
    match mode {
        Mode::Exact => scan(&exact),
        Mode::Wildcard => match wanted {
            FormulaValue::String(text) => {
                let pattern = Pattern::new(text);
                scan(&|value| matches!(value, FormulaValue::String(text) if pattern.matches(text)))
            }
            _ => scan(&exact),
        },
        Mode::NextSmaller => scan(&exact).or_else(|| nearest(Ordering::Less)),
        Mode::NextLarger => scan(&exact).or_else(|| nearest(Ordering::Greater)),
        Mode::Ascending => last_not_above(len, at, wanted),
        // Excel reads down from the top here, and stops at the first smaller value.
        Mode::Descending => {
            let mut best = None;
            for index in 0..len {
                match compare(at(index), wanted) {
                    Some(Ordering::Less) => break,
                    Some(_) => best = Some(index),
                    None => {}
                }
            }
            best
        }
    }
}

/// Binary search for the last value that isn't above `wanted`.
fn last_not_above<'a>(
    len: usize,
    at: impl Fn(usize) -> &'a FormulaValue,
    wanted: &FormulaValue,
) -> Option<usize> {
    let (mut low, mut high, mut best) = (0, len, None);
    while low < high {
        let middle = low + (high - low) / 2;
        // Values of another type don't take part, so step over them.
        match (middle..high).find_map(|index| Some((index, compare(at(index), wanted)?))) {
            Some((index, order)) if order != Ordering::Greater => {
                best = Some(index);
                low = index + 1;
            }
            _ => high = middle,
        }
    }
    best
}

/// Position of an exact match in a referenced row or column. The first search builds
/// a hash index that later formulas in the same calculation reuse.
pub(crate) fn find_in_reference(
    wanted: &FormulaValue,
    source: &RangeSource,
    ctx: &EvaluationContext,
) -> Option<usize> {
    let sheet = ctx.workbook?.worksheet(source.sheet)?;
    let zero = FormulaValue::Number(0.0);
    let wanted = if matches!(wanted, FormulaValue::Empty) {
        &zero
    } else {
        wanted
    };
    let (rows, cols) = sheet.value_extent();
    let (key, len) = if source.start_col == source.end_col {
        let key = LookupSourceKey::Column {
            sheet: source.sheet,
            row_start: source.start_row,
            row_end: source.end_row,
            col: source.start_col,
        };
        (
            key,
            (source.end_row + 1)
                .min(rows)
                .saturating_sub(source.start_row),
        )
    } else {
        let key = LookupSourceKey::Row {
            sheet: source.sheet,
            row: source.start_row,
            col_start: source.start_col,
            col_end: source.end_col,
        };
        (
            key,
            u32::from(
                (source.end_col + 1)
                    .min(cols)
                    .saturating_sub(source.start_col),
            ),
        )
    };
    let vertical = matches!(key, LookupSourceKey::Column { .. });
    let values = (0..len).map(|offset| {
        if vertical {
            sheet.get_value_at_ref(source.start_row + offset, source.start_col)
        } else {
            sheet.get_value_at_ref(source.start_row, source.start_col + offset as u16)
        }
    });
    let Some(cache) = ctx.eval_cache else {
        return LookupIndex::build_from_cell_refs(values).find(wanted);
    };
    if let Some(index) = cache.source_lookup_indexes.get(&key) {
        return index.find(wanted);
    }
    let index = Arc::new(LookupIndex::build_from_cell_refs(values));
    let position = index.find(wanted);
    cache.source_lookup_indexes.insert(key, index);
    position
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::array::Grid;

    fn column(values: &[Option<f64>]) -> FormulaValue {
        FormulaValue::Array {
            data: Grid::from(
                values
                    .iter()
                    .map(|value| vec![value.map_or(FormulaValue::Empty, FormulaValue::Number)])
                    .collect::<Vec<_>>(),
            ),
            source: None,
        }
    }

    #[test]
    fn sorted_search_skips_blanks_and_returns_the_last_equal_value() {
        let values = column(&[
            Some(1.0),
            None,
            Some(3.0),
            Some(3.0),
            None,
            Some(7.0),
            None,
            None,
        ]);
        let find = |wanted: f64| {
            find(
                &FormulaValue::Number(wanted),
                &View::new(&values),
                Mode::Ascending,
                false,
            )
        };
        assert_eq!(find(0.5), None);
        assert_eq!(find(1.0), Some(0));
        assert_eq!(find(2.0), Some(0));
        assert_eq!(find(3.0), Some(3));
        assert_eq!(find(6.9), Some(3));
        assert_eq!(find(100.0), Some(5));
    }

    #[test]
    fn nearest_search_needs_no_order() {
        let values = column(&[Some(9.0), Some(2.0), Some(5.0)]);
        let find = |mode| find(&FormulaValue::Number(4.0), &View::new(&values), mode, false);
        assert_eq!(find(Mode::NextSmaller), Some(1));
        assert_eq!(find(Mode::NextLarger), Some(2));
        assert_eq!(find(Mode::Exact), None);
    }
}
