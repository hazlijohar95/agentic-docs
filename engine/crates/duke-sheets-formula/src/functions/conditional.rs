//! SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS and MINIFS.
//!
//! All eight ask one question: which positions meet every criterion? Ledgers are
//! summed by thousands of formulas over the same columns, so an equality criterion
//! on a referenced range uses an index of that range, built once per calculation.

use std::sync::Arc;

use ahash::AHashMap;
use duke_sheets_core::CellError;

use super::criteria::{CriteriaMatcher, MatchKey};
use crate::array::View;
use crate::error::FormulaResult;
use crate::evaluator::{EvaluationContext, FormulaValue};

/// Below this many cells, reading them all is as fast as an index.
const INDEX_FROM: usize = 64;

/// Where each value of a range occurs, counted along its rows.
pub(crate) type CriteriaIndex = AHashMap<MatchKey, Arc<Vec<u32>>>;

#[derive(Clone, Copy)]
enum Summary {
    Sum,
    Count,
    Average,
    Max,
    Min,
}

pub fn fn_sumif(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(single(Summary::Sum, args, ctx))
}

pub fn fn_averageif(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(single(Summary::Average, args, ctx))
}

pub fn fn_countif(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    fn_countifs(args, ctx)
}

pub fn fn_countifs(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(args
        .first()
        .map_or(FormulaValue::Error(CellError::Value), |range| {
            summarise(Summary::Count, range, args, ctx)
        }))
}

pub fn fn_sumifs(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(multiple(Summary::Sum, args, ctx))
}

pub fn fn_averageifs(
    args: &[FormulaValue],
    ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    Ok(multiple(Summary::Average, args, ctx))
}

pub fn fn_maxifs(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(multiple(Summary::Max, args, ctx))
}

pub fn fn_minifs(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    Ok(multiple(Summary::Min, args, ctx))
}

/// `(range, criterion, [values])`
fn single(summary: Summary, args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaValue {
    match args {
        [range, _] => summarise(summary, range, args, ctx),
        [_, _, values] => summarise(summary, values, &args[..2], ctx),
        _ => FormulaValue::Error(CellError::Value),
    }
}

/// `(values, range, criterion, ...)`
fn multiple(summary: Summary, args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaValue {
    match args {
        [values, pairs @ ..] => summarise(summary, values, pairs, ctx),
        [] => FormulaValue::Error(CellError::Value),
    }
}

fn summarise(
    summary: Summary,
    values: &FormulaValue,
    pairs: &[FormulaValue],
    ctx: &EvaluationContext,
) -> FormulaValue {
    if pairs.is_empty() || pairs.len() % 2 != 0 {
        return FormulaValue::Error(CellError::Value);
    }
    if let FormulaValue::Error(error) = values {
        return FormulaValue::Error(*error);
    }
    let values = View::new(values);
    let mut conditions = Vec::with_capacity(pairs.len() / 2);
    for pair in pairs.chunks_exact(2) {
        if let FormulaValue::Error(error) = pair[0] {
            return FormulaValue::Error(error);
        }
        let range = View::new(&pair[0]);
        if range.dims() != values.dims() {
            return FormulaValue::Error(CellError::Value);
        }
        conditions.push((range, CriteriaMatcher::new(&pair[1]), &pair[0]));
    }

    // Positions past what every range stores look like the last stored one.
    let (rows, cols) = values.dims();
    let stored = |axis: fn(&View) -> usize, len: usize| {
        let ranges = conditions.iter().map(|(range, ..)| axis(range));
        ranges.chain([axis(&values)]).max().unwrap_or(len).min(len)
    };
    let stored_rows = stored(|view| view.stored().0, rows);
    let stored_cols = stored(|view| view.stored().1, cols);

    let mut total = Total::default();
    let mut visit = |row: usize, col: usize| {
        if !conditions
            .iter()
            .all(|(range, matcher, _)| matcher.matches(range.at(row, col)))
        {
            return;
        }
        // Only a count can see the unwritten tail: its cells hold no numbers.
        let repeats = |at: usize, stored: usize, len: usize| {
            if at + 1 == stored {
                len - stored + 1
            } else {
                1
            }
        };
        total.matches += repeats(row, stored_rows, rows) * repeats(col, stored_cols, cols);
        match values.at(row, col) {
            FormulaValue::Number(number) => total.add(*number),
            FormulaValue::Error(error) => total.error = total.error.or(Some(*error)),
            _ => {}
        }
    };

    let candidates = conditions
        .iter()
        .filter_map(|(range, matcher, value)| positions(range, &matcher.key()?, value, ctx))
        .min_by_key(|found| found.len());
    match candidates {
        Some(found) => {
            for position in found.iter() {
                let position = *position as usize;
                visit(position / cols, position % cols);
            }
        }
        None => {
            for row in 0..stored_rows {
                for col in 0..stored_cols {
                    visit(row, col);
                }
            }
        }
    }
    total.finish(summary)
}

/// Where `key` occurs in a referenced range, or `None` if the range has no index.
/// Blank cells never equal a key, so the unwritten tail holds no matches.
fn positions(
    range: &View,
    key: &MatchKey,
    value: &FormulaValue,
    ctx: &EvaluationContext,
) -> Option<Arc<Vec<u32>>> {
    let cache = ctx.eval_cache?;
    let source = value.source()?;
    let (rows, cols) = range.stored();
    if rows * cols < INDEX_FROM || range.rows.checked_mul(range.cols)? > u32::MAX as usize {
        return None;
    }
    let index = match cache.criteria_indexes.get(source) {
        Some(index) => index.clone(),
        None => {
            let mut index: AHashMap<MatchKey, Vec<u32>> = AHashMap::new();
            for row in 0..rows {
                for col in 0..cols {
                    if let Some(key) = MatchKey::of(range.at(row, col)) {
                        index
                            .entry(key)
                            .or_default()
                            .push((row * range.cols + col) as u32);
                    }
                }
            }
            let index = Arc::new(
                index
                    .into_iter()
                    .map(|(key, found)| (key, Arc::new(found)))
                    .collect(),
            );
            cache
                .criteria_indexes
                .insert(source.clone(), Arc::clone(&index));
            index
        }
    };
    Some(index.get(key).cloned().unwrap_or_default())
}

#[derive(Default)]
struct Total {
    sum: f64,
    numbers: usize,
    matches: usize,
    max: Option<f64>,
    min: Option<f64>,
    error: Option<CellError>,
}

impl Total {
    fn add(&mut self, number: f64) {
        self.sum += number;
        self.numbers += 1;
        self.max = Some(self.max.map_or(number, |max| max.max(number)));
        self.min = Some(self.min.map_or(number, |min| min.min(number)));
    }

    fn finish(self, summary: Summary) -> FormulaValue {
        if let (Some(error), false) = (self.error, matches!(summary, Summary::Count)) {
            return FormulaValue::Error(error);
        }
        FormulaValue::Number(match summary {
            Summary::Sum => self.sum,
            Summary::Count => self.matches as f64,
            Summary::Average if self.numbers == 0 => return FormulaValue::Error(CellError::Div0),
            Summary::Average => self.sum / self.numbers as f64,
            Summary::Max => self.max.unwrap_or(0.0),
            Summary::Min => self.min.unwrap_or(0.0),
        })
    }
}
