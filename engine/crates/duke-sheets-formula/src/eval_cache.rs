//! Evaluation cache for a single `calculate()` pass.
//!
//! - Ranges: each referenced range is read once and shared.
//! - Lookups: an index per row or column, for exact matches in MATCH, VLOOKUP and XLOOKUP.
//! - Criteria: an index per range, for equality criteria in SUMIFS and its family.
//! - Sheet names, so cross-sheet references don't scan for them.

use std::sync::Arc;

use ahash::AHashMap;
use dashmap::DashMap;

use crate::array::Grid;
use crate::evaluator::{FormulaValue, RangeSource};
use crate::functions::conditional::CriteriaIndex;
use duke_sheets_core::{CellError, CellValue};

/// One row or column that lookups search.
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub enum LookupSourceKey {
    Column {
        sheet: usize,
        row_start: u32,
        row_end: u32,
        col: u16,
    },
    Row {
        sheet: usize,
        row: u32,
        col_start: u16,
        col_end: u16,
    },
}

/// Shared cache for a single `calculate()` pass.
///
/// Created once at the start of `execute_eval_plan()`, passed by reference
/// into every `EvaluationContext`. Dropped when the eval pass completes.
///
/// All fields use `DashMap` for lock-free concurrent access from the
/// parallel (rayon) evaluation path.
pub struct EvalCache {
    /// Values of each referenced range, as far as the sheet stores them.
    pub ranges: DashMap<RangeSource, Grid>,

    /// Exact-match index per searched row or column.
    pub source_lookup_indexes: DashMap<LookupSourceKey, Arc<LookupIndex>>,

    /// Equality index per criteria range.
    pub(crate) criteria_indexes: DashMap<RangeSource, Arc<CriteriaIndex>>,

    /// Sheet name → index mapping.
    /// Pre-built before the eval loop; immutable during evaluation.
    pub sheet_names: AHashMap<String, usize>,
}

impl EvalCache {
    /// Create a new cache with a pre-built sheet name index.
    pub fn new(sheet_names: AHashMap<String, usize>) -> Self {
        Self {
            ranges: DashMap::new(),
            source_lookup_indexes: DashMap::new(),
            criteria_indexes: DashMap::new(),
            sheet_names,
        }
    }
}

/// Hash index on a 1D vector of FormulaValues for O(1) exact-match lookup.
///
/// Maps normalized lookup keys to the index of their *first* occurrence
/// (matching MATCH's "return first match" semantics).
pub struct LookupIndex {
    index: AHashMap<LookupKey, usize>,
}

impl LookupIndex {
    /// Build a hash index from a 1D slice of FormulaValues.
    /// Stores the position of the *first* occurrence of each distinct value.
    pub fn build(values: &[FormulaValue]) -> Self {
        let mut index = AHashMap::with_capacity(values.len());
        for (i, v) in values.iter().enumerate() {
            let key = LookupKey::from(v);
            // Only insert if not present - first occurrence wins
            index.entry(key).or_insert(i);
        }
        Self { index }
    }

    pub fn build_from_refs<'a, I>(values: I) -> Self
    where
        I: IntoIterator<Item = &'a FormulaValue>,
    {
        let mut index = AHashMap::new();
        for (i, v) in values.into_iter().enumerate() {
            let key = LookupKey::from(v);
            index.entry(key).or_insert(i);
        }
        Self { index }
    }

    pub fn build_from_cell_refs<'a, I>(values: I) -> Self
    where
        I: IntoIterator<Item = &'a CellValue>,
    {
        let mut index = AHashMap::new();
        for (i, v) in values.into_iter().enumerate() {
            let key = LookupKey::from_cell_value(v);
            index.entry(key).or_insert(i);
        }
        Self { index }
    }

    /// Look up a value and return its 0-based index, or None if not found.
    pub fn find(&self, value: &FormulaValue) -> Option<usize> {
        let key = LookupKey::from(value);
        self.index.get(&key).copied()
    }
}

/// Hashable key that matches `values_equal()` semantics.
///
/// - Numbers: f64 bits with -0.0 normalized to +0.0, NaN to a sentinel
/// - Strings: lowercased for case-insensitive matching
/// - Booleans, Errors, Empty: direct equality
#[derive(Clone, Debug)]
enum LookupKey {
    Number(u64),
    Text(String),
    Boolean(bool),
    Error(CellError),
    Empty,
}

impl LookupKey {
    fn from(value: &FormulaValue) -> Self {
        match value {
            FormulaValue::Number(n) => {
                let normalized = if *n == 0.0 { 0.0f64 } else { *n };
                if normalized.is_nan() {
                    // All NaNs hash to the same sentinel
                    LookupKey::Number(u64::MAX)
                } else {
                    LookupKey::Number(normalized.to_bits())
                }
            }
            FormulaValue::String(s) => LookupKey::Text(s.to_lowercase()),
            FormulaValue::Boolean(b) => LookupKey::Boolean(*b),
            FormulaValue::Error(e) => LookupKey::Error(*e),
            FormulaValue::Empty => LookupKey::Empty,
            // A cell never holds these.
            FormulaValue::Array { .. } | FormulaValue::Sparse(_) | FormulaValue::Lambda(_) => {
                LookupKey::Empty
            }
        }
    }

    fn from_cell_value(value: &CellValue) -> Self {
        match value {
            CellValue::Number(n) => {
                let normalized = if *n == 0.0 { 0.0f64 } else { *n };
                if normalized.is_nan() {
                    LookupKey::Number(u64::MAX)
                } else {
                    LookupKey::Number(normalized.to_bits())
                }
            }
            CellValue::String(s) => LookupKey::Text(s.as_str().to_lowercase()),
            CellValue::Boolean(b) => LookupKey::Boolean(*b),
            CellValue::Error(e) => LookupKey::Error(*e),
            CellValue::Empty | CellValue::SpillTarget { .. } | CellValue::RichText(_) => {
                LookupKey::Empty
            }
        }
    }
}

impl PartialEq for LookupKey {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (LookupKey::Number(a), LookupKey::Number(b)) => a == b,
            (LookupKey::Text(a), LookupKey::Text(b)) => a == b,
            (LookupKey::Boolean(a), LookupKey::Boolean(b)) => a == b,
            (LookupKey::Error(a), LookupKey::Error(b)) => a == b,
            (LookupKey::Empty, LookupKey::Empty) => true,
            _ => false,
        }
    }
}

impl Eq for LookupKey {}

impl std::hash::Hash for LookupKey {
    fn hash<H: std::hash::Hasher>(&self, state: &mut H) {
        std::mem::discriminant(self).hash(state);
        match self {
            LookupKey::Number(bits) => bits.hash(state),
            LookupKey::Text(s) => s.hash(state),
            LookupKey::Boolean(b) => b.hash(state),
            LookupKey::Error(e) => format!("{:?}", e).hash(state),
            LookupKey::Empty => {}
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lookup_key_case_insensitive() {
        let a = LookupKey::from(&FormulaValue::String("Hello".to_string()));
        let b = LookupKey::from(&FormulaValue::String("HELLO".to_string()));
        assert_eq!(a, b);
    }

    #[test]
    fn lookup_key_neg_zero() {
        let a = LookupKey::from(&FormulaValue::Number(0.0));
        let b = LookupKey::from(&FormulaValue::Number(-0.0));
        assert_eq!(a, b);
    }

    #[test]
    fn lookup_key_nan_consistent() {
        let a = LookupKey::from(&FormulaValue::Number(f64::NAN));
        let b = LookupKey::from(&FormulaValue::Number(f64::NAN));
        assert_eq!(a, b);
    }

    #[test]
    fn lookup_key_different_types() {
        let num = LookupKey::from(&FormulaValue::Number(42.0));
        let text = LookupKey::from(&FormulaValue::String("42".to_string()));
        assert_ne!(num, text);
    }

    #[test]
    fn lookup_index_first_occurrence_wins() {
        let values = vec![
            FormulaValue::String("a".to_string()),
            FormulaValue::String("b".to_string()),
            FormulaValue::String("a".to_string()), // duplicate
            FormulaValue::String("c".to_string()),
        ];
        let idx = LookupIndex::build(&values);
        assert_eq!(idx.find(&FormulaValue::String("a".to_string())), Some(0));
        assert_eq!(idx.find(&FormulaValue::String("A".to_string())), Some(0)); // case-insensitive
        assert_eq!(idx.find(&FormulaValue::String("b".to_string())), Some(1));
        assert_eq!(idx.find(&FormulaValue::String("c".to_string())), Some(3));
        assert_eq!(idx.find(&FormulaValue::String("d".to_string())), None);
    }

    #[test]
    fn lookup_index_mixed_types() {
        let values = vec![
            FormulaValue::Number(1.0),
            FormulaValue::String("text".to_string()),
            FormulaValue::Boolean(true),
            FormulaValue::Empty,
        ];
        let idx = LookupIndex::build(&values);
        assert_eq!(idx.find(&FormulaValue::Number(1.0)), Some(0));
        assert_eq!(idx.find(&FormulaValue::String("TEXT".to_string())), Some(1));
        assert_eq!(idx.find(&FormulaValue::Boolean(true)), Some(2));
        assert_eq!(idx.find(&FormulaValue::Empty), Some(3));
    }

    #[test]
    fn lookup_index_empty_input() {
        let idx = LookupIndex::build(&[]);
        assert_eq!(idx.find(&FormulaValue::Number(1.0)), None);
    }
}
