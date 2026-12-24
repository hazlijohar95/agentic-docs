//! Arrays, and the one rule by which they combine.
//!
//! A reference such as `A:A` has over a million cells, nearly all of them past the
//! last value on the sheet. Reading them all would make every whole-column formula
//! slow, and dropping them would change answers: `=COUNTIF(A:A,"")` counts blanks.
//! [`SparseArray`] keeps both properties. It stores the rows and columns up to the
//! last value plus one more, and that last stored row and column stand for every
//! position after them.
//!
//! [`combine`] is the only place where arrays of different shapes meet, so every
//! operator and every function stretches a single row, column or value the same way.

use std::ops::Deref;
use std::sync::Arc;

use duke_sheets_core::CellError;

use crate::evaluator::{FormulaValue, RangeSource};

/// The most cells one formula may hold in memory: four whole columns.
const MAX_CELLS: usize = 4 * 1_048_576;

/// Rows of values, shared rather than copied when a value is cloned.
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Grid(Arc<Vec<Vec<FormulaValue>>>);

impl Grid {
    /// The rows, copied only if another value still shares them.
    pub fn into_rows(self) -> Vec<Vec<FormulaValue>> {
        Arc::try_unwrap(self.0).unwrap_or_else(|shared| shared.as_ref().clone())
    }

    /// Number of columns.
    pub fn width(&self) -> usize {
        self.0.first().map_or(0, Vec::len)
    }
}

impl From<Vec<Vec<FormulaValue>>> for Grid {
    fn from(rows: Vec<Vec<FormulaValue>>) -> Self {
        Self(Arc::new(rows))
    }
}

impl FromIterator<Vec<FormulaValue>> for Grid {
    fn from_iter<I: IntoIterator<Item = Vec<FormulaValue>>>(rows: I) -> Self {
        rows.into_iter().collect::<Vec<_>>().into()
    }
}

impl Deref for Grid {
    type Target = Vec<Vec<FormulaValue>>;

    fn deref(&self) -> &Self::Target {
        &self.0
    }
}

impl IntoIterator for Grid {
    type Item = Vec<FormulaValue>;
    type IntoIter = std::vec::IntoIter<Self::Item>;

    fn into_iter(self) -> Self::IntoIter {
        self.into_rows().into_iter()
    }
}

impl<'a> IntoIterator for &'a Grid {
    type Item = &'a Vec<FormulaValue>;
    type IntoIter = std::slice::Iter<'a, Vec<FormulaValue>>;

    fn into_iter(self) -> Self::IntoIter {
        self.0.iter()
    }
}

/// An array whose last stored row and column repeat up to `rows` and `cols`.
#[derive(Debug, Clone, PartialEq)]
pub struct SparseArray {
    pub data: Grid,
    pub rows: usize,
    pub cols: usize,
    /// The reference this was read from, if any.
    pub source: Option<Box<RangeSource>>,
}

impl SparseArray {
    /// Whether every position past the stored cells satisfies `test`.
    pub fn tail_is(&self, test: impl Fn(&FormulaValue) -> bool) -> bool {
        let below = self.rows > self.data.len();
        let beside = self.cols > self.data.width();
        (!below || self.data.last().is_some_and(|row| row.iter().all(&test)))
            && (!beside || self.data.iter().all(|row| row.last().is_some_and(&test)))
    }

    /// Write out every cell, or `#NUM!` when there are too many to hold.
    pub fn expand(self) -> FormulaValue {
        if self.rows.saturating_mul(self.cols) > MAX_CELLS {
            return FormulaValue::Error(CellError::Num);
        }
        let (rows, cols) = (self.rows, self.cols);
        let mut data = self.data.into_rows();
        for row in &mut data {
            let last = row.last().cloned().unwrap_or(FormulaValue::Empty);
            row.resize(cols, last);
        }
        let last = data.last().cloned().unwrap_or_default();
        data.resize(rows, last);
        FormulaValue::Array {
            data: data.into(),
            source: self.source,
        }
    }
}

/// A value seen as an array: a scalar is one cell.
#[derive(Clone, Copy)]
pub(crate) struct View<'a> {
    data: Result<&'a Grid, &'a FormulaValue>,
    pub rows: usize,
    pub cols: usize,
}

impl<'a> View<'a> {
    pub fn new(value: &'a FormulaValue) -> Self {
        match value {
            FormulaValue::Array { data, .. } => Self {
                data: Ok(data),
                rows: data.len(),
                cols: data.width(),
            },
            FormulaValue::Sparse(array) => Self {
                data: Ok(&array.data),
                rows: array.rows,
                cols: array.cols,
            },
            scalar => Self {
                data: Err(scalar),
                rows: 1,
                cols: 1,
            },
        }
    }

    pub fn dims(&self) -> (usize, usize) {
        (self.rows, self.cols)
    }

    /// Stored rows and columns; later positions repeat the last of them.
    pub fn stored(&self) -> (usize, usize) {
        match self.data {
            Ok(grid) => (grid.len(), grid.width()),
            Err(_) => (1, 1),
        }
    }

    /// The value at a position inside this array's own size.
    pub fn at(&self, row: usize, col: usize) -> &'a FormulaValue {
        const EMPTY: &FormulaValue = &FormulaValue::Empty;
        match self.data {
            Ok(grid) => grid
                .get(row.min(grid.len().saturating_sub(1)))
                .and_then(|cells| cells.get(col.min(cells.len().saturating_sub(1))))
                .unwrap_or(EMPTY),
            Err(scalar) => scalar,
        }
    }

    /// The value at a position of a larger result. A single row or column stretches;
    /// anything else that falls short has no value there.
    fn stretched(&self, row: usize, col: usize) -> Option<&'a FormulaValue> {
        let inside = |index: usize, len: usize| match len {
            1 => Some(0),
            _ if index < len => Some(index),
            _ => None,
        };
        Some(self.at(inside(row, self.rows)?, inside(col, self.cols)?))
    }
}

/// How many positions along one axis must be computed before the rest repeat.
fn stored_len(views: &[View], total: usize, axis: impl Fn(&View) -> (usize, usize)) -> usize {
    views
        .iter()
        .map(|view| match axis(view) {
            (_, 1) => 1,
            (_, len) if len < total => len + 1,
            (stored, _) => stored,
        })
        .max()
        .unwrap_or(1)
        .min(total)
}

/// Apply `f` position by position across values of any shape.
///
/// Positions that one of the values does not reach are `#N/A`.
pub(crate) fn combine(
    values: &[&FormulaValue],
    mut f: impl FnMut(&[&FormulaValue]) -> FormulaValue,
) -> FormulaValue {
    let views: Vec<View> = values.iter().map(|value| View::new(value)).collect();
    let rows = views.iter().map(|view| view.rows).max().unwrap_or(0);
    let cols = views.iter().map(|view| view.cols).max().unwrap_or(0);
    if views.iter().any(|view| view.rows == 0 || view.cols == 0) {
        return FormulaValue::Error(CellError::Value);
    }
    let stored_rows = stored_len(&views, rows, |view| (view.stored().0, view.rows));
    let stored_cols = stored_len(&views, cols, |view| (view.stored().1, view.cols));
    if stored_rows.saturating_mul(stored_cols) > MAX_CELLS {
        return FormulaValue::Error(CellError::Num);
    }

    let mut cells = Vec::with_capacity(views.len());
    let data: Vec<Vec<FormulaValue>> = (0..stored_rows)
        .map(|row| {
            (0..stored_cols)
                .map(|col| {
                    cells.clear();
                    cells.extend(views.iter().map_while(|view| view.stretched(row, col)));
                    if cells.len() == views.len() {
                        f(&cells)
                    } else {
                        FormulaValue::Error(CellError::Na)
                    }
                })
                .collect()
        })
        .collect();
    from_stored(data, rows, cols, None)
}

/// An array of `rows` by `cols`, of which only `data` is written out.
pub(crate) fn from_stored(
    data: Vec<Vec<FormulaValue>>,
    rows: usize,
    cols: usize,
    source: Option<Box<RangeSource>>,
) -> FormulaValue {
    let data = Grid::from(data);
    if data.len() == rows && data.width() == cols {
        FormulaValue::Array { data, source }
    } else {
        FormulaValue::Sparse(Box::new(SparseArray {
            data,
            rows,
            cols,
            source,
        }))
    }
}
