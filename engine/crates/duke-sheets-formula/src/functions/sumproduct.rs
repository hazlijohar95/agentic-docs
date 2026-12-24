//! SUMPRODUCT.

use duke_sheets_core::CellError;

use crate::array::View;
use crate::error::FormulaResult;
use crate::evaluator::{EvaluationContext, FormulaValue};

/// Multiply arrays of one size position by position and add up the products.
/// Text, booleans and blanks inside an array count as zero; an error anywhere is the result.
pub fn fn_sumproduct(
    args: &[FormulaValue],
    _ctx: &EvaluationContext,
) -> FormulaResult<FormulaValue> {
    let arrays: Vec<View> = args.iter().map(View::new).collect();
    let Some(first) = arrays.first() else {
        return Ok(FormulaValue::Error(CellError::Value));
    };
    if let Some(error) = args.iter().find_map(FormulaValue::get_error) {
        return Ok(FormulaValue::Error(error));
    }
    let (rows, cols) = first.dims();
    if rows == 0 || cols == 0 || arrays.iter().any(|array| array.dims() != (rows, cols)) {
        return Ok(FormulaValue::Error(CellError::Value));
    }
    let stored_rows = arrays
        .iter()
        .map(|array| array.stored().0)
        .max()
        .unwrap_or(rows);
    let stored_cols = arrays
        .iter()
        .map(|array| array.stored().1)
        .max()
        .unwrap_or(cols);

    let mut sum = 0.0;
    for row in 0..stored_rows {
        // The last stored row stands for every row after it, and so does the last column.
        let down = if row + 1 == stored_rows {
            rows - row
        } else {
            1
        };
        for col in 0..stored_cols {
            let across = if col + 1 == stored_cols {
                cols - col
            } else {
                1
            };
            let mut product = 1.0;
            for array in &arrays {
                product *= match array.at(row, col) {
                    FormulaValue::Number(number) => *number,
                    FormulaValue::Error(error) => return Ok(FormulaValue::Error(*error)),
                    _ => 0.0,
                };
            }
            sum += product * (down * across) as f64;
        }
    }
    Ok(FormulaValue::Number(sum))
}
