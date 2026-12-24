//! Lookup functions

use crate::error::FormulaResult;
use crate::evaluator::{EvaluationContext, FormulaValue};
use crate::lambda::Lambda;
use duke_sheets_core::CellError;

pub(crate) fn to_i64_trunc(v: &FormulaValue) -> Option<i64> {
    v.as_number().map(|n| n.trunc() as i64)
}

fn expect_array(v: &FormulaValue) -> Option<&Vec<Vec<FormulaValue>>> {
    match v {
        FormulaValue::Array { data: a, .. } => Some(a),
        _ => None,
    }
}

fn array_dims(arr: &[Vec<FormulaValue>]) -> (usize, usize) {
    let rows = arr.len();
    let cols = arr.first().map(|r| r.len()).unwrap_or(0);
    (rows, cols)
}

/// Resolve the effective (row_num, col_num) for INDEX given the raw second
/// argument, an optional third argument, and the array dimensions.
///
/// In the two-argument form `INDEX(vector, position)` Excel treats the
/// position as an index into the vector's non-trivial dimension:
///   - single row  → position selects the column  (row fixed at 1)
///   - single col  → position selects the row     (col fixed at 1)
///   - position=0  → "return the whole vector"
///
/// In the three-argument form the values are used directly.
pub(crate) fn index_resolve_coords(
    raw_pos: i64,
    explicit_col: Option<i64>,
    rows: usize,
    cols: usize,
) -> (i64, i64) {
    match explicit_col {
        Some(c) => (raw_pos, c),
        None if rows == 1 => (1, raw_pos), // pos=0 → (1,0) → return entire row
        None if cols == 1 => (raw_pos, 1), // pos=0 → (0,1) → return entire column
        None => (raw_pos, 0),              // 2D, no col → return entire row
    }
}

/// INDEX(array, row_num, [column_num])
pub fn fn_index(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    // Propagate lookup errors in arguments
    for v in args {
        if let FormulaValue::Error(e) = v {
            return Ok(FormulaValue::Error(*e));
        }
    }

    let arr = match expect_array(args.first().unwrap()) {
        Some(a) => a,
        None => return Ok(FormulaValue::Error(CellError::Value)),
    };
    let (rows, cols) = array_dims(arr);
    if rows == 0 || cols == 0 {
        return Ok(FormulaValue::Error(CellError::Ref));
    }

    let raw_pos = to_i64_trunc(args.get(1).unwrap()).unwrap_or(0);
    if raw_pos < 0 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    let explicit_col = args.get(2).map(|v| to_i64_trunc(v).unwrap_or(0));
    let (row_num, col_num) = index_resolve_coords(raw_pos, explicit_col, rows, cols);
    if col_num < 0 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    // row_num=0: return entire column as a column vector
    if row_num == 0 {
        if col_num == 0 {
            return Ok(args[0].clone());
        }
        let c = (col_num - 1) as usize;
        if c >= cols {
            return Ok(FormulaValue::Error(CellError::Ref));
        }
        let column: Vec<Vec<FormulaValue>> = arr.iter().map(|row| vec![row[c].clone()]).collect();
        return Ok(FormulaValue::Array {
            data: column.into(),
            source: None,
        });
    }

    // col_num=0: return entire row as a row vector
    if col_num == 0 {
        let r = (row_num - 1) as usize;
        if r >= rows {
            return Ok(FormulaValue::Error(CellError::Ref));
        }
        return Ok(FormulaValue::Array {
            data: vec![arr[r].clone()].into(),
            source: None,
        });
    }

    let r = (row_num - 1) as usize;
    let c = (col_num - 1) as usize;
    if r >= rows || c >= cols {
        return Ok(FormulaValue::Error(CellError::Ref));
    }
    Ok(arr[r][c].clone())
}

/// Lookups work on references where they can, so they live in the evaluator. These
/// run the same code on values.
macro_rules! evaluated_by_name {
    ($($function:ident => $name:literal),+ $(,)?) => {$(
        #[doc = concat!("`", $name, "` of values that are already evaluated.")]
        pub fn $function(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
            Lambda::built_in($name).call(args.to_vec(), ctx)
        }
    )+};
}

evaluated_by_name! {
    fn_match => "MATCH",
    fn_xmatch => "XMATCH",
    fn_vlookup => "VLOOKUP",
    fn_hlookup => "HLOOKUP",
    fn_xlookup => "XLOOKUP",
    fn_indirect => "INDIRECT",
}

/// ROWS(array) - Returns the number of rows in a reference or array
/// Reference: LibreOffice ScInterpreter::ScRows, Microsoft ROWS function
pub fn fn_rows(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    let arg = args.first().unwrap_or(&FormulaValue::Empty);

    match arg {
        FormulaValue::Error(e) => Ok(FormulaValue::Error(*e)),
        FormulaValue::Array { data: arr, .. } => {
            let rows = arr.len();
            Ok(FormulaValue::Number(rows as f64))
        }
        // Single value = 1 row
        _ => Ok(FormulaValue::Number(1.0)),
    }
}

/// COLUMNS(array) - Returns the number of columns in a reference or array
/// Reference: LibreOffice ScInterpreter::ScColumns, Microsoft COLUMNS function
pub fn fn_columns(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    let arg = args.first().unwrap_or(&FormulaValue::Empty);

    match arg {
        FormulaValue::Error(e) => Ok(FormulaValue::Error(*e)),
        FormulaValue::Array { data: arr, .. } => {
            let cols = arr.first().map(|r| r.len()).unwrap_or(0);
            Ok(FormulaValue::Number(cols as f64))
        }
        // Single value = 1 column
        _ => Ok(FormulaValue::Number(1.0)),
    }
}

/// CHOOSE(index_num, value1, [value2], ...) - Returns a value from a list based on index
/// Reference: LibreOffice ScInterpreter::ScChooseJump, Microsoft CHOOSE function
///
/// index_num is 1-based and floored (2.9 -> 2)
/// Returns #VALUE! if index is out of range
pub fn fn_choose(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.len() < 2 {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    // Get and validate index
    let index_arg = &args[0];
    if let FormulaValue::Error(e) = index_arg {
        return Ok(FormulaValue::Error(*e));
    }

    let index = match to_i64_trunc(index_arg) {
        Some(i) => i,
        None => return Ok(FormulaValue::Error(CellError::Value)),
    };

    // Index must be >= 1 and <= number of values
    let num_values = args.len() - 1; // exclude the index argument
    if index < 1 || index as usize > num_values {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    // Return the selected value (1-based index)
    Ok(args[index as usize].clone())
}

/// ROW([reference]) - Returns the row number of a reference
///
/// Reference: LibreOffice ScInterpreter::ScRow, Microsoft ROW function
///
/// - ROW() with no args returns the row of the current cell (1-indexed)
/// - ROW(reference) returns the row number of the reference
/// - ROW(range) returns an array of row numbers
///
/// Note: Since arguments are evaluated before reaching the function, we can't
/// distinguish between ROW(A1) and ROW(5) - both arrive as the value. For ranges,
/// we return an array of sequential row numbers based on array dimensions.
pub fn fn_row(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.is_empty() {
        // ROW() with no args - return current row (1-indexed like Excel)
        return Ok(FormulaValue::Number((ctx.current_row + 1) as f64));
    }

    let arg = &args[0];
    match arg {
        FormulaValue::Error(e) => Ok(FormulaValue::Error(*e)),
        FormulaValue::Array { data: arr, .. } => {
            // For an array, return a column vector of row numbers
            // This matches Excel's behavior: ROW(A1:A5) returns {1;2;3;4;5}
            let rows = arr.len();
            if rows == 0 {
                return Ok(FormulaValue::Error(CellError::Value));
            }

            // Return column vector (rows x 1) with row indices
            // The actual row numbers should come from the reference, but since
            // we don't have that info, we return 1..n as relative row indices
            // This is a limitation - full support needs unevaluated reference passing
            let result: Vec<Vec<FormulaValue>> = (0..rows)
                .map(|i| {
                    vec![FormulaValue::Number(
                        (ctx.current_row + 1 + i as u32) as f64,
                    )]
                })
                .collect();
            Ok(FormulaValue::Array {
                data: result.into(),
                source: None,
            })
        }
        // Single value = assume it's from the current cell context
        _ => Ok(FormulaValue::Number((ctx.current_row + 1) as f64)),
    }
}

/// COLUMN([reference]) - Returns the column number of a reference
///
/// Reference: LibreOffice ScInterpreter::ScColumn, Microsoft COLUMN function
///
/// - COLUMN() with no args returns the column of the current cell (1-indexed)
/// - COLUMN(reference) returns the column number of the reference
/// - COLUMN(range) returns an array of column numbers
///
/// Note: Since arguments are evaluated before reaching the function, we can't
/// distinguish between COLUMN(A1) and COLUMN(1) - both arrive as the value. For ranges,
/// we return an array of sequential column numbers based on array dimensions.
pub fn fn_column(args: &[FormulaValue], ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    if args.is_empty() {
        // COLUMN() with no args - return current column (1-indexed like Excel)
        return Ok(FormulaValue::Number((ctx.current_col + 1) as f64));
    }

    let arg = &args[0];
    match arg {
        FormulaValue::Error(e) => Ok(FormulaValue::Error(*e)),
        FormulaValue::Array { data: arr, .. } => {
            // For an array, return a row vector of column numbers
            // This matches Excel's behavior: COLUMN(A1:E1) returns {1,2,3,4,5}
            let cols = arr.first().map(|r| r.len()).unwrap_or(0);
            if cols == 0 {
                return Ok(FormulaValue::Error(CellError::Value));
            }

            // Return row vector (1 x cols) with column indices
            // The actual column numbers should come from the reference, but since
            // we don't have that info, we return 1..n as relative column indices
            let result: Vec<FormulaValue> = (0..cols)
                .map(|i| FormulaValue::Number((ctx.current_col + 1 + i as u16) as f64))
                .collect();
            Ok(FormulaValue::Array {
                data: vec![result].into(),
                source: None,
            })
        }
        // Single value = assume it's from the current cell context
        _ => Ok(FormulaValue::Number((ctx.current_col + 1) as f64)),
    }
}

/// OFFSET's reference-aware behavior is intercepted in `evaluator.rs`; this
/// fallback preserves direct-call coercion and error propagation semantics.
pub fn fn_offset(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    for v in args {
        if let FormulaValue::Error(e) = v {
            return Ok(FormulaValue::Error(*e));
        }
    }

    if args.get(1).and_then(to_i64_trunc).is_none() || args.get(2).and_then(to_i64_trunc).is_none()
    {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    if let Some(h) = args.get(3).and_then(to_i64_trunc) {
        if h < 1 {
            return Ok(FormulaValue::Error(CellError::Value));
        }
    }
    if let Some(w) = args.get(4).and_then(to_i64_trunc) {
        if w < 1 {
            return Ok(FormulaValue::Error(CellError::Value));
        }
    }
    Ok(FormulaValue::Error(CellError::Ref))
}

/// SEQUENCE(rows, [columns], [start], [step]) - Generates a sequence of numbers
///
/// Reference: Microsoft SEQUENCE function, LibreOffice SEQUENCE
///
/// - rows: Number of rows to return (required, must be >= 1)
/// - columns: Number of columns to return (default 1, must be >= 1)
/// - start: Starting number (default 1)
/// - step: Increment between numbers (default 1)
///
/// Returns a 2D array filled with sequential numbers.
/// The array is filled row by row (left to right, top to bottom).
pub fn fn_sequence(args: &[FormulaValue], _ctx: &EvaluationContext) -> FormulaResult<FormulaValue> {
    // Check for errors in arguments
    for v in args {
        if let FormulaValue::Error(e) = v {
            return Ok(FormulaValue::Error(*e));
        }
    }

    // rows (required)
    let rows = match args.first() {
        Some(v) => match to_i64_trunc(v) {
            Some(r) if r >= 1 => r as usize,
            Some(_) => return Ok(FormulaValue::Error(CellError::Value)),
            None => return Ok(FormulaValue::Error(CellError::Value)),
        },
        None => return Ok(FormulaValue::Error(CellError::Value)),
    };

    // columns (default 1)
    let cols = match args.get(1) {
        Some(v) if !matches!(v, FormulaValue::Empty) => match to_i64_trunc(v) {
            Some(c) if c >= 1 => c as usize,
            Some(_) => return Ok(FormulaValue::Error(CellError::Value)),
            None => return Ok(FormulaValue::Error(CellError::Value)),
        },
        _ => 1,
    };

    // start (default 1)
    let start = match args.get(2) {
        Some(v) if !matches!(v, FormulaValue::Empty) => match v.as_number() {
            Some(n) => n,
            None => return Ok(FormulaValue::Error(CellError::Value)),
        },
        _ => 1.0,
    };

    // step (default 1)
    let step = match args.get(3) {
        Some(v) if !matches!(v, FormulaValue::Empty) => match v.as_number() {
            Some(n) => n,
            None => return Ok(FormulaValue::Error(CellError::Value)),
        },
        _ => 1.0,
    };

    // Limit array size to prevent memory issues (Excel limits to 1,048,576 rows × 16,384 columns)
    const MAX_CELLS: usize = 1_000_000;
    if rows * cols > MAX_CELLS {
        return Ok(FormulaValue::Error(CellError::Value));
    }

    // Generate the sequence array
    let mut result: Vec<Vec<FormulaValue>> = Vec::with_capacity(rows);
    let mut current = start;

    for _ in 0..rows {
        let mut row: Vec<FormulaValue> = Vec::with_capacity(cols);
        for _ in 0..cols {
            row.push(FormulaValue::Number(current));
            current += step;
        }
        result.push(row);
    }

    Ok(FormulaValue::Array {
        data: result.into(),
        source: None,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use duke_sheets_core::{CellValue, Workbook};

    fn eval(formula: &str) -> FormulaResult<FormulaValue> {
        let ast = crate::parser::parse_formula(formula)?;
        crate::evaluator::evaluate(&ast, &EvaluationContext::simple())
    }

    fn eval_with_workbook(formula: &str, workbook: &Workbook) -> FormulaResult<FormulaValue> {
        let ast = crate::parser::parse_formula(formula)?;
        let ctx = EvaluationContext::new(Some(workbook), 0, 0, 0);
        crate::evaluator::evaluate(&ast, &ctx)
    }

    fn n(x: f64) -> FormulaValue {
        FormulaValue::Number(x)
    }

    #[test]
    fn test_hlookup() {
        assert_eq!(
            eval("=HLOOKUP(2,{1,2,3;\"a\",\"b\",\"c\"},2,FALSE)").unwrap(),
            FormulaValue::String("b".into())
        );
        assert_eq!(
            eval("=HLOOKUP(2.5,{1,2,3;10,20,30},2,TRUE)").unwrap(),
            FormulaValue::Number(20.0)
        );
        assert_eq!(
            eval("=HLOOKUP(9,{1,2,3;10,20,30},2,FALSE)").unwrap(),
            FormulaValue::Error(CellError::Na)
        );
    }

    #[test]
    fn test_xmatch() {
        assert_eq!(
            eval("=XMATCH(3,{1,2,3,4})").unwrap(),
            FormulaValue::Number(3.0)
        );
        assert_eq!(
            eval("=XMATCH(\"ab*\",{\"aa\",\"abc\",\"def\"},2)").unwrap(),
            FormulaValue::Number(2.0)
        );
        assert_eq!(
            eval("=XMATCH(2.5,{1,2,3},-1)").unwrap(),
            FormulaValue::Number(2.0)
        );
    }

    #[test]
    fn test_xlookup() {
        assert_eq!(
            eval("=XLOOKUP(2,{1,2,3},{\"a\",\"b\",\"c\"})").unwrap(),
            FormulaValue::String("b".into())
        );
        assert_eq!(
            eval("=XLOOKUP(4,{1,2,3},{\"a\",\"b\",\"c\"},\"NF\")").unwrap(),
            FormulaValue::String("NF".into())
        );
        // match_mode=1 (next larger): 2.5 not found, next larger is 3 → return 30
        assert_eq!(
            eval("=XLOOKUP(2.5,{1,2,3},{10,20,30},,1)").unwrap(),
            FormulaValue::Number(30.0)
        );
        // Default if_not_found is #N/A (tested via 4-arg form)
        assert_eq!(
            eval("=XLOOKUP(99,{1,2,3},{10,20,30})").unwrap(),
            FormulaValue::Error(CellError::Na)
        );
    }

    #[test]
    fn test_indirect() {
        assert_eq!(
            eval("=INDIRECT(\"A1\")").unwrap(),
            FormulaValue::Error(CellError::Ref)
        );

        let mut workbook = Workbook::new();
        {
            let sheet = workbook.worksheet_mut(0).unwrap();
            sheet
                .set_cell_value_at(0, 0, CellValue::Number(42.0))
                .unwrap();
            sheet
                .set_cell_value_at(0, 1, CellValue::String("x".into()))
                .unwrap();
        }
        let ctx = EvaluationContext::new(Some(&workbook), 0, 0, 0);
        assert_eq!(
            fn_indirect(&[FormulaValue::String("A1".into())], &ctx).unwrap(),
            FormulaValue::Number(42.0)
        );
        let result = fn_indirect(&[FormulaValue::String("A1:B1".into())], &ctx).unwrap();
        if let FormulaValue::Array { data, .. } = &result {
            assert_eq!(
                *data,
                vec![vec![
                    FormulaValue::Number(42.0),
                    FormulaValue::String("x".into())
                ]]
                .into()
            );
        } else {
            panic!("Expected Array, got {:?}", result);
        }
    }

    #[test]
    fn test_indirect_docs() {
        // Microsoft docs: https://support.microsoft.com/en-us/office/indirect-function-474b3a3a-8a26-4f44-b491-92b6306fa261
        //
        // Data layout (matching the docs example table):
        //   A2="B2", A3="B3", A5=5
        //   B2=1.333, B3=45, B5=62
        // We call fn_indirect directly with the resolved string values.

        let mut workbook = Workbook::new();
        {
            let sheet = workbook.worksheet_mut(0).unwrap();
            // B2 (row=1, col=1) = 1.333
            sheet
                .set_cell_value_at(1, 1, CellValue::Number(1.333))
                .unwrap();
            // B3 (row=2, col=1) = 45
            sheet
                .set_cell_value_at(2, 1, CellValue::Number(45.0))
                .unwrap();
            // B5 (row=4, col=1) = 62
            sheet
                .set_cell_value_at(4, 1, CellValue::Number(62.0))
                .unwrap();
            // A1 (row=0, col=0) = 99 (for range and sheet-ref tests)
            sheet
                .set_cell_value_at(0, 0, CellValue::Number(99.0))
                .unwrap();
            // B1 (row=0, col=1) = "hello" (for range test)
            sheet
                .set_cell_value_at(0, 1, CellValue::String("hello".into()))
                .unwrap();
        }
        let ctx = EvaluationContext::new(Some(&workbook), 0, 0, 0);

        // Docs Example 1: =INDIRECT(A2) where A2="B2", B2=1.333 → 1.333
        assert_eq!(
            fn_indirect(&[FormulaValue::String("B2".into())], &ctx).unwrap(),
            FormulaValue::Number(1.333)
        );

        // Docs Example 2: =INDIRECT(A3) where A3="B3", B3=45 → 45
        assert_eq!(
            fn_indirect(&[FormulaValue::String("B3".into())], &ctx).unwrap(),
            FormulaValue::Number(45.0)
        );

        // Docs Example 4: =INDIRECT("B"&A5) where A5=5 → INDIRECT("B5"), B5=62
        // (concatenation already resolved before fn_indirect is called)
        assert_eq!(
            fn_indirect(&[FormulaValue::String("B5".into())], &ctx).unwrap(),
            FormulaValue::Number(62.0)
        );

        // INDIRECT with range: INDIRECT("A1:B1") → array of values
        let result = fn_indirect(&[FormulaValue::String("A1:B1".into())], &ctx).unwrap();
        if let FormulaValue::Array { data, .. } = &result {
            assert_eq!(
                *data,
                vec![vec![
                    FormulaValue::Number(99.0),
                    FormulaValue::String("hello".into()),
                ]]
                .into()
            );
        } else {
            panic!("Expected Array, got {:?}", result);
        }

        // INDIRECT with invalid reference: INDIRECT("ZZZZZ999999") → #REF!
        assert_eq!(
            fn_indirect(&[FormulaValue::String("ZZZZZ999999".into())], &ctx).unwrap(),
            FormulaValue::Error(CellError::Ref)
        );

        // INDIRECT with sheet reference: INDIRECT("Sheet1!A1") → 99
        assert_eq!(
            fn_indirect(&[FormulaValue::String("Sheet1!A1".into())], &ctx).unwrap(),
            FormulaValue::Number(99.0)
        );

        // INDIRECT with R1C1 style (a1=false): our impl returns #REF!
        assert_eq!(
            fn_indirect(
                &[
                    FormulaValue::String("R1C1".into()),
                    FormulaValue::Boolean(false)
                ],
                &ctx,
            )
            .unwrap(),
            FormulaValue::Error(CellError::Ref)
        );

        // Error propagation: INDIRECT(#VALUE!) → #VALUE!
        assert_eq!(
            fn_indirect(&[FormulaValue::Error(CellError::Value)], &ctx).unwrap(),
            FormulaValue::Error(CellError::Value)
        );

        // INDIRECT with empty string: INDIRECT("") → #REF!
        assert_eq!(
            fn_indirect(&[FormulaValue::String("".into())], &ctx).unwrap(),
            FormulaValue::Error(CellError::Ref)
        );

        // INDIRECT with absolute refs (dollar signs): INDIRECT("$B$2") → 1.333
        assert_eq!(
            fn_indirect(&[FormulaValue::String("$B$2".into())], &ctx).unwrap(),
            FormulaValue::Number(1.333)
        );
    }

    #[test]
    fn test_offset() {
        assert_eq!(
            eval("=OFFSET(1,1,1)").unwrap(),
            FormulaValue::Error(CellError::Value) // Docs: not a reference gives #VALUE!
        );
        assert_eq!(
            eval("=OFFSET(1,\"x\",1)").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        assert_eq!(
            eval("=OFFSET(1,1,1,0,1)").unwrap(),
            FormulaValue::Error(CellError::Value)
        );
    }

    #[test]
    fn test_offset_docs() {
        let mut workbook = Workbook::new();
        {
            let sheet = workbook.worksheet_mut(0).unwrap();
            sheet
                .set_cell_value_at(5, 1, CellValue::Number(4.0))
                .unwrap();
            sheet
                .set_cell_value_at(5, 2, CellValue::Number(10.0))
                .unwrap();
            sheet
                .set_cell_value_at(6, 1, CellValue::Number(8.0))
                .unwrap();
            sheet
                .set_cell_value_at(6, 2, CellValue::Number(3.0))
                .unwrap();
            sheet
                .set_cell_value_at(7, 1, CellValue::Number(3.0))
                .unwrap();
            sheet
                .set_cell_value_at(7, 2, CellValue::Number(6.0))
                .unwrap();
        }

        assert_eq!(
            eval_with_workbook("=OFFSET(D3,3,-2,1,1)", &workbook).unwrap(),
            FormulaValue::Number(4.0)
        );
        assert_eq!(
            eval_with_workbook("=SUM(OFFSET(D3:F5,3,-2,3,3))", &workbook).unwrap(),
            FormulaValue::Number(34.0)
        );
        assert_eq!(
            eval_with_workbook("=OFFSET(D3,-3,-3)", &workbook).unwrap(),
            FormulaValue::Error(CellError::Ref)
        );
        assert_eq!(
            eval_with_workbook("=OFFSET(D3,\"x\",0)", &workbook).unwrap(),
            FormulaValue::Error(CellError::Value)
        );
        assert_eq!(
            eval_with_workbook("=OFFSET(D3,0,0,0,1)", &workbook).unwrap(),
            FormulaValue::Error(CellError::Ref)
        );
        assert_eq!(
            eval_with_workbook("=OFFSET(1/0,0,0)", &workbook).unwrap(),
            FormulaValue::Error(CellError::Div0)
        );
    }

    // DOCS-BASED TESTS

    #[test]
    fn test_index_docs() {
        // Docs Example 1: A2:B3 = {Apples,Lemons;Bananas,Pears}
        // =INDEX(A2:B3,2,2) -> Pears
        assert_eq!(
            eval("=INDEX({\"Apples\",\"Lemons\";\"Bananas\",\"Pears\"},2,2)").unwrap(),
            FormulaValue::String("Pears".into())
        );
        // =INDEX(A2:B3,2,1) -> Bananas
        assert_eq!(
            eval("=INDEX({\"Apples\",\"Lemons\";\"Bananas\",\"Pears\"},2,1)").unwrap(),
            FormulaValue::String("Bananas".into())
        );
        // Docs Example 2: =INDEX({1,2;3,4},0,2) -> column {2;4}
        assert_eq!(
            eval("=INDEX({1,2;3,4},0,2)").unwrap(),
            FormulaValue::Array {
                data: vec![
                    vec![FormulaValue::Number(2.0)],
                    vec![FormulaValue::Number(4.0)],
                ]
                .into(),
                source: None
            }
        );
        assert_eq!(
            eval("=INDEX({1,2,3;4,5,6},0,0)").unwrap(),
            eval("={1,2,3;4,5,6}").unwrap() // Zeros select every row and column
        );
        // Docs Reference form: Fruits/Price/Count table
        // =INDEX(..., 2, 3) -> 38 (Bananas count)
        assert_eq!(
            eval("=INDEX({\"Apples\",0.69,40;\"Bananas\",0.34,38;\"Lemons\",0.55,15;\"Oranges\",0.25,25;\"Pears\",0.59,40},2,3)").unwrap(),
            FormulaValue::Number(38.0)
        );
    }

    #[test]
    fn test_index_two_arg_vector_lookup() {
        // Two-arg INDEX on a single-row vector: position selects column
        // =INDEX({10,20,30,40}, 3) -> 30
        assert_eq!(
            eval("=INDEX({10,20,30,40},3)").unwrap(),
            FormulaValue::Number(30.0)
        );

        // Two-arg INDEX on a single-column vector: position selects row
        // =INDEX({10;20;30;40}, 3) -> 30
        assert_eq!(
            eval("=INDEX({10;20;30;40},3)").unwrap(),
            FormulaValue::Number(30.0)
        );

        // Two-arg INDEX with cell range reference (single row)
        {
            let mut workbook = Workbook::new();
            {
                let sheet = workbook.worksheet_mut(0).unwrap();
                // A1:L1 = months 1..12
                for i in 0u16..12 {
                    sheet
                        .set_cell_value_at(0, i, CellValue::Number((i + 1) as f64))
                        .unwrap();
                }
                // A2:L2 = values 10,20,...120
                for i in 0u16..12 {
                    sheet
                        .set_cell_value_at(1, i, CellValue::Number(((i + 1) * 10) as f64))
                        .unwrap();
                }
            }
            // INDEX($A$2:$L$2, 3) should return 30 (3rd column)
            assert_eq!(
                eval_with_workbook("=INDEX($A$2:$L$2,3)", &workbook).unwrap(),
                FormulaValue::Number(30.0)
            );
            // INDEX($A$2:$L$2, MATCH(3,$A$1:$L$1,0)) should also return 30
            assert_eq!(
                eval_with_workbook("=INDEX($A$2:$L$2,MATCH(3,$A$1:$L$1,0))", &workbook).unwrap(),
                FormulaValue::Number(30.0)
            );
        }

        // Two-arg INDEX with cell range reference (single column)
        {
            let mut workbook = Workbook::new();
            {
                let sheet = workbook.worksheet_mut(0).unwrap();
                // A1:A4 = {10;20;30;40}
                for i in 0u32..4 {
                    sheet
                        .set_cell_value_at(i, 0, CellValue::Number(((i + 1) * 10) as f64))
                        .unwrap();
                }
            }
            assert_eq!(
                eval_with_workbook("=INDEX($A$1:$A$4,3)", &workbook).unwrap(),
                FormulaValue::Number(30.0)
            );
        }

        // position=0 on single row: return entire row vector
        assert_eq!(
            eval("=INDEX({10,20,30},0)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(10.0), n(20.0), n(30.0)]].into(),
                source: None,
            }
        );

        // position=0 on single column: return entire column vector
        assert_eq!(
            eval("=INDEX({10;20;30},0)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(10.0)], vec![n(20.0)], vec![n(30.0)]].into(),
                source: None,
            }
        );

        // Out of bounds
        assert_eq!(
            eval("=INDEX({10,20,30},5)").unwrap(),
            FormulaValue::Error(CellError::Ref)
        );
        assert_eq!(
            eval("=INDEX({10;20;30},5)").unwrap(),
            FormulaValue::Error(CellError::Ref)
        );

        // 2D array with only row_num: returns entire row (col_num defaults to 0)
        assert_eq!(
            eval("=INDEX({1,2,3;4,5,6},2)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(4.0), n(5.0), n(6.0)]].into(),
                source: None,
            }
        );

        // 1x1 array: rows==1 wins, so position=1 -> (1,1) -> scalar
        assert_eq!(eval("=INDEX({42},1)").unwrap(), FormulaValue::Number(42.0));

        // 3-arg form on single-row vector still works
        assert_eq!(
            eval("=INDEX({10,20,30,40},1,3)").unwrap(),
            FormulaValue::Number(30.0)
        );
    }

    #[test]
    fn test_match_docs() {
        // Docs data: {25;38;40;41} (ascending)
        // =MATCH(39,{25;38;40;41},1) -> 2 (largest value <= 39 is 38, at position 2)
        assert_eq!(
            eval("=MATCH(39,{25;38;40;41},1)").unwrap(),
            FormulaValue::Number(2.0)
        );
        // =MATCH(41,{25;38;40;41},0) -> 4 (exact match at position 4)
        assert_eq!(
            eval("=MATCH(41,{25;38;40;41},0)").unwrap(),
            FormulaValue::Number(4.0)
        );
        // =MATCH(40,{25;38;40;41},-1) -> #N/A (values not in descending order)
        assert_eq!(
            eval("=MATCH(40,{25;38;40;41},-1)").unwrap(),
            FormulaValue::Error(CellError::Na)
        );
        // Docs Remarks: MATCH("b",{"a","b","c"},0) -> 2
        assert_eq!(
            eval("=MATCH(\"b\",{\"a\",\"b\",\"c\"},0)").unwrap(),
            FormulaValue::Number(2.0)
        );
    }

    #[test]
    fn test_vlookup_docs() {
        // Example 1: =VLOOKUP("Fontana",B2:E7,2,FALSE) → "Olivier"
        assert_eq!(
            eval(concat!(
                r#"=VLOOKUP("Fontana",{"Davis","Sara";"Fontana","Olivier";"#,
                r#""Leal","Ana";"Sousa","Pedro";"Burke","James";"Baran","Kim"},2,FALSE)"#
            ))
            .unwrap(),
            FormulaValue::String("Olivier".into())
        );
        // Example 2: =VLOOKUP(102,A2:C7,2,FALSE) → "Fontana"
        assert_eq!(
            eval(concat!(
                r#"=VLOOKUP(102,{101,"Davis";102,"Fontana";103,"Leal";"#,
                r#"104,"Sousa";105,"Burke";106,"Baran"},2,FALSE)"#
            ))
            .unwrap(),
            FormulaValue::String("Fontana".into())
        );
        // Example 3: IF(VLOOKUP(103,...,2)="Souse","Located","Not found") → "Not found"
        assert_eq!(
            eval(concat!(
                r#"=IF(VLOOKUP(103,{101,"Davis";102,"Fontana";103,"Leal";"#,
                r#"104,"Sousa";105,"Burke";106,"Baran"},2,FALSE)="Souse","Located","Not found")"#
            ))
            .unwrap(),
            FormulaValue::String("Not found".into())
        );
        // Example 5: IF(ISNA(VLOOKUP(105,...))=TRUE,"Employee not found",VLOOKUP(105,...)) → "Burke"
        assert_eq!(
            eval(concat!(
                r#"=IF(ISNA(VLOOKUP(105,{101,"Davis";102,"Fontana";103,"Leal";"#,
                r#"104,"Sousa";105,"Burke";106,"Baran"},2,FALSE))=TRUE,"#,
                r#""Employee not found","#,
                r#"VLOOKUP(105,{101,"Davis";102,"Fontana";103,"Leal";"#,
                r#"104,"Sousa";105,"Burke";106,"Baran"},2,FALSE))"#
            ))
            .unwrap(),
            FormulaValue::String("Burke".into())
        );
    }

    #[test]
    fn test_hlookup_docs() {
        // Example 1: =HLOOKUP("Axles",table,2,TRUE) → 4
        assert_eq!(
            eval(r#"=HLOOKUP("Axles",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},2,TRUE)"#)
                .unwrap(),
            FormulaValue::Number(4.0)
        );
        // Example 2: =HLOOKUP("Bearings",table,3,FALSE) → 7
        assert_eq!(
            eval(
                r#"=HLOOKUP("Bearings",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},3,FALSE)"#
            )
            .unwrap(),
            FormulaValue::Number(7.0)
        );
        // Example 3: =HLOOKUP("B",table,3,TRUE) → 5 (approx match, Axles < B)
        assert_eq!(
            eval(r#"=HLOOKUP("B",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},3,TRUE)"#)
                .unwrap(),
            FormulaValue::Number(5.0)
        );
        // Example 4: =HLOOKUP("Bolts",table,4) → 11 (range_lookup default TRUE)
        assert_eq!(
            eval(r#"=HLOOKUP("Bolts",{"Axles","Bearings","Bolts";4,4,9;5,7,10;6,8,11},4)"#)
                .unwrap(),
            FormulaValue::Number(11.0)
        );
        // Example 5: =HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE) → "c"
        assert_eq!(
            eval(r#"=HLOOKUP(3,{1,2,3;"a","b","c";"d","e","f"},2,TRUE)"#).unwrap(),
            FormulaValue::String("c".into())
        );
    }

    #[test]
    fn test_xlookup_docs() {
        // Example 1: exact match country → phone code
        assert_eq!(
            eval(concat!(
                r#"=XLOOKUP("Brazil","#,
                r#"{"China","India","United States","Indonesia","Brazil"},"#,
                r#"{86,91,1,62,55})"#
            ))
            .unwrap(),
            FormulaValue::Number(55.0)
        );
        // Example 3: if_not_found
        assert_eq!(
            eval(concat!(
                r#"=XLOOKUP("NotFound","#,
                r#"{"China","India","United States","Indonesia","Brazil"},"#,
                r#"{86,91,1,62,55},"#,
                r#""Employee not found")"#
            ))
            .unwrap(),
            FormulaValue::String("Employee not found".into())
        );
        // Example 4: match_mode=1 (next larger): 25000 → 40125 threshold → 0.12 rate
        assert_eq!(
            eval(concat!(
                "=XLOOKUP(25000,",
                "{9875,40125,85525,163300,207350,518400},",
                "{0.10,0.12,0.22,0.24,0.32,0.35},",
                "0,1,1)"
            ))
            .unwrap(),
            FormulaValue::Number(0.12)
        );
        // Default: #N/A when no match
        assert_eq!(
            eval(r#"=XLOOKUP("xyz",{"a","b","c"},{1,2,3})"#).unwrap(),
            FormulaValue::Error(CellError::Na)
        );
    }

    #[test]
    fn test_xmatch_docs() {
        // Example 1: match_mode=1, "Gra" → next largest "Grape" at position 2
        assert_eq!(
            eval(r#"=XMATCH("Gra",{"Apple","Grape","Lemon","Orange","Peach"},1)"#).unwrap(),
            FormulaValue::Number(2.0)
        );
        // Example 2: match_mode=1, bonus threshold 35000 among ascending sales
        assert_eq!(
            eval("=XMATCH(35000,{10000,20000,30000,40000,50000,60000,70000},1)").unwrap(),
            FormulaValue::Number(4.0)
        );
        // Example 4: exact match, 4 in {5,4,3,2,1} → position 2
        assert_eq!(
            eval("=XMATCH(4,{5,4,3,2,1})").unwrap(),
            FormulaValue::Number(2.0)
        );
        // Example 4: match_mode=1 (next largest), 4.5 in {5,4,3,2,1} → 5 at position 1
        assert_eq!(
            eval("=XMATCH(4.5,{5,4,3,2,1},1)").unwrap(),
            FormulaValue::Number(1.0)
        );
    }

    #[test]
    fn test_sequence_docs() {
        // Docs: =SEQUENCE(4,5) → 4×5 array, 1..20
        assert_eq!(
            eval("=SEQUENCE(4,5)").unwrap(),
            FormulaValue::Array {
                data: vec![
                    vec![n(1.0), n(2.0), n(3.0), n(4.0), n(5.0)],
                    vec![n(6.0), n(7.0), n(8.0), n(9.0), n(10.0)],
                    vec![n(11.0), n(12.0), n(13.0), n(14.0), n(15.0)],
                    vec![n(16.0), n(17.0), n(18.0), n(19.0), n(20.0)],
                ]
                .into(),
                source: None
            }
        );
        // Docs: =SEQUENCE(4) → 4×1 column {1;2;3;4}
        assert_eq!(
            eval("=SEQUENCE(4)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(1.0)], vec![n(2.0)], vec![n(3.0)], vec![n(4.0)],].into(),
                source: None
            }
        );
        // Docs: =SEQUENCE(1,5) → 1×5 row {1,2,3,4,5}
        assert_eq!(
            eval("=SEQUENCE(1,5)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(1.0), n(2.0), n(3.0), n(4.0), n(5.0)],].into(),
                source: None
            }
        );
        // Docs: start and step: =SEQUENCE(4,1,2,2) → {2;4;6;8}
        assert_eq!(
            eval("=SEQUENCE(4,1,2,2)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(2.0)], vec![n(4.0)], vec![n(6.0)], vec![n(8.0)],].into(),
                source: None
            }
        );
        // Docs: descending: =SEQUENCE(10,1,100,-5)
        assert_eq!(
            eval("=SEQUENCE(3,1,100,-5)").unwrap(),
            FormulaValue::Array {
                data: vec![vec![n(100.0)], vec![n(95.0)], vec![n(90.0)],].into(),
                source: None
            }
        );
    }
}
