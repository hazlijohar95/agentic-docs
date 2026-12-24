//! Work out every formula from the values saved around it, and list the results that
//! differ from the saved ones. Each formula stands alone, so one failure stays one line.
//!
//! `cargo run --release --example compare_saved -- file.xlsx other.xls`

use duke_sheets::prelude::*;
use duke_sheets_formula::{evaluate, parse_formula, EvaluationContext, FormulaValue};
use std::panic::{catch_unwind, AssertUnwindSafe};

fn same(saved: &CellValue, here: &FormulaValue) -> bool {
    match (saved, here) {
        (CellValue::Number(a), FormulaValue::Number(b)) => (a - b).abs() <= 1e-9 * a.abs().max(1.0),
        (CellValue::Number(a), FormulaValue::Empty) => *a == 0.0,
        (CellValue::String(a), FormulaValue::String(b)) => a.as_str() == b.as_str(),
        (CellValue::Boolean(a), FormulaValue::Boolean(b)) => a == b,
        (CellValue::Error(a), FormulaValue::Error(b)) => a == b,
        // Empty text and an unsaved result look alike.
        (CellValue::Empty, FormulaValue::String(text)) => text.is_empty(),
        (CellValue::Empty, FormulaValue::Empty) => true,
        _ => false,
    }
}

fn compare(path: &str) -> std::result::Result<(usize, Vec<String>), String> {
    let book = Workbook::open(path).map_err(|error| error.to_string())?;
    let (mut total, mut wrong) = (0, Vec::new());
    for (index, sheet) in book.worksheets().enumerate() {
        for (row, col, text) in sheet.formula_cells() {
            if sheet
                .formula_data_at(row, col)
                .is_some_and(|formula| formula.is_data_table())
            {
                continue;
            }
            total += 1;
            let saved = sheet.get_value_at(row, col);
            let context = EvaluationContext::new(Some(&book), index, row, col);
            let here = match parse_formula(text) {
                Ok(formula) => evaluate(&formula, &context)
                    .unwrap_or_else(|error| FormulaValue::String(format!("{error}"))),
                Err(error) => FormulaValue::String(format!("unreadable: {error}")),
            };
            let first = match here {
                FormulaValue::Array { ref data, .. } => data
                    .first()
                    .and_then(|row| row.first())
                    .cloned()
                    .unwrap_or(FormulaValue::Empty),
                value => value,
            };
            if !same(&saved, &first) {
                let cell = CellAddress::new(row, col);
                wrong.push(format!(
                    "{}!{cell} {text}\tsaved {saved:?}\there {first:?}",
                    sheet.name()
                ));
            }
        }
    }
    Ok((total, wrong))
}

fn main() {
    for path in std::env::args().skip(1) {
        match catch_unwind(AssertUnwindSafe(|| compare(&path))) {
            Ok(Ok((total, wrong))) => {
                println!("FILE\t{path}\t{total} formulas\t{} differ", wrong.len());
                wrong
                    .iter()
                    .for_each(|line| println!("  {}", line.replace('\n', "\\n")));
            }
            Ok(Err(error)) => println!("ERROR\t{path}\t{error}"),
            Err(_) => println!("PANIC\t{path}"),
        }
    }
}
