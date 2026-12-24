//! Sheet names in formulas, and references to the same cells on several sheets: `SUM(Jan:Dec!B5)`.
//!
//! The parser keeps both names as one, `Jan:Dec`, which no sheet can be called.

use duke_sheets_core::Workbook;

use crate::ast::FormulaExpr;
use crate::evaluator::EvaluationContext;
use crate::parser::is_cell_reference;

/// A sheet name as a formula spells it: `Costs`, but `'Q1'` and `'Bob''s sheet'`.
pub fn quoted(name: &str) -> String {
    // `Jan:Dec` is every sheet from one to the other.
    if name.split(':').any(needs_quoting) {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

/// Whether a formula has to quote the name: it isn't a word, or it could be a cell.
pub(crate) fn needs_quoting(name: &str) -> bool {
    let is_word = |c: char| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?');
    let upper = name.to_uppercase();
    // `R1C1`, `R2`, `C` and the like are cells in the other notation.
    let row_and_col = upper
        .strip_prefix('R')
        .map(|rest| rest.trim_start_matches(|c: char| c.is_ascii_digit()))
        .unwrap_or(&upper);
    let is_r1c1 = !upper.is_empty()
        && row_and_col
            .strip_prefix('C')
            .unwrap_or(row_and_col)
            .bytes()
            .all(|byte| byte.is_ascii_digit());
    name.is_empty()
        || !name.chars().all(is_word)
        || name.starts_with(|c: char| c.is_ascii_digit() || matches!(c, '.' | '?'))
        || matches!(upper.as_str(), "TRUE" | "FALSE")
        || is_r1c1
        || is_cell_reference(name)
}

/// Functions that take any number of values and don't mind which argument they are in.
const TAKE_SEVERAL_SHEETS: &[&str] = &[
    "AVERAGE", "AVERAGEA", "CONCAT", "COUNT", "COUNTA", "DEVSQ", "GEOMEAN", "HARMEAN", "HSTACK",
    "KURT", "MAX", "MAXA", "MEDIAN", "MIN", "MINA", "PRODUCT", "SKEW", "SKEW.P", "STDEV",
    "STDEV.P", "STDEV.S", "STDEVA", "STDEVP", "STDEVPA", "SUM", "SUMSQ", "TEXTJOIN", "VAR",
    "VAR.P", "VAR.S", "VARA", "VARP", "VARPA", "VSTACK",
];

/// The same reference on each sheet from the first to the last, or `None` for any other
/// expression.
pub fn each_sheet(expr: &FormulaExpr, workbook: &Workbook) -> Option<Vec<FormulaExpr>> {
    let name = match expr {
        FormulaExpr::CellRef(cell) => cell.sheet.as_deref()?,
        FormulaExpr::RangeRef(range) => range.sheet.as_deref()?,
        _ => return None,
    };
    let (first, last) = name.split_once(':')?;
    let position = |name: &str| {
        workbook
            .worksheets()
            .position(|sheet| sheet.name().to_lowercase() == name.to_lowercase())
    };
    let (first, last) = (position(first)?, position(last)?);
    let sheets = workbook
        .worksheets()
        .take(first.max(last) + 1)
        .skip(first.min(last));
    Some(
        sheets
            .map(|sheet| {
                let mut on_sheet = expr.clone();
                match &mut on_sheet {
                    FormulaExpr::CellRef(cell) => cell.sheet = Some(sheet.name().to_string()),
                    FormulaExpr::RangeRef(range) => range.sheet = Some(sheet.name().to_string()),
                    _ => {}
                }
                on_sheet
            })
            .collect(),
    )
}

/// Arguments with one for each sheet, or `None` when there is nothing to spread out.
pub(crate) fn spread(
    function: &str,
    args: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> Option<Vec<FormulaExpr>> {
    let several = |arg: &FormulaExpr| match arg {
        FormulaExpr::CellRef(_) | FormulaExpr::RangeRef(_) => each_sheet(arg, ctx.workbook?),
        FormulaExpr::NameRef(name) if ctx.local(name).is_none() => {
            each_sheet(&ctx.named_formula(name)?.ok()?, ctx.workbook?)
        }
        _ => None,
    };
    if !args.iter().any(|arg| several(arg).is_some()) || !TAKE_SEVERAL_SHEETS.contains(&function) {
        return None;
    }
    Some(
        args.iter()
            .flat_map(|arg| several(arg).unwrap_or_else(|| vec![arg.clone()]))
            .collect(),
    )
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn quotes_names_that_could_be_something_else() {
        for name in [
            "Costs",
            "P_L",
            "Q1x",
            "Расходы",
            "Summary2024",
            "Rent",
            "Cost",
            "Rate",
        ] {
            assert_eq!(quoted(name), name);
        }
        for name in [
            "Q1",
            "FY24",
            "R1C1",
            "R",
            "c5",
            "2024",
            "P&L",
            "Cash flow",
            "a-b",
            "TRUE",
            "",
        ] {
            assert_eq!(quoted(name), format!("'{name}'"));
        }
        assert_eq!(quoted("Bob's"), "'Bob''s'");
    }
}
