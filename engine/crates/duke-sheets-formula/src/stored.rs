//! What files record about formulas besides their text: which are array formulas, which
//! belong to a data table, and which take one cell from a range.

use std::collections::{BTreeMap, HashMap, HashSet};

use duke_sheets_core::{CellRange, Workbook};

use crate::ast::FormulaExpr;
use crate::file_text::{mark_intersections, works_on_arrays};
use crate::parser::parse_formula;

/// Defined names that stand for more than one cell, in capitals.
fn names_of_ranges(workbook: &Workbook) -> HashSet<String> {
    let several = |formula: &FormulaExpr| match formula {
        FormulaExpr::RangeRef(range) => range.range.start != range.range.end,
        FormulaExpr::StructuredRef(_) => true,
        FormulaExpr::Function { name, .. } => matches!(
            name.to_ascii_uppercase().as_str(),
            "OFFSET" | "INDEX" | "INDIRECT"
        ),
        FormulaExpr::BinaryOp { .. } => {
            formula.any(&mut |part| matches!(part, FormulaExpr::RangeRef(_)))
        }
        _ => false,
    };
    workbook
        .named_ranges()
        .iter()
        .filter(|name| {
            let text = name.refers_to.trim_start_matches('=');
            parse_formula(&format!("={text}")).is_ok_and(|formula| several(&formula))
        })
        .map(|name| name.name.to_uppercase())
        .collect()
}

/// The formulas of one sheet that files store in a special way.
#[derive(Debug, Default)]
pub struct SheetFormulas {
    /// Cells whose formula is an array formula.
    pub arrays: HashSet<(u32, u16)>,
    /// Cells of data tables. The first cell of a table has its range, the others `None`.
    pub data_tables: HashMap<(u32, u16), Option<CellRange>>,
}

/// Sort out the formulas of every sheet, for writing them.
pub fn sheet_formulas(workbook: &Workbook) -> Vec<SheetFormulas> {
    let ranges = names_of_ranges(workbook);
    let is_range = |name: &str| ranges.contains(&name.to_uppercase());
    workbook
        .worksheets()
        .map(|sheet| {
            let mut formulas = SheetFormulas::default();
            let mut table_cells: BTreeMap<(u32, u16), &str> = BTreeMap::new();
            for (row, col, text) in sheet.formula_cells() {
                let stored = sheet.formula_data_at(row, col);
                if stored.is_some_and(|formula| formula.is_data_table()) {
                    table_cells.insert((row, col), text);
                } else if stored.is_some_and(|formula| formula.is_array_formula())
                    || parse_formula(text).is_ok_and(|formula| works_on_arrays(&formula, &is_range))
                {
                    formulas.arrays.insert((row, col));
                }
            }
            formulas.data_tables = data_tables(&table_cells);
            formulas
        })
        .collect()
}

/// Find the rectangles of cells that share the same inputs.
fn data_tables(cells: &BTreeMap<(u32, u16), &str>) -> HashMap<(u32, u16), Option<CellRange>> {
    let mut found = HashMap::new();
    for (&(row, col), text) in cells {
        if found.contains_key(&(row, col)) {
            continue;
        }
        let same = |row: u32, col: u16| {
            cells.get(&(row, col)) == Some(text) && !found.contains_key(&(row, col))
        };
        let mut last_col = col;
        while same(row, last_col + 1) {
            last_col += 1;
        }
        let mut last_row = row;
        while (col..=last_col).all(|col| same(last_row + 1, col)) {
            last_row += 1;
        }
        for row in row..=last_row {
            found.extend((col..=last_col).map(|col| ((row, col), None)));
        }
        found.insert(
            (row, col),
            Some(CellRange::from_indices(row, col, last_row, last_col)),
        );
    }
    found
}

/// Files leave it to the reader to know that an ordinary formula takes one cell from a
/// range. Say so in the formula, as Excel does.
pub fn mark_intersections_in(workbook: &mut Workbook) {
    let ranges = names_of_ranges(workbook);
    let is_range = |name: &str| ranges.contains(&name.to_uppercase());
    for index in 0..workbook.sheet_count() {
        let sheet = workbook
            .worksheet_mut(index)
            .expect("index is below the sheet count");
        let changed: Vec<(u32, u16, String)> = sheet
            .formula_cells()
            .filter(|&(row, col, _)| {
                sheet
                    .formula_data_at(row, col)
                    .is_some_and(|formula| !formula.is_array_formula() && !formula.is_data_table())
            })
            .filter_map(|(row, col, text)| {
                let marked = mark_intersections(text, &is_range);
                (marked != text).then_some((row, col, marked))
            })
            .collect();
        for (row, col, text) in changed {
            if let Some(formula) = sheet.formula_data_at_mut(row, col) {
                formula.text = text;
            }
        }
    }
}
