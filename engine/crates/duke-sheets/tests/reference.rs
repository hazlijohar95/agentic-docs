//! Formulas checked against another spreadsheet's answers, not against our own.
//!
//! Every case runs through a whole-workbook calculation. To add one, enter the
//! formula in Google Sheets (or Excel) against the same data and record what it says.

use duke_sheets::prelude::*;

const CASES: &str = include_str!("fixtures/reference/google-sheets.tsv");

fn data_sheet(sheet: &mut Worksheet) {
    let rows = [
        (
            "4000",
            "Revenue",
            [Some(100.0), Some(110.0), Some(120.0)],
            4000.0,
        ),
        (
            "4100",
            "Revenue",
            [Some(50.0), Some(60.0), Some(70.0)],
            4100.0,
        ),
        ("5000", "Cost", [Some(30.0), Some(31.0), Some(32.0)], 5000.0),
        ("4100", "Cost", [Some(5.0), Some(6.0), Some(7.0)], 4100.0),
        ("abc", "Cost", [Some(1.0), Some(2.0), None], 9.0),
    ];
    for (col, heading) in ["Code", "Type", "Jan", "Feb", "Mar", "Number", "Mixed"]
        .iter()
        .enumerate()
    {
        sheet.set_cell_value_at(0, col as u16, *heading).unwrap();
    }
    for (index, (code, kind, months, number)) in rows.into_iter().enumerate() {
        let row = index as u32 + 1;
        sheet.set_cell_value_at(row, 0, code).unwrap();
        sheet.set_cell_value_at(row, 1, kind).unwrap();
        for (offset, month) in months.into_iter().enumerate() {
            if let Some(month) = month {
                sheet
                    .set_cell_value_at(row, 2 + offset as u16, month)
                    .unwrap();
            }
        }
        sheet.set_cell_value_at(row, 5, number).unwrap();
    }
    sheet.set_cell_value_at(1, 6, 10.0).unwrap();
    sheet.set_cell_value_at(2, 6, "x").unwrap();
    sheet.set_cell_value_at(3, 6, true).unwrap();
    sheet.set_cell_value_at(5, 6, "5").unwrap();
}

fn agrees(actual: &CellValue, expected: &str, tolerance: f64) -> bool {
    match (actual, expected.parse::<f64>()) {
        (CellValue::Number(actual), Ok(expected)) => {
            (actual - expected).abs() <= tolerance.max(expected.abs() * 1e-12)
        }
        (CellValue::Number(_), Err(_)) | (_, Ok(_)) => false,
        (other, Err(_)) => other.to_string() == expected,
    }
}

#[test]
fn matches_the_reference_answers() {
    let mut workbook = Workbook::new();
    workbook.worksheet_mut(0).unwrap().set_name("Data");
    data_sheet(workbook.worksheet_mut(0).unwrap());
    let sheet = workbook.add_worksheet_with_name("Cases").unwrap();

    let cases: Vec<(&str, &str, f64)> = CASES
        .lines()
        .filter(|line| line.starts_with('='))
        .map(|line| {
            let mut fields = line.split('\t');
            let formula = fields.next().unwrap();
            let expected = fields.next().expect("an expected answer");
            let tolerance = fields
                .next()
                .and_then(|field| field.parse().ok())
                .unwrap_or(0.0);
            (formula, expected, tolerance)
        })
        .collect();
    for (row, (formula, ..)) in cases.iter().enumerate() {
        // A result that wrongly spills must not overwrite the next case.
        let sheet = workbook.worksheet_mut(sheet).unwrap();
        sheet
            .set_cell_formula_at(row as u32 * 20, 0, formula)
            .unwrap();
    }
    workbook.calculate().unwrap();

    let sheet = workbook.worksheet(sheet).unwrap();
    let wrong: Vec<String> = cases
        .iter()
        .enumerate()
        .filter_map(|(row, (formula, expected, tolerance))| {
            let actual = sheet
                .get_calculated_value_at(row as u32 * 20, 0)
                .cloned()
                .unwrap_or(CellValue::Empty);
            (!agrees(&actual, expected, *tolerance))
                .then(|| format!("{formula}\n    expected {expected}, got {actual}"))
        })
        .collect();
    assert!(
        wrong.is_empty(),
        "{} of {} wrong:\n{}",
        wrong.len(),
        cases.len(),
        wrong.join("\n")
    );
}
