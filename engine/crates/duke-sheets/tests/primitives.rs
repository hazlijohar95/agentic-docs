//! Behaviour of ranges, names and spills across a whole workbook: what must be
//! recalculated, in which order, and what may never go wrong silently.

use duke_sheets::prelude::*;
use duke_sheets::{CalculationOptions, CellError, WorkbookCalculationExt};

fn workbook(cells: &[(&str, &str)]) -> Workbook {
    let mut workbook = Workbook::new();
    for (address, content) in cells {
        set(&mut workbook, address, content);
    }
    workbook.calculate().unwrap();
    workbook
}

fn set(workbook: &mut Workbook, address: &str, content: &str) {
    let sheet = workbook.worksheet_mut(0).unwrap();
    if content.starts_with('=') {
        sheet.set_cell_formula(address, content).unwrap();
    } else if let Ok(number) = content.parse::<f64>() {
        sheet.set_cell_value(address, number).unwrap();
    } else {
        sheet.set_cell_value(address, content).unwrap();
    }
}

/// Recalculate only what the last edits affect.
fn recalculate(workbook: &mut Workbook) {
    let options = CalculationOptions {
        force_full_calculation: false,
        ..Default::default()
    };
    workbook.calculate_with_options(&options).unwrap();
}

fn value(workbook: &Workbook, address: &str) -> CellValue {
    let address = CellAddress::parse(address).unwrap();
    let sheet = workbook.worksheet(0).unwrap();
    sheet
        .get_calculated_value_at(address.row, address.col)
        .cloned()
        .unwrap_or(CellValue::Empty)
}

fn number(workbook: &Workbook, address: &str) -> f64 {
    match value(workbook, address) {
        CellValue::Number(number) => number,
        other => panic!("{address} is {other:?}"),
    }
}

#[test]
fn whole_columns_count_the_cells_nobody_wrote() {
    let book = workbook(&[
        ("A1", "x"),
        ("A3", "y"),
        ("C1", "=COUNTBLANK(A:A)"),
        ("C2", "=COUNTIF(A:A,\"\")"),
        ("C3", "=COUNTIF(A:A,\"<>x\")"),
        ("C4", "=ROWS(A:A)"),
        ("C5", "=COLUMNS(1:1)"),
        ("C6", "=SUMPRODUCT((A:A=\"\")*1)"),
        ("C7", "=COUNTIFS(A:B,\"\")"),
    ]);
    assert_eq!(number(&book, "C1"), 1_048_574.0);
    assert_eq!(number(&book, "C2"), 1_048_574.0);
    assert_eq!(number(&book, "C3"), 1_048_575.0);
    assert_eq!(number(&book, "C4"), 1_048_576.0);
    assert_eq!(number(&book, "C5"), 16_384.0);
    assert_eq!(number(&book, "C6"), 1_048_574.0);
    assert_eq!(number(&book, "C7"), 2_097_150.0);
}

#[test]
fn whole_columns_and_rows_see_later_edits() {
    let mut book = workbook(&[
        ("A1", "1"),
        ("A2", "=A1*10"),
        ("C5", "=SUM(A:A)"),
        ("C6", "=SUM(2:2)"),
        ("C7", "=SUM($1:$1)"),
    ]);
    assert_eq!(
        (
            number(&book, "C5"),
            number(&book, "C6"),
            number(&book, "C7")
        ),
        (11.0, 10.0, 1.0)
    );
    set(&mut book, "A900", "5");
    set(&mut book, "Z2", "7");
    recalculate(&mut book);
    assert_eq!((number(&book, "C5"), number(&book, "C6")), (16.0, 17.0));
    set(&mut book, "A1", "2");
    recalculate(&mut book);
    assert_eq!(
        (
            number(&book, "C5"),
            number(&book, "C6"),
            number(&book, "C7")
        ),
        (27.0, 27.0, 2.0)
    );
}

#[test]
fn whole_rows_do_not_move_between_similar_formulas() {
    let book = workbook(&[
        ("A1", "1"),
        ("A2", "2"),
        ("A3", "3"),
        ("C10", "=SUM(2:2)"),
        ("C11", "=SUM(2:2)"),
        ("C12", "=SUM(3:3)"),
    ]);
    assert_eq!(
        (
            number(&book, "C10"),
            number(&book, "C11"),
            number(&book, "C12")
        ),
        (2.0, 2.0, 3.0)
    );
}

#[test]
fn names_are_part_of_the_calculation_order() {
    let mut book = Workbook::new();
    book.define_name("Rate", "=Sheet1!$D$9").unwrap();
    book.define_name("Sales", "=OFFSET(Sheet1!$B$1,0,0,COUNT(Sheet1!$B:$B),1)")
        .unwrap();
    book.define_name("Margin", "=LAMBDA(price,cost,(price-cost)/price)")
        .unwrap();
    // A1 comes first on the sheet, but needs D9 to be calculated before it.
    for (address, content) in [
        ("A1", "=Rate*2"),
        ("A2", "=SUM(Sales)"),
        ("A3", "=Margin(100,60)"),
        ("A4", "=Sheet1!Rate"),
        ("B1", "1"),
        ("B2", "2"),
        ("D9", "=D10+1"),
        ("D10", "4"),
    ] {
        set(&mut book, address, content);
    }
    book.calculate().unwrap();
    assert_eq!((number(&book, "A1"), number(&book, "A2")), (10.0, 3.0));
    assert_eq!((number(&book, "A3"), number(&book, "A4")), (0.4, 5.0));

    set(&mut book, "D10", "9");
    set(&mut book, "B3", "30");
    recalculate(&mut book);
    assert_eq!((number(&book, "A1"), number(&book, "A2")), (20.0, 33.0));

    book.named_ranges_mut();
    book.define_name("Extra", "=1").unwrap();
    recalculate(&mut book);
    assert_eq!(number(&book, "A1"), 20.0);
}

#[test]
fn computed_references_wait_for_their_cells() {
    let mut book = workbook(&[
        ("A1", "=INDIRECT(\"D\"&9)*2"),
        ("A2", "=SUM(OFFSET(D8,1,0,2,1))"),
        ("A3", "=A1+A2"),
        ("D9", "=D10+1"),
        ("D10", "4"),
    ]);
    assert_eq!(
        (
            number(&book, "A1"),
            number(&book, "A2"),
            number(&book, "A3")
        ),
        (10.0, 9.0, 19.0)
    );
    set(&mut book, "D10", "9");
    recalculate(&mut book);
    assert_eq!(
        (
            number(&book, "A1"),
            number(&book, "A2"),
            number(&book, "A3")
        ),
        (20.0, 19.0, 39.0)
    );
}

#[test]
fn formulas_follow_a_spill_that_grows_and_shrinks() {
    let mut book = workbook(&[
        ("A1", "=SUM(D2:D9)"),
        ("A2", "=A1+1"),
        ("A3", "=SUM(D1#)"),
        ("D1", "=SEQUENCE(F1)"),
        ("F1", "3"),
    ]);
    assert_eq!(
        (
            number(&book, "A1"),
            number(&book, "A2"),
            number(&book, "A3")
        ),
        (5.0, 6.0, 6.0)
    );
    set(&mut book, "F1", "4");
    recalculate(&mut book);
    assert_eq!(
        (
            number(&book, "A1"),
            number(&book, "A2"),
            number(&book, "A3")
        ),
        (9.0, 10.0, 10.0)
    );
    set(&mut book, "F1", "2");
    recalculate(&mut book);
    assert_eq!(
        (
            number(&book, "A1"),
            number(&book, "A2"),
            number(&book, "A3")
        ),
        (2.0, 3.0, 3.0)
    );
}

#[test]
fn a_whole_column_spills_as_far_as_it_has_values() {
    let book = workbook(&[
        ("A1", "1"),
        ("A2", "2"),
        ("C1", "=A:A"),
        ("E1", "=A:A*2"),
        ("G1", "=FILTER(A:A,A:A>1)"),
    ]);
    assert_eq!(number(&book, "C2"), 2.0);
    // A million zeros would follow, so say so instead of cutting them off.
    assert_eq!(value(&book, "E1"), CellValue::Error(CellError::Spill));
    assert_eq!(number(&book, "G1"), 2.0);
}

#[test]
fn a_formula_that_cannot_be_read_shows_an_error() {
    let mut book = workbook(&[("A1", "=1+1")]);
    let sheet = book.worksheet_mut(0).unwrap();
    sheet.set_cell_formula("A1", "=1+*2").unwrap();
    book.calculate().unwrap();
    assert_eq!(value(&book, "A1"), CellValue::Error(CellError::Name));
}

#[test]
fn subtotals_skip_other_subtotals() {
    let mut book = workbook(&[
        ("A1", "1"),
        ("A2", "2"),
        ("A3", "=SUBTOTAL(9,A1:A2)"),
        ("A4", "4"),
        ("A5", "=SUBTOTAL(9,A4:A4)"),
        ("A6", "=SUBTOTAL(9,A1:A5)"),
        ("A7", "=SUBTOTAL(109,A1:A5)"),
    ]);
    assert_eq!((number(&book, "A6"), number(&book, "A7")), (7.0, 7.0));
    book.worksheet_mut(0).unwrap().set_row_hidden(1, true);
    book.calculate().unwrap();
    assert_eq!((number(&book, "A6"), number(&book, "A7")), (7.0, 5.0));
}

#[test]
fn sorting_mixed_values_has_one_order() {
    let mut book = workbook(&[
        ("A1", "b"),
        ("A2", "3"),
        ("A3", "a"),
        ("A5", "1"),
        ("C1", "=SORT(A1:A5)"),
        ("D1", "=SORT(A1:A5,1,-1)"),
    ]);
    let text = |book: &Workbook, address| value(book, address);
    assert_eq!((number(&book, "C1"), number(&book, "C2")), (1.0, 3.0));
    assert_eq!(text(&book, "C3"), CellValue::from("a"));
    assert_eq!(text(&book, "D1"), CellValue::from("b"));
    assert_eq!(number(&book, "D4"), 1.0);
    recalculate(&mut book);
}
