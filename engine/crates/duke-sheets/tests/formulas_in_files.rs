//! Formulas have to mean the same in Excel after saving, and here after opening.

use duke_sheets::prelude::*;
use duke_sheets::{WorkbookCalculationExt, XlsxReader, XlsxWriter};
use duke_sheets_core::{CellRange, ExternalBook, ExternalSheet, PageSetup, Table, TableColumn};
use std::io::{Cursor, Read, Write};

fn save(workbook: &Workbook) -> Vec<u8> {
    let mut file = Cursor::new(Vec::new());
    XlsxWriter::write(workbook, &mut file).unwrap();
    file.into_inner()
}

fn part(file: &[u8], name: &str) -> String {
    let mut text = String::new();
    zip::ZipArchive::new(Cursor::new(file))
        .unwrap()
        .by_name(name)
        .unwrap()
        .read_to_string(&mut text)
        .unwrap();
    text
}

/// The same file with the first sheet's cells replaced, as another program wrote them.
fn with_sheet_data(file: &[u8], cells: &str) -> Vec<u8> {
    let mut old = zip::ZipArchive::new(Cursor::new(file)).unwrap();
    let mut new = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..old.len() {
        let mut entry = old.by_index(index).unwrap();
        let name = entry.name().to_string();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        if name == "xl/worksheets/sheet1.xml" {
            let text = String::from_utf8(bytes).unwrap();
            let start = text.find("<sheetData").unwrap();
            let end = text.find("</sheetData>").map_or_else(
                || text[start..].find("/>").unwrap() + start + 2,
                |at| at + 12,
            );
            bytes = format!(
                "{}<sheetData>{cells}</sheetData>{}",
                &text[..start],
                &text[end..]
            )
            .into_bytes();
        }
        new.start_file(name, zip::write::SimpleFileOptions::default())
            .unwrap();
        new.write_all(&bytes).unwrap();
    }
    new.finish().unwrap().into_inner()
}

fn formula(workbook: &Workbook, row: u32, col: u16) -> &str {
    workbook
        .worksheet(0)
        .unwrap()
        .get_formula_at(row, col)
        .unwrap()
}

fn number(workbook: &Workbook, row: u32, col: u16) -> f64 {
    let value = workbook.worksheet(0).unwrap().get_value_at(row, col);
    value
        .as_number()
        .unwrap_or_else(|| panic!("({row}, {col}) is {value:?}"))
}

#[test]
fn formulas_come_back_as_they_were_written() {
    let formulas = [
        "=LET(x,2,y,x+1,x*y)",
        "=SUM(IF(A1:A3>1,A1:A3))",
        "=SUM(FILTER(A1:A3,A1:A3>1))",
        "=XLOOKUP(2,A1:A3,A1:A3)",
        "=SUM(D1#)",
        "=REDUCE(0,A1:A3,LAMBDA(a,b,a+b))",
        "=SUMIFS(A:A,A:A,\">1\")",
        "=@A:A*2",
    ];
    let mut book = Workbook::new();
    let sheet = book.worksheet_mut(0).unwrap();
    for row in 0..3 {
        sheet
            .set_cell_value_at(row, 0, f64::from(row) + 1.0)
            .unwrap();
    }
    sheet.set_cell_formula("D1", "=SEQUENCE(3)").unwrap();
    for (row, text) in formulas.iter().enumerate() {
        // `@A:A` reads its own row, so it has to stand next to a value.
        let row = if text.starts_with("=@") {
            2
        } else {
            row as u32 + 10
        };
        sheet.set_cell_formula_at(row, 1, text).unwrap();
    }
    book.calculate().unwrap();
    let expected: Vec<f64> = (0..7).map(|row| number(&book, row + 10, 1)).collect();
    assert_eq!(expected, [6.0, 5.0, 5.0, 2.0, 6.0, 6.0, 5.0]);

    let file = save(&book);
    let xml = part(&file, "xl/worksheets/sheet1.xml");
    for stored in [
        "<f t=\"array\" ref=\"B12\">SUM(IF(A1:A3&gt;1,A1:A3))</f>",
        "_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x+1,_xlpm.x*_xlpm.y)",
        "SUM(_xlfn.ANCHORARRAY(D1))",
        "<f>SUMIFS(A:A,A:A,\"&gt;1\")</f>",
        "<f>A:A*2</f>",
    ] {
        assert!(
            xml.contains(stored) || xml.replace("&quot;", "\"").contains(stored),
            "{stored} is not in {xml}"
        );
    }

    let mut again = XlsxReader::read(Cursor::new(&file)).unwrap();
    again.calculate().unwrap();
    for (row, text) in formulas.iter().take(7).enumerate() {
        assert_eq!(formula(&again, row as u32 + 10, 1), *text);
        assert_eq!(number(&again, row as u32 + 10, 1), expected[row]);
    }
    assert_eq!(formula(&again, 2, 1), "=@A:A*2");
    assert_eq!(number(&again, 2, 1), 6.0);
}

#[test]
fn names_and_rules_are_stored_the_same_way() {
    let mut book = Workbook::new();
    book.define_name("Margin", "=LAMBDA(price,cost,(price-cost)/price)")
        .unwrap();
    book.worksheet_mut(0)
        .unwrap()
        .set_cell_formula("A1", "=Margin(100,60)")
        .unwrap();
    book.calculate().unwrap();
    let file = save(&book);
    let xml = part(&file, "xl/workbook.xml");
    assert!(
        xml.contains("_xlfn.LAMBDA(_xlpm.price,_xlpm.cost,(_xlpm.price-_xlpm.cost)/_xlpm.price)"),
        "{xml}"
    );
    let mut again = XlsxReader::read(Cursor::new(&file)).unwrap();
    again.calculate().unwrap();
    assert_eq!(number(&again, 0, 0), 0.4);
}

#[test]
fn a_spill_saved_by_excel_still_spills() {
    let cells = r#"<row r="1"><c r="A1" cm="1"><f t="array" ref="A1:A3">_xlfn.SEQUENCE(B1)</f><v>1</v></c><c r="B1"><v>3</v></c></row>
        <row r="2"><c r="A2"><v>2</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>"#;
    let file = with_sheet_data(&save(&Workbook::new()), cells);
    let mut book = XlsxReader::read(Cursor::new(&file)).unwrap();
    assert_eq!(formula(&book, 0, 0), "=SEQUENCE(B1)");
    assert_eq!(number(&book, 2, 0), 3.0);
    book.calculate().unwrap();
    assert_eq!(number(&book, 2, 0), 3.0);
    book.worksheet_mut(0)
        .unwrap()
        .set_cell_value("B1", 2.0)
        .unwrap();
    book.calculate().unwrap();
    assert_eq!(number(&book, 1, 0), 2.0);
    assert!(book.worksheet(0).unwrap().get_value_at(2, 0).is_empty());
}

#[test]
fn an_older_formula_takes_the_cell_beside_it() {
    let cells = r#"<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A:A*2</f><v>10</v></c></row>
        <row r="2"><c r="A2"><v>7</v></c><c r="B2"><f>A1:A9*2</f><v>14</v></c></row>"#;
    let file = with_sheet_data(&save(&Workbook::new()), cells);
    let mut book = XlsxReader::read(Cursor::new(&file)).unwrap();
    book.calculate().unwrap();
    assert_eq!((number(&book, 0, 1), number(&book, 1, 1)), (10.0, 14.0));
    assert_eq!(formula(&book, 1, 1), "=@A1:A9*2");
}

#[test]
fn spilled_cells_keep_their_formatting() {
    let mut book = Workbook::new();
    let sheet = book.worksheet_mut(0).unwrap();
    let bold = Style::new().bold(true);
    sheet.set_cell_style("A2", &bold).unwrap();
    sheet.set_cell_formula("A1", "=SEQUENCE(B1)").unwrap();
    for rows in [3.0, 1.0, 2.0] {
        book.worksheet_mut(0)
            .unwrap()
            .set_cell_value("B1", rows)
            .unwrap();
        book.calculate().unwrap();
        let sheet = book.worksheet(0).unwrap();
        assert!(
            sheet
                .cell_style("A2")
                .unwrap()
                .is_some_and(|style| style.font.bold),
            "after {rows} rows"
        );
    }
}

#[test]
fn data_tables_keep_their_values_and_are_saved_as_data_tables() {
    // Profit for two prices (across) and two volumes (down), as Excel saves it. The
    // second table has one input, taken from the column on its left.
    let cells = r#"<row r="1"><c r="A1"><v>3</v></c><c r="B1"><v>10</v></c></row>
        <row r="3"><c r="A3"><f>A1*B1</f><v>30</v></c><c r="B3"><v>4</v></c><c r="C3"><v>5</v></c></row>
        <row r="4"><c r="A4"><v>100</v></c><c r="B4"><f t="dataTable" ref="B4:C5" dt2D="1" dtr="1" r1="A1" r2="B1"/><v>400</v></c><c r="C4"><v>500</v></c></row>
        <row r="5"><c r="A5"><v>200</v></c><c r="B5"><v>800</v></c><c r="C5"><v>1000</v></c><c r="D5"><f>SUM(B4:C5)</f><v>2700</v></c></row>
        <row r="8"><c r="A8"><v>7</v></c><c r="B8"><f t="dataTable" ref="B8:B9" dt2D="0" dtr="0" r1="A1"/><v>70</v></c></row>
        <row r="9"><c r="A9"><v>8</v></c><c r="B9"><v>80</v></c></row>"#;
    let file = with_sheet_data(&save(&Workbook::new()), cells);
    let mut book = XlsxReader::read(Cursor::new(file)).unwrap();
    assert_eq!(formula(&book, 3, 1), "=TABLE(A1,B1)");
    assert_eq!(formula(&book, 7, 1), "=TABLE(,A1)");

    book.calculate().unwrap();
    assert_eq!(
        [(3, 1), (3, 2), (4, 1), (4, 2), (4, 3), (8, 1)].map(|(row, col)| number(&book, row, col)),
        [400.0, 500.0, 800.0, 1000.0, 2700.0, 80.0]
    );

    let saved = part(&save(&book), "xl/worksheets/sheet1.xml");
    assert!(
        saved.contains(
            r#"<f t="dataTable" ref="B4:C5" dt2D="1" dtr="1" r1="A1" r2="B1"/><v>400</v>"#
        ),
        "{saved}"
    );
    assert!(
        saved.contains(r#"<f t="dataTable" ref="B8:B9" dt2D="0" dtr="0" r1="A1"/><v>70</v>"#),
        "{saved}"
    );
    assert!(saved.contains(r#"<c r="C5"><v>1000</v></c>"#), "{saved}");
    assert!(!saved.contains("TABLE("), "{saved}");
}

#[test]
fn links_to_other_workbooks_keep_their_values_and_are_saved() {
    let mut sheet = ExternalSheet {
        name: "Q 1".into(),
        ..ExternalSheet::default()
    };
    sheet.cells.insert((1, 1), CellValue::Number(40.0));
    sheet.cells.insert((2, 1), CellValue::Number(2.0));
    sheet
        .cells
        .insert((2, 0), CellValue::string("Rent & rates"));
    let mut book = Workbook::new();
    book.external_books_mut().push(ExternalBook {
        target: "C:\\Plans\\Budget 2025.xlsx".into(),
        sheets: vec![sheet],
        names: vec![("Total".into(), "='Q 1'!$B$2:$B$3".into())],
        source: None,
    });
    let formulas = [
        ("='[1]Q 1'!B2*2", 80.0),
        ("=SUM('[1]Q 1'!B2:B9)", 42.0),
        ("=SUM('[1]Q 1'!B:B)", 42.0),
        ("=SUM([1]!Total)", 42.0),
        ("=VLOOKUP(\"Rent & rates\",'[1]Q 1'!A:B,2,FALSE)", 2.0),
        ("='[Budget 2025.xlsx]Q 1'!B2", 40.0),
    ];
    for (row, (text, _)) in formulas.iter().enumerate() {
        book.worksheet_mut(0)
            .unwrap()
            .set_cell_formula_at(row as u32, 0, text)
            .unwrap();
    }
    // Once as it was made, once from the parts written, once from those parts kept as they were.
    for _ in 0..3 {
        book.calculate().unwrap();
        for (row, (_, expected)) in formulas.iter().enumerate() {
            assert_eq!(
                number(&book, row as u32, 0),
                *expected,
                "{}",
                formulas[row].0
            );
        }
        let file = save(&book);
        assert!(part(&file, "xl/workbook.xml").contains("<externalReferences>"));
        assert!(part(&file, "[Content_Types].xml").contains("/xl/externalLinks/externalLink1.xml"));
        let link = part(&file, "xl/externalLinks/_rels/externalLink1.xml.rels");
        assert!(
            link.contains(r#"Target="file:///C:\Plans\Budget%202025.xlsx""#),
            "{link}"
        );
        book = XlsxReader::read(Cursor::new(file)).unwrap();
    }
}

#[test]
fn a_reference_can_cover_several_sheets() {
    let mut book = Workbook::new();
    book.worksheet_mut(0).unwrap().set_name("Total");
    for (index, name) in ["Jan", "Feb", "Mar 1"].into_iter().enumerate() {
        let index = book.add_worksheet_with_name(name).map(|_| index).unwrap();
        book.worksheet_mut(index + 1)
            .unwrap()
            .set_cell_value_at(4, 1, 10.0 * (index as f64 + 1.0))
            .unwrap();
    }
    let formulas = [
        "=SUM(Jan:Feb!B5)",
        "=SUM('Jan:Mar 1'!B5)",
        "=AVERAGE('Jan:Mar 1'!B:B)",
        "=SUM('Mar 1:Jan'!A1:B9,1)",
    ];
    for (row, text) in formulas.iter().enumerate() {
        book.worksheet_mut(0)
            .unwrap()
            .set_cell_formula_at(row as u32, 0, text)
            .unwrap();
    }
    book.calculate().unwrap();
    assert_eq!(
        [0, 1, 2, 3].map(|row| number(&book, row, 0)),
        [30.0, 60.0, 20.0, 61.0]
    );
    // They depend on every sheet in between.
    book.worksheet_mut(2)
        .unwrap()
        .set_cell_value_at(4, 1, 100.0)
        .unwrap();
    book.calculate().unwrap();
    assert_eq!(
        [0, 1, 2, 3].map(|row| number(&book, row, 0)),
        [110.0, 140.0, 140.0 / 3.0, 141.0]
    );
}

#[test]
fn a_table_row_can_build_on_the_row_above() {
    let mut book = Workbook::new();
    let sheet = book.worksheet_mut(0).unwrap();
    for (col, name) in ["Opening", "Paid", "Closing"].into_iter().enumerate() {
        sheet.set_cell_value_at(0, col as u16, name).unwrap();
    }
    let mut table = Table::new(1, "Loan", CellRange::parse("A1:C4").unwrap());
    table.columns = ["Opening", "Paid", "Closing"]
        .into_iter()
        .zip(1..)
        .map(|(name, id)| TableColumn::new(id, name))
        .collect();
    sheet.add_table(table);
    sheet.set_cell_value_at(1, 0, 100.0).unwrap();
    for row in 1..4 {
        if row > 1 {
            sheet
                .set_cell_formula_at(row, 0, &format!("=C{row}"))
                .unwrap();
        }
        sheet.set_cell_value_at(row, 1, 10.0).unwrap();
        sheet
            .set_cell_formula_at(row, 2, "=[@Opening]-[@Paid]")
            .unwrap();
    }
    sheet
        .set_cell_formula_at(5, 0, "=SUM(loan[[Opening]:[Closing]])")
        .unwrap();
    sheet
        .set_cell_formula_at(6, 0, "=SUM(Loan[[#All],[Paid]:[Closing]])")
        .unwrap();
    let stats = book.calculate().unwrap();
    assert_eq!(stats.circular_references, 0);
    assert_eq!(
        [1, 2, 3].map(|row| number(&book, row, 2)),
        [90.0, 80.0, 70.0]
    );
    assert_eq!([5, 6].map(|row| number(&book, row, 0)), [540.0, 270.0]);
}

#[test]
fn details_checked_against_files_saved_by_excel() {
    let mut book = Workbook::new();
    let sheet = book.worksheet_mut(0).unwrap();
    for (row, (key, value)) in [("a", 1.0), ("b", 2.0)].into_iter().enumerate() {
        sheet.set_cell_value_at(row as u32, 0, key).unwrap();
        sheet.set_cell_value_at(row as u32, 1, value).unwrap();
    }
    sheet.set_cell_value_at(2, 1, "3").unwrap();
    let cases = [
        // Text that is typed in counts, text in a cell doesn't.
        ("=SUM(\"2\",TRUE,B1:B3)", "6"),
        ("=SUM(B3,1)", "1"),
        ("=AVERAGE(\"1\",3)", "2"),
        ("=COUNT(\"1\",\"x\",B3)", "1"),
        ("=MAX(-1,)", "0"),
        ("=IFERROR(SUM(\"x\"),\"error\")", "error"),
        // A blank last argument is FALSE.
        ("=IFERROR(VLOOKUP(\"aa\",A1:B2,2,),\"none\")", "none"),
        ("=VLOOKUP(\"aa\",A1:B2,2)", "1"),
        ("=\"15:43\"+0=TIME(15,43,0)", "TRUE"),
        ("=TEXT(0.6549652777777778,\"hh.mm.ss\")", "15.43.09"),
        ("=TEXT(11,\"[<=10]0 \"\"small\"\"\")", "11"),
        ("=TEXT(-9,\"[>-10]0\")", "-9"),
        ("=YEAR(0)*100+MONTH(0)*10+DAY(0)", "190010"),
        (
            "=ROUND(YEARFRAC(DATE(2023,3,1),DATE(2025,3,1),1),6)",
            "2.000912",
        ),
        ("=ERROR.TYPE(STDEV(1))", "2"),
        ("=ERROR.TYPE(MODE(1,2))", "7"),
    ];
    for (row, (text, _)) in cases.iter().enumerate() {
        sheet.set_cell_formula_at(row as u32, 5, text).unwrap();
    }
    book.calculate().unwrap();
    for (row, (text, expected)) in cases.iter().enumerate() {
        let shown = book
            .worksheet(0)
            .unwrap()
            .get_calculated_value_at(row as u32, 5)
            .unwrap()
            .to_string();
        assert_eq!(&shown, expected, "{text}");
    }
}

#[test]
fn text_and_formats_come_back_as_they_were() {
    let mut book = Workbook::new();
    book.worksheet_mut(0).unwrap().set_name("Q1");
    let print_area = Some(CellRange::parse("A1:B2").unwrap());
    book.worksheet_mut(0).unwrap().set_page_setup(PageSetup {
        print_area,
        ..PageSetup::default()
    });
    let sheet = book.worksheet_mut(0).unwrap();
    for (row, text) in ["tax_xl", "_x0041_", "a\r\nb"].into_iter().enumerate() {
        sheet.set_cell_value_at(row as u32, 0, text).unwrap();
        sheet
            .set_cell_formula_at(row as u32, 1, &format!("=A{}&\"\"", row + 1))
            .unwrap();
    }
    book.calculate().unwrap();
    let file = save(&book);
    assert!(part(&file, "xl/workbook.xml")
        .replace("&apos;", "'")
        .contains("'Q1'!$A$1:$B$2"));
    let again = XlsxReader::read(Cursor::new(file)).unwrap();
    for (row, text) in ["tax_xl", "_x0041_", "a\r\nb"].into_iter().enumerate() {
        for col in 0..2 {
            let value = again
                .worksheet(0)
                .unwrap()
                .get_calculated_value_at(row as u32, col)
                .unwrap();
            assert_eq!(value.to_string(), text);
        }
    }
}

#[test]
fn line_breaks_in_headings_and_sheet_names_stay() {
    let mut book = Workbook::new();
    let sheet = book.worksheet_mut(0).unwrap();
    sheet.set_name("Costs\n2026");
    sheet.set_cell_value_at(0, 0, "Amount\n(USD)").unwrap();
    sheet.set_cell_value_at(1, 0, 40.0).unwrap();
    sheet.set_cell_value_at(2, 0, 2.0).unwrap();
    let mut table = Table::new(1, "Costs", CellRange::parse("A1:A3").unwrap());
    table.columns = vec![TableColumn::new(1, "Amount\n(USD)")];
    sheet.add_table(table);
    sheet
        .set_cell_formula_at(0, 2, "=SUM(Costs[Amount\n(USD)])")
        .unwrap();
    let file = save(&book);
    assert!(part(&file, "xl/tables/table1.xml").contains("Amount_x000a_(USD)"));
    let mut again = XlsxReader::read(Cursor::new(file)).unwrap();
    again.calculate().unwrap();
    let sheet = again.worksheet(0).unwrap();
    assert_eq!(sheet.name(), "Costs\n2026");
    assert_eq!(
        sheet.get_calculated_value_at(0, 2).unwrap().to_string(),
        "42"
    );
}
