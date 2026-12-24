//! Calculation engine benchmarks - dependency resolution and evaluation.

#[path = "helpers.rs"]
mod helpers;

#[path = "../perf_fixtures.rs"]
mod perf_fixtures;

use criterion::{black_box, criterion_group, criterion_main, BenchmarkId, Criterion};
use duke_sheets::WorkbookCalculationExt;

/// Linear chain: A1=1, A2=A1+1, ... AN=A(N-1)+1.
fn bench_calc_linear(c: &mut Criterion) {
    let depths: &[u32] = &[100, 500, 1000];
    let mut group = c.benchmark_group("calculation/linear_chain");

    for &depth in depths {
        group.bench_with_input(BenchmarkId::from_parameter(depth), &depth, |b, &depth| {
            b.iter_batched(
                || helpers::generate_linear_chain(depth),
                |mut wb| {
                    let stats = wb.calculate().unwrap();
                    black_box(stats);
                },
                criterion::BatchSize::SmallInput,
            )
        });
    }
    group.finish();
}

/// Fan-out: N columns in row 1 with values, row 2 each sums A1:X1.
fn bench_calc_fanout(c: &mut Criterion) {
    let widths: &[u16] = &[26, 52, 100, 200];
    let mut group = c.benchmark_group("calculation/fan_out");

    for &width in widths {
        group.bench_with_input(BenchmarkId::from_parameter(width), &width, |b, &width| {
            b.iter_batched(
                || helpers::generate_fanout(width),
                |mut wb| {
                    let stats = wb.calculate().unwrap();
                    black_box(stats);
                },
                criterion::BatchSize::SmallInput,
            )
        });
    }
    group.finish();
}

/// Cross-sheet: Sheet1 has values, Sheet2 references Sheet1.
fn bench_calc_cross_sheet(c: &mut Criterion) {
    let sizes: &[u32] = &[100, 500, 1000, 5000];
    let mut group = c.benchmark_group("calculation/cross_sheet");

    for &rows in sizes {
        group.bench_with_input(BenchmarkId::from_parameter(rows), &rows, |b, &rows| {
            b.iter_batched(
                || helpers::generate_cross_sheet(rows),
                |mut wb| {
                    let stats = wb.calculate().unwrap();
                    black_box(stats);
                },
                criterion::BatchSize::SmallInput,
            )
        });
    }
    group.finish();
}

/// Mixed workbook: values + formulas across sheets.
fn bench_calc_mixed(c: &mut Criterion) {
    let sizes: &[u32] = &[100, 500, 1000];
    let mut group = c.benchmark_group("calculation/mixed");

    for &rows in sizes {
        group.bench_with_input(BenchmarkId::from_parameter(rows), &rows, |b, &rows| {
            b.iter_batched(
                || build_mixed_workbook(rows),
                |mut wb| {
                    let stats = wb.calculate().unwrap();
                    black_box(stats);
                },
                criterion::BatchSize::SmallInput,
            )
        });
    }
    group.finish();
}

fn bench_calc_repeated_lookups(c: &mut Criterion) {
    let mut group = c.benchmark_group("calculation/repeated_lookups");
    group.bench_function("repeated_lookups", |b| {
        b.iter_batched(
            || perf_fixtures::build_fixture("repeated-lookups"),
            |mut wb| {
                let stats = wb.calculate().unwrap();
                black_box(stats);
            },
            criterion::BatchSize::SmallInput,
        )
    });
    group.finish();
}

/// What finance workbooks do most: SUMIFS over a ledger, by whole column or exact range.
fn bench_ledger(c: &mut Criterion) {
    let mut group = c.benchmark_group("calculation/ledger");
    let build = |rows: u32, formulas: u32, text: &dyn Fn(u32) -> String| {
        let mut wb = duke_sheets::Workbook::new();
        let s = wb.worksheet_mut(0).unwrap();
        for row in 0..rows {
            let _ = s.set_cell_value_at(row, 0, format!("{}", 4000 + row % 500));
            let _ = s.set_cell_value_at(row, 1, f64::from(row % 12 + 1));
            let _ = s.set_cell_value_at(row, 2, f64::from(row) * 1.25);
        }
        for row in 0..formulas {
            let _ = s.set_cell_value_at(row, 4, format!("{}", 4000 + row % 500));
            let _ = s.set_cell_value_at(row, 5, f64::from(row % 12 + 1));
            let _ = s.set_cell_formula_at(row, 6, &text(row + 1));
        }
        wb
    };
    let cases: [(&str, u32, u32, fn(u32) -> String); 5] = [
        ("sumifs_exact_20k_x_1000", 20_000, 1000, |r| {
            format!("=SUMIFS($C$1:$C$20000,$A$1:$A$20000,E{r},$B$1:$B$20000,F{r})")
        }),
        ("sumproduct_20k_x_50", 20_000, 50, |r| {
            format!("=SUMPRODUCT(($A$1:$A$20000=E{r})*($B$1:$B$20000=F{r})*$C$1:$C$20000)")
        }),
        ("index_match_20k_x_1000", 20_000, 1000, |r| {
            format!("=INDEX($C$1:$C$20000,MATCH(E{r},$A$1:$A$20000,0))")
        }),
        ("vlookup_20k_x_1000", 20_000, 1000, |r| {
            format!("=VLOOKUP(E{r},$A$1:$C$20000,3,FALSE)")
        }),
        ("running_total_2000", 2000, 2000, |r| {
            format!("=SUM($C$1:C{r})")
        }),
    ];
    for (name, rows, formulas, text) in cases {
        group.bench_function(name, |b| {
            b.iter_batched(
                || build(rows, formulas, &text),
                |mut wb| {
                    black_box(wb.calculate().unwrap());
                },
                criterion::BatchSize::LargeInput,
            )
        });
    }
    if std::env::var_os("BASELINE").is_none() {
        group.bench_function("sumifs_whole_columns_20k_x_1000", |b| {
            b.iter_batched(
                || build(20_000, 1000, &|r| format!("=SUMIFS(C:C,A:A,E{r},B:B,F{r})")),
                |mut wb| {
                    black_box(wb.calculate().unwrap());
                },
                criterion::BatchSize::LargeInput,
            )
        });
    }
    group.finish();
}

/// Build a workbook with a mix of values and formulas.
fn build_mixed_workbook(rows: u32) -> duke_sheets::Workbook {
    let mut wb = duke_sheets::Workbook::new();
    let _ = wb.add_worksheet_with_name("Summary");

    // Sheet 0 "Data": numbers and strings
    {
        let s = wb.worksheet_mut(0).unwrap();
        s.set_name("Data");
        for row in 0..rows {
            let _ = s.set_cell_value_at(row, 0, row as f64 + 1.0);
            let _ = s.set_cell_value_at(row, 1, format!("item_{}", row));
            let _ = s.set_cell_value_at(row, 2, (row as f64 + 1.0) * 10.5);
        }
    }

    // Sheet 1 "Summary": formulas referencing Data
    {
        let s = wb.worksheet_mut(1).unwrap();
        let _ = s.set_cell_formula_at(0, 0, &format!("=SUM(Data!A1:A{})", rows));
        let _ = s.set_cell_formula_at(1, 0, &format!("=AVERAGE(Data!C1:C{})", rows));
        let _ = s.set_cell_formula_at(2, 0, &format!("=COUNT(Data!A1:A{})", rows));
        let _ = s.set_cell_formula_at(3, 0, &format!("=MAX(Data!C1:C{})", rows));
        let _ = s.set_cell_formula_at(4, 0, &format!("=MIN(Data!C1:C{})", rows));
        // Per-row computed column
        for row in 0..rows {
            let _ = s.set_cell_formula_at(row, 1, &format!("=Data!A{}*Data!C{}", row + 1, row + 1));
        }
    }

    wb
}

criterion_group! {
    name = benches;
    config = helpers::fast_criterion();
    targets = bench_calc_linear, bench_calc_fanout, bench_calc_cross_sheet, bench_calc_mixed, bench_ledger, bench_calc_repeated_lookups
}
criterion_main!(benches);
