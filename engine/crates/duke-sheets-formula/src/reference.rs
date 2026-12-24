//! Which cells an expression refers to, without reading them.
//!
//! OFFSET, INDEX, INDIRECT, names, table columns and the `:`, space and `@`
//! operators all produce references, so they can be nested in one another and
//! passed to functions that need cells rather than values.

use duke_sheets_core::{CellError, MAX_COLS, MAX_ROWS};

use crate::ast::{BinaryOperator, FormulaExpr, UnaryOperator};
use crate::evaluator::{evaluate, EvaluationContext, FormulaValue, RangeSource};
use crate::functions::lookup::{index_resolve_coords, to_i64_trunc};

type Resolved = Result<RangeSource, CellError>;

/// The cells `expr` refers to, or `None` if it isn't a reference at all.
pub(crate) fn resolve(expr: &FormulaExpr, ctx: &EvaluationContext) -> Option<Resolved> {
    let sheet = |name: Option<&str>| ctx.sheet_index(name).ok_or(CellError::Ref);
    match expr {
        FormulaExpr::CellRef(reference) => {
            Some(sheet(reference.sheet.as_deref()).map(|sheet| RangeSource {
                sheet,
                start_row: reference.address.row,
                start_col: reference.address.col,
                end_row: reference.address.row,
                end_col: reference.address.col,
            }))
        }
        FormulaExpr::RangeRef(reference) => {
            Some(sheet(reference.sheet.as_deref()).map(|sheet| RangeSource {
                sheet,
                start_row: reference.range.start.row,
                start_col: reference.range.start.col,
                end_row: reference.range.end.row,
                end_col: reference.range.end.col,
            }))
        }
        FormulaExpr::NameRef(name) => resolve_name(name, ctx),
        FormulaExpr::StructuredRef(reference) => Some(
            ctx.structured_reference(reference)
                .unwrap_or(Err(CellError::Ref)),
        ),
        FormulaExpr::UnaryOp { op, operand } => match op {
            UnaryOperator::Paren => resolve(operand, ctx),
            UnaryOperator::ImplicitIntersection => {
                Some(resolve(operand, ctx)?.and_then(|source| intersect_with_cell(&source, ctx)))
            }
            UnaryOperator::SpillRange => {
                Some(resolve(operand, ctx)?.map(|source| spill_range(source, ctx)))
            }
            _ => None,
        },
        FormulaExpr::BinaryOp { op, left, right } => {
            let join = match op {
                BinaryOperator::Range => bounding_range,
                BinaryOperator::Intersect => common_range,
                _ => return None,
            };
            let left = resolve(left, ctx)?;
            let right = resolve(right, ctx)?;
            Some(left.and_then(|left| join(left, right?)))
        }
        FormulaExpr::Function { name, args } => match (name.as_str(), args.as_slice()) {
            ("OFFSET", [base, rows, cols, size @ ..]) if size.len() <= 2 => {
                Some(resolve(base, ctx)?.and_then(|base| offset(base, rows, cols, size, ctx)))
            }
            ("INDEX", [base, position @ ..]) if (1..=2).contains(&position.len()) => {
                let base = resolve(base, ctx)?;
                Some(base.and_then(|base| index(base, position, ctx)))
            }
            ("INDIRECT", [text, style @ ..]) if style.len() <= 1 => {
                Some(indirect(text, style.first(), ctx))
            }
            _ => None,
        },
        FormulaExpr::Error(error) => Some(Err(*error)),
        _ => None,
    }
}

fn resolve_name(name: &str, ctx: &EvaluationContext) -> Option<Resolved> {
    if let Some(value) = ctx.local(name) {
        return value.source().cloned().map(Ok);
    }
    let formula = ctx.named_formula(name)?.ok()?;
    match ctx.without_locals().deeper() {
        Some(inner) => resolve(&formula, &inner),
        None => Some(Err(CellError::Num)),
    }
}

/// An integer argument. A missing or empty one takes `default`.
fn integer(
    arg: Option<&FormulaExpr>,
    default: i64,
    ctx: &EvaluationContext,
) -> Result<i64, CellError> {
    match arg {
        None | Some(FormulaExpr::Empty) => Ok(default),
        Some(arg) => match evaluate(arg, ctx).map_err(|_| CellError::Value)? {
            FormulaValue::Error(error) => Err(error),
            value => to_i64_trunc(&value).ok_or(CellError::Value),
        },
    }
}

fn offset(
    base: RangeSource,
    rows: &FormulaExpr,
    cols: &FormulaExpr,
    size: &[FormulaExpr],
    ctx: &EvaluationContext,
) -> Resolved {
    let row = i64::from(base.start_row) + integer(Some(rows), 0, ctx)?;
    let col = i64::from(base.start_col) + integer(Some(cols), 0, ctx)?;
    let height = integer(size.first(), base.rows() as i64, ctx)?;
    let width = integer(size.get(1), base.cols() as i64, ctx)?;
    // A negative size counts back from the starting cell.
    let span = |start: i64, len: i64, limit: i64| {
        let (first, last) = match len {
            0 => return None,
            1.. => (start, start.checked_add(len - 1)?),
            _ => (start.checked_add(len + 1)?, start),
        };
        (first >= 0 && last < limit).then_some((first, last))
    };
    let (start_row, end_row) = span(row, height, i64::from(MAX_ROWS)).ok_or(CellError::Ref)?;
    let (start_col, end_col) = span(col, width, i64::from(MAX_COLS)).ok_or(CellError::Ref)?;
    Ok(RangeSource {
        sheet: base.sheet,
        start_row: start_row as u32,
        start_col: start_col as u16,
        end_row: end_row as u32,
        end_col: end_col as u16,
    })
}

fn index(base: RangeSource, position: &[FormulaExpr], ctx: &EvaluationContext) -> Resolved {
    let first = integer(position.first(), 0, ctx)?;
    let second = match position.get(1) {
        None => None,
        Some(arg) => Some(integer(Some(arg), 0, ctx)?),
    };
    let (row, col) = index_resolve_coords(first, second, base.rows(), base.cols());
    if row < 0 || col < 0 {
        return Err(CellError::Value);
    }
    if row as usize > base.rows() || col as usize > base.cols() {
        return Err(CellError::Ref);
    }
    let mut source = base;
    if row > 0 {
        source.start_row += row as u32 - 1;
        source.end_row = source.start_row;
    }
    if col > 0 {
        source.start_col += col as u16 - 1;
        source.end_col = source.start_col;
    }
    Ok(source)
}

fn indirect(text: &FormulaExpr, style: Option<&FormulaExpr>, ctx: &EvaluationContext) -> Resolved {
    let text = match evaluate(text, ctx).map_err(|_| CellError::Ref)? {
        FormulaValue::Error(error) => return Err(error),
        value => value.as_string(),
    };
    if let Some(style) = style {
        // R1C1 text is not supported, so say so rather than misread it.
        match evaluate(style, ctx).map_err(|_| CellError::Value)? {
            FormulaValue::Error(error) => return Err(error),
            style if style.as_bool() == Some(false) => return Err(CellError::Ref),
            _ => {}
        }
    }
    let inner = ctx.without_locals().deeper().ok_or(CellError::Num)?;
    let formula =
        crate::parser::parse_formula(&format!("={}", text.trim())).map_err(|_| CellError::Ref)?;
    match formula {
        FormulaExpr::Function { .. } => Err(CellError::Ref),
        formula => resolve(&formula, &inner).unwrap_or(Err(CellError::Ref)),
    }
}

fn bounding_range(left: RangeSource, right: RangeSource) -> Resolved {
    if left.sheet != right.sheet {
        return Err(CellError::Value);
    }
    Ok(RangeSource {
        sheet: left.sheet,
        start_row: left.start_row.min(right.start_row),
        start_col: left.start_col.min(right.start_col),
        end_row: left.end_row.max(right.end_row),
        end_col: left.end_col.max(right.end_col),
    })
}

fn common_range(left: RangeSource, right: RangeSource) -> Resolved {
    if left.sheet != right.sheet {
        return Err(CellError::Value);
    }
    let common = RangeSource {
        sheet: left.sheet,
        start_row: left.start_row.max(right.start_row),
        start_col: left.start_col.max(right.start_col),
        end_row: left.end_row.min(right.end_row),
        end_col: left.end_col.min(right.end_col),
    };
    if common.start_row > common.end_row || common.start_col > common.end_col {
        return Err(CellError::Null);
    }
    Ok(common)
}

/// `@`: the one cell of a row or column that lines up with the formula's own cell.
fn intersect_with_cell(source: &RangeSource, ctx: &EvaluationContext) -> Resolved {
    let along = |start: u32, end: u32, own: u32| match (start == end, (start..=end).contains(&own))
    {
        (true, _) => Ok(start),
        (false, true) => Ok(own),
        (false, false) => Err(CellError::Value),
    };
    let row = along(source.start_row, source.end_row, ctx.current_row)?;
    let col = along(
        source.start_col.into(),
        source.end_col.into(),
        ctx.current_col.into(),
    )? as u16;
    Ok(RangeSource {
        sheet: source.sheet,
        start_row: row,
        start_col: col,
        end_row: row,
        end_col: col,
    })
}

/// `A1#`: every cell the formula in A1 filled.
fn spill_range(source: RangeSource, ctx: &EvaluationContext) -> RangeSource {
    let spill = ctx
        .workbook
        .and_then(|workbook| workbook.worksheet(source.sheet))
        .and_then(|sheet| sheet.get_spill_info(source.start_row, source.start_col));
    match spill {
        Some(info) => {
            let (rows, cols) = info.end_offsets();
            RangeSource {
                end_row: source.start_row + rows,
                end_col: source.start_col + cols,
                ..source
            }
        }
        None => source,
    }
}
